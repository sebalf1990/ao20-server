Attribute VB_Name = "modAdminRequests"
' Argentum 20 Game Server
'
'    Copyright (C) 2023-2026 Noland Studios LTD
'
'    This program is free software: you can redistribute it and/or modify
'    it under the terms of the GNU Affero General Public License as published by
'    the Free Software Foundation, either version 3 of the License, or
'    (at your option) any later version.
'
'    This program is distributed in the hope that it will be useful,
'    but WITHOUT ANY WARRANTY; without even the implied warranty of
'    MERCHANTABILITY or FITNESS FOR A PARTICULAR PURPOSE.  See the
'    GNU Affero General Public License for more details.
'
'    You should have received a copy of the GNU Affero General Public License
'    along with this program.  If not, see <https://www.gnu.org/licenses/>.
'
'    This program was based on Argentum Online 0.11.6
'    Copyright (C) 2002 Mrquez Pablo Ignacio
Option Explicit

' modAdminRequests
' Admin door (monitor stage E3). A closed list of panel actions driven by files, same idea as
' modSafeRestart: a request is a file admin\<id>.request (key=value lines, cp1252) that the main
' loop polls every ~1 s, one request per poll. The answer is admin\<id>.response (written as
' .response.tmp and renamed). Every request is audited in Logs\Auditoria\admin_YYYY-MM.log.
' No network port, no protocol change. Unknown actions are rejected and audited.
' Locks (bloquear_pj) live in memory only: they expire by themselves and die with the process.

Private Const ADMIN_POLL_INTERVAL_MS As Long = 1000
Private Const ADMIN_FOLDER As String = "\admin\"
Private Const REJECTED_FOLDER_NAME As String = "rechazados"
Private Const REQUEST_EXT As String = ".request"
Private Const MAX_REQUEST_BYTES As Long = 16384
Private Const MAX_PARAMS As Long = 32
Private Const MAX_MESSAGE_LEN As Long = 500
Private Const MAX_WHO_LEN As Long = 32
Private Const MAX_ID_LEN As Long = 64
Private Const MAX_KEY_LEN As Long = 32
Private Const MAX_TOGGLE_NAME_LEN As Long = 100
Private Const MAX_USER_NAME_LEN As Long = 64
Private Const MAX_LOCK_SECONDS As Long = 600
Private Const MAX_AUDIT_PARAMS_LEN As Long = 200
Private Const FEATURE_TOGGLE_FILE As String = "feature_toggle.ini"

Private m_LastPollTick As Long
Private m_StuckFile As String
' CStr(character id) -> expiry (Date)
Private m_Locks As Dictionary

''
' Polled from the main loop (General.bas). Cost with nothing to do: one Dir$ per second.
Public Sub MaybeRunAdminRequests()
    On Error GoTo MaybeRunAdminRequests_Err

    Dim nowRaw As Long
    nowRaw = GetTickCountRaw()
    If m_LastPollTick <> 0 Then
        If TicksElapsed(m_LastPollTick, nowRaw) < ADMIN_POLL_INTERVAL_MS Then Exit Sub
    End If
    m_LastPollTick = nowRaw

    If Not EnsureFolder(App.Path & ADMIN_FOLDER) Then Exit Sub

    Dim requestFile As String
    requestFile = NextRequestFile()
    If LenB(requestFile) = 0 Then Exit Sub
    Call ProcessRequestFile(requestFile)
    Exit Sub
MaybeRunAdminRequests_Err:
    Call TraceError(Err.Number, Err.Description, "modAdminRequests.MaybeRunAdminRequests", Erl)
End Sub

''
' True while the character has an admin lock that has not expired. Expired locks are dropped here.
' Called at login (CharacterPersistence.LoadCharacterFromDB).
Public Function IsCharacterAdminLocked(ByVal UserId As Long) As Boolean
    On Error GoTo IsCharacterAdminLocked_Err
    If m_Locks Is Nothing Then Exit Function
    Dim key As String
    key = CStr(UserId)
    If Not m_Locks.Exists(key) Then Exit Function
    If Now >= CDate(m_Locks.Item(key)) Then
        Call m_Locks.Remove(key)
        Exit Function
    End If
    IsCharacterAdminLocked = True
    Exit Function
IsCharacterAdminLocked_Err:
    Call TraceError(Err.Number, Err.Description, "modAdminRequests.IsCharacterAdminLocked", Erl)
End Function

' ---------------------------------------------------------------------------------------------
' Request processing
' ---------------------------------------------------------------------------------------------

Private Function EnsureFolder(ByVal folderPath As String) As Boolean
    On Error GoTo EnsureFolder_Err
    Dim barePath As String
    barePath = folderPath
    If Right$(barePath, 1) = "\" Then barePath = Left$(barePath, Len(barePath) - 1)
    If LenB(Dir$(barePath, vbDirectory)) = 0 Then
        MkDir barePath
    End If
    EnsureFolder = True
    Exit Function
EnsureFolder_Err:
    EnsureFolder = False
End Function

' First *.request that is not the one we failed to remove last time.
Private Function NextRequestFile() As String
    Dim candidate As String
    candidate = Dir$(App.Path & ADMIN_FOLDER & "*" & REQUEST_EXT)
    Do While LenB(candidate) > 0
        If LCase$(Right$(candidate, Len(REQUEST_EXT))) = REQUEST_EXT Then
            If StrComp(candidate, m_StuckFile, vbTextCompare) <> 0 Then
                NextRequestFile = candidate
                Exit Function
            End If
        End If
        candidate = Dir$()
    Loop
End Function

Private Sub ProcessRequestFile(ByVal requestFile As String)
    On Error GoTo ProcessRequestFile_Err

    Dim requestPath As String
    Dim baseName As String
    Dim params As Dictionary
    Dim problem As String
    Dim who As String
    Dim action As String
    Dim answerId As String

    requestPath = App.Path & ADMIN_FOLDER & requestFile
    baseName = Left$(requestFile, Len(requestFile) - Len(REQUEST_EXT))
    If IsSafeToken(baseName, MAX_ID_LEN, False) Then answerId = baseName

    Set params = New Dictionary
    params.CompareMode = TextCompare
    problem = ParseRequestFile(requestPath, params)

    If LenB(problem) = 0 Then
        If Not params.Exists("accion") Or Not params.Exists("id") Or Not params.Exists("quien") Then
            problem = "faltan_campos"
        ElseIf StrComp(CStr(params.Item("id")), baseName, vbBinaryCompare) <> 0 Then
            problem = "id_no_coincide"
        ElseIf Not IsSafeToken(CStr(params.Item("accion")), MAX_KEY_LEN, False) Then
            problem = "accion_invalida"
        ElseIf LenB(CStr(params.Item("quien"))) = 0 Then
            problem = "quien_vacio"
        End If
    End If

    If LenB(problem) > 0 Then
        Call WriteAdminAudit("?", "?", vbNullString, "rechazado:" & problem & " archivo=" & CleanText(requestFile, 80))
        If LenB(answerId) > 0 Then
            Call WriteResponse(answerId, "pedido_malformado", "?", "detalle=" & problem & vbCrLf)
        End If
        Call RejectRequestFile(requestPath, requestFile)
        Exit Sub
    End If

    who = Left$(CStr(params.Item("quien")), MAX_WHO_LEN)
    action = LCase$(CStr(params.Item("accion")))

    Dim data As String
    Dim errorCode As String
    errorCode = ExecuteAction(action, params, data)

    Dim resultText As String
    If LenB(errorCode) = 0 Then
        resultText = "ok"
    Else
        resultText = "error:" & errorCode
    End If
    Call WriteAdminAudit(who, action, ParamsForAudit(params), resultText)
    Call WriteResponse(baseName, errorCode, action, data)
    Call RemoveRequestFile(requestPath, requestFile)
    Exit Sub
ProcessRequestFile_Err:
    ' Never loop on a request: try to answer with an error and get rid of the file.
    Call TraceError(Err.Number, Err.Description, "modAdminRequests.ProcessRequestFile", Erl)
    On Error Resume Next
    If LenB(answerId) > 0 Then Call WriteResponse(answerId, "error_interno", action, vbNullString)
    Call RemoveRequestFile(requestPath, requestFile)
End Sub

' Returns "" when the file parsed, otherwise a short reason. Never raises.
Private Function ParseRequestFile(ByVal requestPath As String, ByRef params As Dictionary) As String
    On Error GoTo ParseRequestFile_Err
    Dim fnum As Integer
    Dim fileSize As Long
    fnum = FreeFile
    Open requestPath For Binary Access Read As #fnum
    fileSize = LOF(fnum)
    If fileSize <= 0 Then
        Close #fnum
        ParseRequestFile = "vacio"
        Exit Function
    End If
    If fileSize > MAX_REQUEST_BYTES Then
        Close #fnum
        ParseRequestFile = "demasiado_grande"
        Exit Function
    End If
    Dim buffer() As Byte
    ReDim buffer(0 To fileSize - 1)
    Get #fnum, , buffer
    Close #fnum

    Dim content As String
    content = StrConv(buffer, vbUnicode)
    content = Replace(content, vbCr, vbNullString)

    Dim lines() As String
    lines = Split(content, vbLf)
    Dim i As Long
    Dim currentLine As String
    Dim separatorPos As Long
    Dim paramKey As String
    For i = 0 To UBound(lines)
        currentLine = Trim$(lines(i))
        If LenB(currentLine) > 0 Then
            If Left$(currentLine, 1) <> "#" Then
                separatorPos = InStr(1, currentLine, "=", vbBinaryCompare)
                If separatorPos <= 1 Then
                    ParseRequestFile = "linea_invalida"
                    Exit Function
                End If
                paramKey = LCase$(Trim$(Left$(currentLine, separatorPos - 1)))
                If Not IsSafeToken(paramKey, MAX_KEY_LEN, False) Then
                    ParseRequestFile = "clave_invalida"
                    Exit Function
                End If
                If params.Count >= MAX_PARAMS And Not params.Exists(paramKey) Then
                    ParseRequestFile = "demasiados_parametros"
                    Exit Function
                End If
                params.Item(paramKey) = CleanText(Mid$(currentLine, separatorPos + 1), MAX_MESSAGE_LEN + 1)
            End If
        End If
    Next i
    Exit Function
ParseRequestFile_Err:
    ParseRequestFile = "ilegible"
    On Error Resume Next
    Close #fnum
End Function

Private Sub RemoveRequestFile(ByVal requestPath As String, ByVal requestFile As String)
    On Error GoTo RemoveRequestFile_Err
    Kill requestPath
    Exit Sub
RemoveRequestFile_Err:
    ' Could not delete it (locked?): move it aside, and if that fails too skip it from now on.
    Call RejectRequestFile(requestPath, requestFile)
End Sub

Private Sub RejectRequestFile(ByVal requestPath As String, ByVal requestFile As String)
    On Error GoTo RejectRequestFile_Err
    Dim rejectedFolder As String
    rejectedFolder = App.Path & ADMIN_FOLDER & REJECTED_FOLDER_NAME
    If Not EnsureFolder(rejectedFolder) Then GoTo RejectRequestFile_Stuck
    Dim target As String
    target = rejectedFolder & "\" & Format$(Now, "yyyymmdd_hhnnss") & "_" & requestFile
    If LenB(Dir$(target)) <> 0 Then Kill target
    Name requestPath As target
    Exit Sub
RejectRequestFile_Err:
RejectRequestFile_Stuck:
    On Error Resume Next
    m_StuckFile = requestFile
    If Err.Number <> 0 Then Call TraceError(Err.Number, Err.Description, "modAdminRequests.RejectRequestFile", Erl)
End Sub

''
' Writes admin\<id>.response.tmp and renames it to .response. errorCode "" = ok.
Private Sub WriteResponse(ByVal requestId As String, ByVal errorCode As String, ByVal action As String, ByVal data As String)
    On Error GoTo WriteResponse_Err
    Dim finalPath As String
    Dim tmpPath As String
    Dim fnum As Integer
    finalPath = App.Path & ADMIN_FOLDER & requestId & ".response"
    tmpPath = finalPath & ".tmp"
    fnum = FreeFile
    Open tmpPath For Output As #fnum
    Print #fnum, "ok=" & IIf(LenB(errorCode) = 0, "1", "0")
    If LenB(errorCode) > 0 Then Print #fnum, "error=" & errorCode
    Print #fnum, "accion=" & action
    Print #fnum, "id=" & requestId
    Print #fnum, data;
    Close #fnum
    If LenB(Dir$(finalPath)) <> 0 Then Kill finalPath
    Name tmpPath As finalPath
    Exit Sub
WriteResponse_Err:
    Call TraceError(Err.Number, Err.Description, "modAdminRequests.WriteResponse", Erl)
    On Error Resume Next
    Close #fnum
End Sub

' Audit line: date;who;action;params;result in Logs\Auditoria\admin_YYYY-MM.log (kept like the rest of Auditoria).
Private Sub WriteAdminAudit(ByVal who As String, ByVal action As String, ByVal paramText As String, ByVal resultText As String)
    On Error GoTo WriteAdminAudit_Err
    Dim fnum As Integer
    Dim fileName As String
    If Not EnsureFolder(App.Path & "\Logs") Then Exit Sub
    If Not EnsureFolder(App.Path & "\Logs\Auditoria") Then Exit Sub
    fileName = App.Path & "\Logs\Auditoria\admin_" & Format$(Now, "yyyy-mm") & ".log"
    fnum = FreeFile
    Open fileName For Append As #fnum
    Print #fnum, Format$(Now, "yyyy-mm-dd hh:nn:ss") & ";" & AuditField(who) & ";" & AuditField(action) & ";" & AuditField(paramText) & ";" & AuditField(resultText)
    Close #fnum
    Exit Sub
WriteAdminAudit_Err:
    ' Same rule as Logging.bas: a failing log must not call TraceError back into the log.
    On Error Resume Next
    Close #fnum
End Sub

Private Function AuditField(ByVal value As String) As String
    AuditField = Replace(CleanText(value, 300), ";", ",")
End Function

Private Function ParamsForAudit(ByRef params As Dictionary) As String
    Dim key As Variant
    Dim text As String
    For Each key In params.Keys
        Select Case CStr(key)
            Case "accion", "id", "quien"
            Case Else
                If LenB(text) > 0 Then text = text & ","
                text = text & CStr(key) & "=" & CStr(params.Item(key))
        End Select
    Next key
    ParamsForAudit = Left$(text, MAX_AUDIT_PARAMS_LEN)
End Function

' ---------------------------------------------------------------------------------------------
' Text helpers
' ---------------------------------------------------------------------------------------------

' Control characters become spaces, the string is trimmed and cut to maxLen.
Private Function CleanText(ByVal value As String, Optional ByVal maxLen As Long = 200) As String
    Dim i As Long
    Dim code As Long
    Dim buffer As String
    buffer = value
    For i = 1 To Len(buffer)
        code = AscW(Mid$(buffer, i, 1))
        If code < 32 And code >= 0 Then Mid$(buffer, i, 1) = " "
    Next i
    CleanText = Left$(Trim$(buffer), maxLen)
End Function

' Names that go into pipe-separated lists: no |, no ;, no control characters.
Private Function CleanListField(ByVal value As String) As String
    CleanListField = Replace(Replace(CleanText(value, MAX_USER_NAME_LEN), "|", " "), ";", " ")
End Function

' Letters, digits, "_" and "-" (and "." when allowDot). At most maxLen characters, not empty.
Private Function IsSafeToken(ByVal value As String, ByVal maxLen As Long, ByVal allowDot As Boolean) As Boolean
    Dim i As Long
    Dim code As Long
    If LenB(value) = 0 Or Len(value) > maxLen Then Exit Function
    For i = 1 To Len(value)
        code = AscW(Mid$(value, i, 1))
        Select Case code
            Case 48 To 57, 65 To 90, 97 To 122, 95, 45
            Case 46
                If Not allowDot Then Exit Function
            Case Else
                Exit Function
        End Select
    Next i
    IsSafeToken = True
End Function

Private Function ParamText(ByRef params As Dictionary, ByVal key As String) As String
    If params.Exists(key) Then ParamText = CStr(params.Item(key))
End Function

' ---------------------------------------------------------------------------------------------
' Actions (closed list). Each one returns "" when it worked, otherwise an error code.
' ---------------------------------------------------------------------------------------------

Private Function ExecuteAction(ByVal action As String, ByRef params As Dictionary, ByRef data As String) As String
    On Error GoTo ExecuteAction_Err
    Select Case action
        Case "estado"
            ExecuteAction = ActionEstado(data)
        Case "listar_conectados"
            ExecuteAction = ActionListarConectados(data)
        Case "recargar_serverini"
            ' frmMain.Command11_Click
            Call LoadSini
            Call LoadPrivateKey
        Case "recargar_config"
            ' frmMain.Command12_Click
            Call LoadMainConfigFile
        Case "recargar_balance"
            ' frmMain.Command13_Click
            Call LoadBalance
        Case "recargar_intervalos"
            ' frmMain.Command6_Click
            Call LoadIntervalos
            Call LoadPacketRatePolicy
        Case "recargar_npcs"
            ' frmMain.Command9_Click
            Call CargaNpcsDat(True)
        Case "recargar_objetos"
            ' frmMain.Command8_Click
            Call LoadOBJData
            Call LoadPesca
            Call LoadRecursosEspeciales
            Call LoadRangosFaccion
            Call LoadRecompensasFaccion
        Case "recargar_hechizos"
            ' frmServidor.Command8_Click ("Actualizar hechizos")
            Call CargarHechizos
        Case "recargar_admins"
            ' frmMain.Command7_Click
            Call loadAdministrativeUsers
        Case "guardar_usuarios"
            ' frmMain.Command10_Click
            Call GuardarUsuarios
        Case "mensaje_consola"
            ExecuteAction = ActionMensaje(params, False)
        Case "mensaje_ventana"
            ExecuteAction = ActionMensaje(params, True)
        Case "echar_pj"
            ExecuteAction = ActionEcharPj(params)
        Case "toggle"
            ExecuteAction = ActionToggle(params, data)
        Case "bloquear_pj"
            ExecuteAction = ActionBloquearPj(params, data)
        Case "desbloquear_pj"
            ExecuteAction = ActionDesbloquearPj(params, data)
        Case Else
            ExecuteAction = "accion_desconocida"
    End Select
    Exit Function
ExecuteAction_Err:
    Call TraceError(Err.Number, Err.Description, "modAdminRequests.ExecuteAction(" & action & ")", Erl)
    ExecuteAction = "error_interno"
End Function

Private Function ActionEstado(ByRef data As String) As String
    data = data & "online=" & NumUsers & vbCrLf
    data = data & "uptime_s=" & GetServerUptimeSeconds() & vbCrLf
    data = data & "uptime=" & FormatUptime() & vbCrLf
    data = data & "version=" & App.Major & "." & App.Minor & "." & App.Revision & vbCrLf
    data = data & "build=" & BuildStamp() & vbCrLf
    data = data & "abierto=" & IIf(ServerSoloGMs > 0, "0", "1") & vbCrLf
    data = data & "guardados_pendientes=" & IIf(HasAnyPendingSave(), "1", "0") & vbCrLf
    data = data & "bloqueos_admin=" & CountActiveLocks() & vbCrLf
    data = data & "hora=" & Format$(Now, "yyyy-mm-dd hh:nn:ss") & vbCrLf
End Function

' item.K = id|name|map|x|y|level|privileges(number)|role. No IP, no UserIndex.
Private Function ActionListarConectados(ByRef data As String) As String
    Dim i As Long
    Dim count As Long
    Dim items As String
    For i = 1 To LastUser
        If UserList(i).flags.UserLogged And UserList(i).Id > 0 Then
            count = count + 1
            With UserList(i)
                items = items & "item." & count & "=" & .Id & "|" & CleanListField(.name) & "|" & .pos.Map & "|" & .pos.x & "|" & .pos.y & "|" & .Stats.ELV & "|" & CLng(.flags.Privilegios) & "|" & RoleLabel(.flags.Privilegios) & vbCrLf
            End With
        End If
    Next i
    data = data & "n=" & count & vbCrLf & items
End Function

Private Function RoleLabel(ByVal privileges As Long) As String
    If (privileges And e_PlayerType.Admin) <> 0 Then
        RoleLabel = "admin"
    ElseIf (privileges And e_PlayerType.Dios) <> 0 Then
        RoleLabel = "dios"
    ElseIf (privileges And e_PlayerType.SemiDios) <> 0 Then
        RoleLabel = "semidios"
    ElseIf (privileges And e_PlayerType.Consejero) <> 0 Then
        RoleLabel = "consejero"
    ElseIf (privileges And e_PlayerType.RoleMaster) <> 0 Then
        RoleLabel = "rolemaster"
    Else
        RoleLabel = "user"
    End If
End Function

' frmMain.Command2_Click (console) / Command1_Click (message box)
Private Function ActionMensaje(ByRef params As Dictionary, ByVal asMessageBox As Boolean) As String
    Dim messageText As String
    messageText = ParamText(params, "texto")
    If LenB(messageText) = 0 Then
        ActionMensaje = "texto_vacio"
        Exit Function
    End If
    If Len(messageText) > MAX_MESSAGE_LEN Then
        ActionMensaje = "texto_demasiado_largo"
        Exit Function
    End If
    If asMessageBox Then
        Call SendData(SendTarget.ToAll, 0, PrepareShowMessageBox(MSG_DYNAMIC_MESSAGE_BOX, messageText))
    Else
        Call SendData(SendTarget.ToAll, 0, PrepareMessageLocaleMsg(MSG_SERVIDOR, messageText, e_TextChannel.TEXTCHANNEL_SERVER_STAFF, e_FontTypeNames.FONTTYPE_SERVER))
    End If
End Function

' Same routine as the GM /ECHAR command (CloseSocket -> CloseUser -> the character is saved).
Private Function ActionEcharPj(ByRef params As Dictionary) As String
    Dim characterName As String
    characterName = ParamText(params, "nombre")
    If LenB(characterName) = 0 Or Len(characterName) > MAX_USER_NAME_LEN Then
        ActionEcharPj = "nombre_invalido"
        Exit Function
    End If
    Dim userRef As t_UserReference
    userRef = NameIndex(characterName)
    If Not IsValidUserRef(userRef) Then
        ActionEcharPj = "no_esta_online"
        Exit Function
    End If
    Call CloseSocket(userRef.ArrayIndex, "admin_echar_pj", "modAdminRequests.ActionEcharPj")
End Function

' ---------------------------------------------------------------------------------------------
' Feature toggles
' ---------------------------------------------------------------------------------------------

' Sets the toggle in memory (like HandleFeatureToggle) and writes the new value to feature_toggle.ini.
' Only toggles that already exist in the file; it never creates one.
Private Function ActionToggle(ByRef params As Dictionary, ByRef data As String) As String
    Dim toggleName As String
    Dim valueText As String
    toggleName = ParamText(params, "nombre")
    valueText = ParamText(params, "valor")
    If Not IsSafeToken(toggleName, MAX_TOGGLE_NAME_LEN, True) Then
        ActionToggle = "nombre_invalido"
        Exit Function
    End If
    If valueText <> "0" And valueText <> "1" Then
        ActionToggle = "valor_invalido"
        Exit Function
    End If

    Dim iniReader As clsIniManager
    Dim sectionCount As Long
    Dim i As Long
    Dim foundSection As Long
    Set iniReader = New clsIniManager
    Call iniReader.Initialize(IniPath & FEATURE_TOGGLE_FILE)
    sectionCount = val(iniReader.GetValue("INIT", "TOGGLECOUNT"))
    For i = 1 To sectionCount
        If StrComp(iniReader.GetValue("TOGGLE" & i, "name"), toggleName, vbBinaryCompare) = 0 Then
            foundSection = i
            Exit For
        End If
    Next i
    If foundSection = 0 Then
        ActionToggle = "toggle_inexistente"
        Exit Function
    End If

    data = data & "antes=" & IIf(IsFeatureEnabled(toggleName), "1", "0") & vbCrLf
    Call SetFeatureToggle(toggleName, (valueText = "1"))
    Call WriteVar(IniPath & FEATURE_TOGGLE_FILE, "TOGGLE" & foundSection, "value", valueText)
    data = data & "ahora=" & valueText & vbCrLf
    data = data & "grabado=1" & vbCrLf
End Function

' ---------------------------------------------------------------------------------------------
' Character locks (bloquear_pj / desbloquear_pj)
' ---------------------------------------------------------------------------------------------

Private Function CountActiveLocks() As Long
    If m_Locks Is Nothing Then Exit Function
    Dim key As Variant
    Dim expired As String
    For Each key In m_Locks.Keys
        If Now >= CDate(m_Locks.Item(key)) Then
            expired = expired & CStr(key) & ";"
        Else
            CountActiveLocks = CountActiveLocks + 1
        End If
    Next key
    If LenB(expired) > 0 Then
        Dim expiredKeys() As String
        Dim i As Long
        expiredKeys = Split(expired, ";")
        For i = 0 To UBound(expiredKeys)
            If LenB(expiredKeys(i)) > 0 Then Call m_Locks.Remove(expiredKeys(i))
        Next i
    End If
End Function

Private Function ParseCharacterId(ByRef params As Dictionary) As Long
    Dim idText As String
    idText = ParamText(params, "id_pj")
    If LenB(idText) = 0 Then idText = ParamText(params, "pj")
    If LenB(idText) = 0 Or Len(idText) > 9 Then Exit Function
    Dim i As Long
    For i = 1 To Len(idText)
        If Mid$(idText, i, 1) < "0" Or Mid$(idText, i, 1) > "9" Then Exit Function
    Next i
    ParseCharacterId = CLng(idText)
End Function

' Online user index for a character id, 0 when it is not online.
Private Function FindOnlineByCharacterId(ByVal characterId As Long) As Long
    Dim i As Long
    For i = 1 To LastUser
        If UserList(i).flags.UserLogged Then
            If UserList(i).Id = characterId Then
                FindOnlineByCharacterId = i
                Exit Function
            End If
        End If
    Next i
End Function

' Params: id_pj (character id, the DB id of the character), segundos 1..600.
' Puts (or refreshes) the lock, kicks the character if it is online (saving it), and answers ok only
' when the character is offline and its save is already in the database. If the save is still pending
' it answers guardado_pendiente and keeps the lock: the caller retries the same request.
Private Function ActionBloquearPj(ByRef params As Dictionary, ByRef data As String) As String
    Dim characterId As Long
    Dim secondsText As String
    Dim lockSeconds As Long
    characterId = ParseCharacterId(params)
    If characterId <= 0 Then
        ActionBloquearPj = "id_invalido"
        Exit Function
    End If
    secondsText = ParamText(params, "segundos")
    If Not IsNumeric(secondsText) Then
        ActionBloquearPj = "segundos_invalido"
        Exit Function
    End If
    If Len(secondsText) > 6 Then
        ActionBloquearPj = "segundos_invalido"
        Exit Function
    End If
    lockSeconds = CLng(val(secondsText))
    If lockSeconds < 1 Or lockSeconds > MAX_LOCK_SECONDS Then
        ActionBloquearPj = "segundos_invalido"
        Exit Function
    End If

    If m_Locks Is Nothing Then Set m_Locks = New Dictionary
    m_Locks.Item(CStr(characterId)) = DateAdd("s", lockSeconds, Now)

    Dim onlineIndex As Long
    onlineIndex = FindOnlineByCharacterId(characterId)
    If onlineIndex > 0 Then
        Call CloseSocket(CInt(onlineIndex), "admin_bloquear_pj", "modAdminRequests.ActionBloquearPj")
        data = data & "echado=1" & vbCrLf
        If FindOnlineByCharacterId(characterId) > 0 Then
            ActionBloquearPj = "sigue_online"
            Exit Function
        End If
    Else
        data = data & "echado=0" & vbCrLf
    End If

    If Not CharacterSaveFinished(characterId) Then
        ActionBloquearPj = "guardado_pendiente"
        Exit Function
    End If
    data = data & "bloqueado_s=" & lockSeconds & vbCrLf
End Function

Private Function ActionDesbloquearPj(ByRef params As Dictionary, ByRef data As String) As String
    Dim characterId As Long
    characterId = ParseCharacterId(params)
    If characterId <= 0 Then
        ActionDesbloquearPj = "id_invalido"
        Exit Function
    End If
    If m_Locks Is Nothing Then
        data = data & "tenia_bloqueo=0" & vbCrLf
        Exit Function
    End If
    If m_Locks.Exists(CStr(characterId)) Then
        Call m_Locks.Remove(CStr(characterId))
        data = data & "tenia_bloqueo=1" & vbCrLf
    Else
        data = data & "tenia_bloqueo=0" & vbCrLf
    End If
End Function
