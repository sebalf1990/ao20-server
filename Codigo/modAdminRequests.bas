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
' Locks (bloquear_pj) live in memory only: they expire by themselves (tick clock, wraparound safe)
' and die with the process.
' A request runs at most once: it is renamed to <id>.working before it executes. A .working that is
' found at poll time is a leftover of a crash: it is answered ok=0 error=interrumpido and moved to
' rechazados, never executed again. A file that cannot be renamed is skipped (logged once).
' Heavy actions (reloads, guardar_usuarios) freeze the main loop like the panel buttons: at most one
' every 30 s (error=muy_seguido espera_s=N); their duration is answered and audited as ms=.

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
Private Const WORKING_EXT As String = ".working"
Private Const MAX_PARSE_ATTEMPTS As Long = 3
Private Const HEAVY_MIN_INTERVAL_MS As Long = 30000
Private Const ALIASED_TOGGLE_NAME As String = "new_poison_system"
Private Const MAX_REJECTED_FILES As Long = 200
Private Const MAX_REJECTED_SCAN As Long = 1000

' True only while the door runs a heavy action. The reload routines (FileIO.bas) check it in their error handlers:
' with True they log instead of showing a MsgBox, which would freeze a headless server forever.
Public AdminReloadEnCurso As Boolean
' Set by a reload routine that swallows its own error (CargarHechizos) while AdminReloadEnCurso is True, so the door
' answers recarga_fallida instead of ok for a half-loaded table.
Public AdminReloadFallo As Boolean

Private m_LastPollTick As Long
Private m_LastHeavyTick As Long
Private m_HeavyRan As Boolean
' File names (on disk) that are never touched again: could not be renamed or moved. Logged once.
Private m_Skipped As Dictionary
' request file name -> number of empty/unreadable reads so far
Private m_ParseAttempts As Dictionary
' CStr(character id) -> tick (GetTickCountRaw) when the lock was put, and its duration in ms
Private m_Locks As Dictionary
Private m_LockMs As Dictionary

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
    Call EnsureState

    ' A .working at poll time is a leftover of a crash (requests run synchronously inside this poll).
    Dim workingFile As String
    workingFile = NextWorkingFile()
    If LenB(workingFile) > 0 Then
        Call ProcessInterruptedFile(workingFile)
        Exit Sub
    End If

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
    If IsLockExpired(key) Then
        Call RemoveLock(key)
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

Private Sub EnsureState()
    If m_Skipped Is Nothing Then
        Set m_Skipped = New Dictionary
        m_Skipped.CompareMode = TextCompare
    End If
    If m_ParseAttempts Is Nothing Then
        Set m_ParseAttempts = New Dictionary
        m_ParseAttempts.CompareMode = TextCompare
    End If
End Sub

' True when the name was not in the skipped set yet (the caller logs only then).
Private Function AddSkipped(ByVal diskName As String) As Boolean
    Call EnsureState
    If m_Skipped.Exists(diskName) Then Exit Function
    Call m_Skipped.Add(diskName, True)
    AddSkipped = True
End Function

' First *.request that is not in the skipped set.
Private Function NextRequestFile() As String
    Dim candidate As String
    candidate = Dir$(App.Path & ADMIN_FOLDER & "*" & REQUEST_EXT)
    Do While LenB(candidate) > 0
        If LCase$(Right$(candidate, Len(REQUEST_EXT))) = REQUEST_EXT Then
            If Not m_Skipped.Exists(candidate) Then
                NextRequestFile = candidate
                Exit Function
            End If
        End If
        candidate = Dir$()
    Loop
End Function

' First *.working (leftover of a crash) that is not in the skipped set.
Private Function NextWorkingFile() As String
    Dim candidate As String
    candidate = Dir$(App.Path & ADMIN_FOLDER & "*" & WORKING_EXT)
    Do While LenB(candidate) > 0
        If LCase$(Right$(candidate, Len(WORKING_EXT))) = WORKING_EXT Then
            If Not m_Skipped.Exists(candidate) Then
                NextWorkingFile = candidate
                Exit Function
            End If
        End If
        candidate = Dir$()
    Loop
End Function

' The request was claimed (renamed to .working) but the server died before finishing it: it may or
' may not have run, so it is NEVER executed again. Answer ok=0 error=interrumpido and move it aside.
Private Sub ProcessInterruptedFile(ByVal workingFile As String)
    On Error GoTo ProcessInterruptedFile_Err
    Dim workingPath As String
    Dim interruptedId As String
    Dim requestName As String
    workingPath = App.Path & ADMIN_FOLDER & workingFile
    interruptedId = Left$(workingFile, Len(workingFile) - Len(WORKING_EXT))
    requestName = interruptedId & REQUEST_EXT
    Call WriteAdminAudit("?", "?", vbNullString, "rechazado:interrumpido archivo=" & CleanText(requestName, 80))
    If IsSafeToken(interruptedId, MAX_ID_LEN, False) Then
        Call WriteResponse(interruptedId, "interrumpido", "?", vbNullString)
    End If
    Call RejectRequestFile(workingPath, workingFile, requestName)
    Exit Sub
ProcessInterruptedFile_Err:
    Call TraceError(Err.Number, Err.Description, "modAdminRequests.ProcessInterruptedFile", Erl)
    On Error Resume Next
    Call AddSkipped(workingFile)
End Sub

Private Function ResponseExists(ByVal requestId As String) As Boolean
    ResponseExists = (LenB(Dir$(App.Path & ADMIN_FOLDER & requestId & ".response")) <> 0)
End Function

' Renames <id>.request to <id>.working. If it cannot be renamed the action is NOT executed and the
' file is skipped from now on (logged once).
Private Function ClaimRequestFile(ByVal requestPath As String, ByVal workingPath As String, ByVal requestFile As String) As Boolean
    On Error GoTo ClaimRequestFile_Err
    Name requestPath As workingPath
    ClaimRequestFile = True
    Exit Function
ClaimRequestFile_Err:
    On Error Resume Next
    If AddSkipped(requestFile) Then
        Call WriteAdminAudit("?", "?", vbNullString, "omitido:no_se_pudo_reservar archivo=" & CleanText(requestFile, 80))
    End If
End Function

Private Sub ProcessRequestFile(ByVal requestFile As String)
    On Error GoTo ProcessRequestFile_Err

    Dim requestPath As String
    Dim workingPath As String
    Dim workingFile As String
    Dim baseName As String
    Dim params As Dictionary
    Dim problem As String
    Dim who As String
    Dim action As String
    Dim answerId As String
    Dim claimed As Boolean
    Dim attempts As Long

    requestPath = App.Path & ADMIN_FOLDER & requestFile
    baseName = Left$(requestFile, Len(requestFile) - Len(REQUEST_EXT))
    workingFile = baseName & WORKING_EXT
    workingPath = App.Path & ADMIN_FOLDER & workingFile
    If IsSafeToken(baseName, MAX_ID_LEN, False) Then answerId = baseName

    ' An answer that nobody collected yet is never overwritten: the request is refused (no answer).
    If LenB(answerId) > 0 Then
        If ResponseExists(answerId) Then
            Call WriteAdminAudit("?", "?", vbNullString, "rechazado:respuesta_existente archivo=" & CleanText(requestFile, 80))
            Call RejectRequestFile(requestPath, requestFile, requestFile)
            Exit Sub
        End If
    End If

    Set params = New Dictionary
    params.CompareMode = TextCompare
    problem = ParseRequestFile(requestPath, params)

    ' Empty or unreadable: the writer may still be filling it. Look again on the next ticks.
    If problem = "vacio" Or problem = "ilegible" Then
        If m_ParseAttempts.Exists(requestFile) Then attempts = CLng(m_ParseAttempts.Item(requestFile))
        attempts = attempts + 1
        If attempts < MAX_PARSE_ATTEMPTS Then
            m_ParseAttempts.Item(requestFile) = attempts
            Exit Sub
        End If
    End If
    If m_ParseAttempts.Exists(requestFile) Then Call m_ParseAttempts.Remove(requestFile)

    If LenB(problem) = 0 Then
        If LenB(answerId) = 0 Then
            problem = "id_invalido"
        ElseIf Not params.Exists("accion") Or Not params.Exists("id") Or Not params.Exists("quien") Then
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
        Call RejectRequestFile(requestPath, requestFile, requestFile)
        Exit Sub
    End If

    who = Left$(CStr(params.Item("quien")), MAX_WHO_LEN)
    action = LCase$(CStr(params.Item("accion")))

    ' At most once: claim the request before running it. If the claim fails nothing is executed.
    If Not ClaimRequestFile(requestPath, workingPath, requestFile) Then Exit Sub
    claimed = True

    Dim data As String
    Dim errorCode As String
    Dim heavyMs As Long
    errorCode = ExecuteAction(action, params, data, heavyMs)

    Dim resultText As String
    If LenB(errorCode) = 0 Then
        resultText = "ok"
    Else
        resultText = "error:" & errorCode
    End If
    If heavyMs >= 0 Then resultText = resultText & " ms=" & heavyMs
    Call WriteAdminAudit(who, action, ParamsForAudit(params), resultText)
    Call WriteResponse(baseName, errorCode, action, data)
    Call RemoveWorkingFile(workingPath, workingFile, requestFile)
    Exit Sub
ProcessRequestFile_Err:
    ' Never loop on a request: try to answer with an error and get rid of the file.
    Call TraceError(Err.Number, Err.Description, "modAdminRequests.ProcessRequestFile", Erl)
    On Error Resume Next
    If LenB(who) = 0 Then who = "?"
    If LenB(action) = 0 Then action = "?"
    Call WriteAdminAudit(who, action, vbNullString, "error:error_interno")
    If claimed Then
        If LenB(answerId) > 0 Then Call WriteResponse(answerId, "error_interno", action, vbNullString)
        Call RemoveWorkingFile(workingPath, workingFile, requestFile)
    Else
        Call RejectRequestFile(requestPath, requestFile, requestFile)
    End If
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

Private Sub RemoveWorkingFile(ByVal workingPath As String, ByVal workingFile As String, ByVal requestFile As String)
    On Error GoTo RemoveWorkingFile_Err
    Kill workingPath
    Exit Sub
RemoveWorkingFile_Err:
    ' Could not delete it (locked?): move it aside, and if that fails too skip it from now on
    ' (a skipped .working is not taken for a crash leftover, so the real answer is not replaced).
    Call RejectRequestFile(workingPath, workingFile, requestFile)
End Sub

' Moves sourcePath to rechazados\<date>_<requestName>. If that fails, diskName is skipped from now on.
Private Sub RejectRequestFile(ByVal sourcePath As String, ByVal diskName As String, ByVal requestName As String)
    On Error GoTo RejectRequestFile_Err
    Dim rejectedFolder As String
    Dim target As String
    rejectedFolder = App.Path & ADMIN_FOLDER & REJECTED_FOLDER_NAME
    If Not EnsureFolder(rejectedFolder) Then GoTo RejectRequestFile_Stuck
    target = rejectedFolder & "\" & Format$(Now, "yyyymmdd_hhnnss") & "_" & requestName
    If LenB(Dir$(target)) <> 0 Then Kill target
    Name sourcePath As target
    Call TrimRejectedFolder(rejectedFolder)
    Exit Sub
RejectRequestFile_Err:
    Call TraceError(Err.Number, Err.Description, "modAdminRequests.RejectRequestFile", Erl)
RejectRequestFile_Stuck:
    On Error Resume Next
    If AddSkipped(diskName) Then
        Call WriteAdminAudit("?", "?", vbNullString, "omitido:no_se_pudo_mover archivo=" & CleanText(diskName, 80))
    End If
End Sub

' Keeps the rejected folder bounded: deletes the oldest files (names start with yyyymmdd_hhnnss) beyond MAX_REJECTED_FILES.
Private Sub TrimRejectedFolder(ByVal folderPath As String)
    On Error GoTo TrimRejectedFolder_Err
    Dim names() As String
    Dim total As Long
    Dim currentName As String
    Dim i As Long
    Dim j As Long
    Dim swapName As String
    ReDim names(0 To MAX_REJECTED_SCAN)
    currentName = Dir$(folderPath & "\*")
    Do While LenB(currentName) > 0
        If total >= MAX_REJECTED_SCAN Then Exit Do
        names(total) = currentName
        total = total + 1
        currentName = Dir$
    Loop
    If total <= MAX_REJECTED_FILES Then Exit Sub
    For i = 1 To total - 1
        swapName = names(i)
        j = i - 1
        Do While j >= 0
            If StrComp(names(j), swapName, vbBinaryCompare) <= 0 Then Exit Do
            names(j + 1) = names(j)
            j = j - 1
        Loop
        names(j + 1) = swapName
    Next i
    For i = 0 To total - MAX_REJECTED_FILES - 1
        Kill folderPath & "\" & names(i)
    Next i
    Exit Sub
TrimRejectedFolder_Err:
    Call TraceError(Err.Number, Err.Description, "modAdminRequests.TrimRejectedFolder", Erl)
End Sub

''
' Writes admin\<id>.response.tmp and renames it to .response. errorCode "" = ok.
' An existing .response is never replaced (the caller has not collected it yet): the new answer is
' dropped and audited.
Private Sub WriteResponse(ByVal requestId As String, ByVal errorCode As String, ByVal action As String, ByVal data As String)
    On Error GoTo WriteResponse_Err
    Dim finalPath As String
    Dim tmpPath As String
    Dim fnum As Integer
    finalPath = App.Path & ADMIN_FOLDER & requestId & ".response"
    tmpPath = finalPath & ".tmp"
    If LenB(Dir$(finalPath)) <> 0 Then
        Call WriteAdminAudit("?", action, vbNullString, "omitido:respuesta_existente id=" & CleanText(requestId, 80))
        Exit Sub
    End If
    fnum = FreeFile
    Open tmpPath For Output As #fnum
    Print #fnum, "ok=" & IIf(LenB(errorCode) = 0, "1", "0")
    If LenB(errorCode) > 0 Then Print #fnum, "error=" & errorCode
    Print #fnum, "accion=" & action
    Print #fnum, "id=" & requestId
    Print #fnum, data;
    Close #fnum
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

Private Function IsHeavyAction(ByVal action As String) As Boolean
    Select Case action
        Case "recargar_serverini", "recargar_config", "recargar_balance", "recargar_intervalos", _
             "recargar_npcs", "recargar_objetos", "recargar_hechizos", "recargar_admins", "guardar_usuarios"
            IsHeavyAction = True
    End Select
End Function

' Seconds still to wait before another heavy action may run, 0 when it may run now.
Private Function HeavyWaitSeconds() As Long
    If Not m_HeavyRan Then Exit Function
    Dim elapsedMs As Double
    elapsedMs = TicksElapsed(m_LastHeavyTick, GetTickCountRaw())
    If elapsedMs >= HEAVY_MIN_INTERVAL_MS Then Exit Function
    HeavyWaitSeconds = CLng(Int((HEAVY_MIN_INTERVAL_MS - elapsedMs) / 1000#)) + 1
End Function

Private Sub FinishHeavyAction(ByVal startTick As Long, ByRef heavyMs As Long, ByRef data As String)
    Dim endTick As Long
    endTick = GetTickCountRaw()
    heavyMs = TicksElapsedLong(startTick, endTick)
    m_LastHeavyTick = endTick
    m_HeavyRan = True
    data = data & "ms=" & heavyMs & vbCrLf
End Sub

' heavyMs: -1 for a light action (or a refused heavy one), otherwise how long the action froze the loop.
Private Function ExecuteAction(ByVal action As String, ByRef params As Dictionary, ByRef data As String, ByRef heavyMs As Long) As String
    On Error GoTo ExecuteAction_Err
    Dim isHeavy As Boolean
    Dim startTick As Long
    Dim waitSeconds As Long
    heavyMs = -1
    isHeavy = IsHeavyAction(action)
    If isHeavy Then
        waitSeconds = HeavyWaitSeconds()
        If waitSeconds > 0 Then
            data = data & "espera_s=" & waitSeconds & vbCrLf
            ExecuteAction = "muy_seguido"
            Exit Function
        End If
        startTick = GetTickCountRaw()
        AdminReloadEnCurso = True
    End If
    Select Case action
        Case "estado"
            ExecuteAction = ActionEstado(data)
        Case "listar_conectados"
            ExecuteAction = ActionListarConectados(data)
        Case "recargar_serverini"
            ' frmMain.Command11_Click, but like the startup path: LoadPrivateKey only with PYMMO = 1 (its file does not
            ' exist in this fork), and never call LoadSini without Server.ini (it shows a MsgBox and ends the process).
            If Not FileExist(IniPath & "Server.ini", vbArchive) Then
                ExecuteAction = "serverini_inexistente"
                AdminReloadEnCurso = False
                Exit Function
            End If
            Call LoadSini
            #If PYMMO = 1 Then
                Call LoadPrivateKey
            #End If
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
            ' frmMain.Command9_Click, but without updating the live NPCs: CargaNpcsDat(True) calls OpenNPC(slotIndex), which
            ' expects a template number (pre-existing bug of the panel button), and would spawn ghost NPCs.
            ' (False) reloads the templates and the spawn list only: live NPCs are untouched, new spawns use the new data.
            Call CargaNpcsDat(False)
        Case "recargar_objetos"
            ' frmMain.Command8_Click
            If Not FileExist(DatPath & "Obj.dat", vbArchive) Then
                ExecuteAction = "dat_inexistente"
                AdminReloadEnCurso = False
                Exit Function
            End If
            Call LoadOBJData
            Call LoadPesca
            Call LoadRecursosEspeciales
            Call LoadRangosFaccion
            Call LoadRecompensasFaccion
        Case "recargar_hechizos"
            ' frmServidor.Command8_Click ("Actualizar hechizos")
            If Not FileExist(DatPath & "Hechizos.dat", vbArchive) Then
                ExecuteAction = "dat_inexistente"
                AdminReloadEnCurso = False
                Exit Function
            End If
            AdminReloadFallo = False
            Call CargarHechizos
            If AdminReloadFallo Then ExecuteAction = "recarga_fallida"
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
        Case "evento_iniciar"
            ExecuteAction = ActionEventoIniciar(params, data)
        Case "evento_fin"
            ExecuteAction = ActionEventoFin(params, data)
        Case "bloquear_pj"
            ExecuteAction = ActionBloquearPj(params, data)
        Case "desbloquear_pj"
            ExecuteAction = ActionDesbloquearPj(params, data)
        Case Else
            ExecuteAction = "accion_desconocida"
    End Select
    AdminReloadEnCurso = False
    If isHeavy Then Call FinishHeavyAction(startTick, heavyMs, data)
    Exit Function
ExecuteAction_Err:
    AdminReloadEnCurso = False
    Call TraceError(Err.Number, Err.Description, "modAdminRequests.ExecuteAction(" & action & ")", Erl)
    ExecuteAction = "error_interno"
    If isHeavy Then Call FinishHeavyAction(startTick, heavyMs, data)
End Function

Private Function ActionEstado(ByRef data As String) As String
    Dim npcIndex As Long
    Dim activeNpcs As Long
    For npcIndex = 1 To NumNPCs
        If NpcList(npcIndex).flags.NPCActive Then activeNpcs = activeNpcs + 1
    Next npcIndex
    data = data & "num_npcs=" & NumNPCs & vbCrLf
    data = data & "npcs_activos=" & activeNpcs & vbCrLf
    data = data & "online=" & NumUsers & vbCrLf
    data = data & "uptime_s=" & GetServerUptimeSeconds() & vbCrLf
    data = data & "uptime=" & FormatUptime() & vbCrLf
    data = data & "version=" & App.Major & "." & App.Minor & "." & App.Revision & vbCrLf
    data = data & "build=" & BuildStamp() & vbCrLf
    data = data & "abierto=" & IIf(ServerSoloGMs > 0, "0", "1") & vbCrLf
    data = data & "guardados_pendientes=" & IIf(HasAnyPendingSave(), "1", "0") & vbCrLf
    data = data & "bloqueos_admin=" & CountActiveLocks() & vbCrLf
    data = data & "hora=" & Format$(Now, "yyyy-mm-dd hh:nn:ss") & vbCrLf
    data = data & "evento=" & IIf(EventoActivo, "1", "0") & vbCrLf
    data = data & "evento_minutos_restantes=" & IIf(EventoActivo, CStr(TiempoRestanteEvento), "0") & vbCrLf
    data = data & "exp_mult=" & CStr(SvrConfig.GetValue("ExpMult")) & vbCrLf
    data = data & "oro_mult=" & CStr(SvrConfig.GetValue("GoldMult")) & vbCrLf
    data = data & "drop_mult=" & CStr(SvrConfig.GetValue("DropMult")) & vbCrLf
    data = data & "recoleccion_mult=" & CStr(SvrConfig.GetValue("RecoleccionMult")) & vbCrLf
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
    ' IsFeatureEnabled redirects this name to another toggle: changing it here would have no effect.
    If StrComp(toggleName, ALIASED_TOGGLE_NAME, vbTextCompare) = 0 Then
        ActionToggle = "toggle_alias"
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
    ' Read it back from the file: WriteVar does not tell whether it worked.
    Dim verifyReader As clsIniManager
    Set verifyReader = New clsIniManager
    Call verifyReader.Initialize(IniPath & FEATURE_TOGGLE_FILE)
    If Trim$(verifyReader.GetValue("TOGGLE" & foundSection, "value")) = valueText Then
        data = data & "grabado=1" & vbCrLf
    Else
        data = data & "grabado=0" & vbCrLf
        ActionToggle = "no_se_pudo_grabar"
    End If
End Function

' ---------------------------------------------------------------------------------------------
' Multiplier events (evento_iniciar / evento_fin): same routines as /CREAREVENTO and /FINEVENTO, see ModEventos.bas
' ---------------------------------------------------------------------------------------------

' Params: tipo 1..7, multi (capped per type), minutos 1..2880. Errors: tipo_invalido, multi_invalida, duracion_invalida,
' evento_activo (finish the current one first with evento_fin).
Private Function ActionEventoIniciar(ByRef params As Dictionary, ByRef data As String) As String
    Dim typeText As String
    Dim multiText As String
    Dim minutesText As String
    Dim details As String
    typeText = ParamText(params, "tipo")
    multiText = ParamText(params, "multi")
    minutesText = ParamText(params, "minutos")
    If Not IsDigitsOnly(typeText, 3) Then
        ActionEventoIniciar = "tipo_invalido"
        Exit Function
    End If
    If Not IsDigitsOnly(multiText, 5) Then
        ActionEventoIniciar = "multi_invalida"
        Exit Function
    End If
    If Not IsDigitsOnly(minutesText, 6) Then
        ActionEventoIniciar = "duracion_invalida"
        Exit Function
    End If
    ActionEventoIniciar = IniciarEventoAdmin(CLng(typeText), CLng(minutesText), CLng(multiText), Left$(ParamText(params, "quien"), MAX_WHO_LEN), details)
    If LenB(ActionEventoIniciar) > 0 Then Exit Function
    data = data & "tipo=" & typeText & vbCrLf
    data = data & "multi=" & multiText & vbCrLf
    data = data & "minutos=" & minutesText & vbCrLf
    data = data & "valores=" & details & vbCrLf
End Function

Private Function ActionEventoFin(ByRef params As Dictionary, ByRef data As String) As String
    If Not EventoActivo Then
        ActionEventoFin = "sin_evento"
        Exit Function
    End If
    Call FinalizarEvento(Left$(ParamText(params, "quien"), MAX_WHO_LEN))
    data = data & "valores=" & ValoresMultiplicadoresActuales() & vbCrLf
End Function

' ---------------------------------------------------------------------------------------------
' Character locks (bloquear_pj / desbloquear_pj)
' ---------------------------------------------------------------------------------------------

Private Function IsLockExpired(ByVal key As String) As Boolean
    IsLockExpired = (TicksElapsed(CLng(m_Locks.Item(key)), GetTickCountRaw()) >= CDbl(m_LockMs.Item(key)))
End Function

Private Sub RemoveLock(ByVal key As String)
    If m_Locks.Exists(key) Then Call m_Locks.Remove(key)
    If m_LockMs.Exists(key) Then Call m_LockMs.Remove(key)
End Sub

Private Function CountActiveLocks() As Long
    If m_Locks Is Nothing Then Exit Function
    Dim key As Variant
    Dim expired As String
    For Each key In m_Locks.Keys
        If IsLockExpired(CStr(key)) Then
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
            If LenB(expiredKeys(i)) > 0 Then Call RemoveLock(expiredKeys(i))
        Next i
    End If
End Function

' Digits only (no sign, no decimals, no exponent), 1..maxLen characters.
Private Function IsDigitsOnly(ByVal text As String, ByVal maxLen As Long) As Boolean
    If LenB(text) = 0 Or Len(text) > maxLen Then Exit Function
    Dim i As Long
    For i = 1 To Len(text)
        If Mid$(text, i, 1) < "0" Or Mid$(text, i, 1) > "9" Then Exit Function
    Next i
    IsDigitsOnly = True
End Function

Private Function ParseCharacterId(ByRef params As Dictionary) As Long
    Dim idText As String
    idText = ParamText(params, "id_pj")
    If LenB(idText) = 0 Then idText = ParamText(params, "pj")
    If Not IsDigitsOnly(idText, 9) Then Exit Function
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
    If Not IsDigitsOnly(secondsText, 6) Then
        ActionBloquearPj = "segundos_invalido"
        Exit Function
    End If
    lockSeconds = CLng(secondsText)
    If lockSeconds < 1 Or lockSeconds > MAX_LOCK_SECONDS Then
        ActionBloquearPj = "segundos_invalido"
        Exit Function
    End If

    If m_Locks Is Nothing Then
        Set m_Locks = New Dictionary
        Set m_LockMs = New Dictionary
    End If
    m_Locks.Item(CStr(characterId)) = GetTickCountRaw()
    m_LockMs.Item(CStr(characterId)) = lockSeconds * 1000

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
        Call RemoveLock(CStr(characterId))
        data = data & "tenia_bloqueo=1" & vbCrLf
    Else
        data = data & "tenia_bloqueo=0" & vbCrLf
    End If
End Function
