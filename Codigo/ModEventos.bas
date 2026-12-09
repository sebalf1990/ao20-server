Attribute VB_Name = "ModEventos"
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
'    Copyright (C) 2002 Márquez Pablo Ignacio
'
'    Argentum Online is based on Baronsoft's VB6 Online RPG
'    You can contact the original creator of ORE at aaron@baronsoft.com
'    for more information about ORE please visit http://www.baronsoft.com/
'
'
'
'
Option Explicit

' Multiplier events (plan 2026-12-03-eventos-multiplicadores). An event multiplies the REAL settings the game reads
' (SvrConfig: ExpMult, GoldMult, DropMult, RecoleccionMult) while it lasts and puts the saved base values back when it ends.
' The multiplied value lives only in memory: Configuracion.ini is never written, so a crash or restart returns to normal.
' DropMult multiplies too: the game rolls DropChance / DropMult (Modulo_InventANDobj.NpcDropObj), so a bigger value = more drops.
Private Const EVENTO_TIPO_MAX      As Long = 7
Private Const EVENTO_MINUTOS_MAX   As Long = 2880   ' 48 h
Private Const EVENTO_TOPE_ORO      As Long = 2
Private Const EVENTO_TOPE_EXP      As Long = 2
Private Const EVENTO_TOPE_RECOLECCION As Long = 5
' Drop x2 like oro/exp: rare drops (DropChance is "1 in N") get twice as likely; x5 would flood the economy.
Private Const EVENTO_TOPE_DROP     As Long = 2
Private Const EVENTO_MASCARA_ORO          As Long = 1
Private Const EVENTO_MASCARA_EXP          As Long = 2
Private Const EVENTO_MASCARA_RECOLECCION  As Long = 4
Private Const EVENTO_MASCARA_DROP         As Long = 8
Private Const INT16_MAX            As Long = 32767   ' ExpMult/GoldMult travel to the client as Int16

Public HoraEvento           As Byte
Public TiempoRestanteEvento As Long
Public EventoActivo         As Boolean
Public EventoAcutal         As t_EventoPropiedades
Public Evento(0 To 23)      As t_EventoPropiedades

Public Type t_EventoPropiedades
    Tipo As Byte
    Duracion As Integer
    multiplicacion As Byte
End Type

Public PublicidadEvento   As String
Enum TipoEvento
    Invasion
End Enum

' Base values (what SvrConfig had when the event started or was last reloaded) and which ones the event multiplies.
Private m_BaseExp          As Integer
Private m_BaseOro          As Integer
Private m_BaseDrop         As Integer
Private m_BaseRecoleccion  As Double
Private m_Mascara          As Long
Private m_Multi            As Long

Private Function MascaraDeTipo(ByVal Tipo As Long) As Long
    Select Case Tipo
        Case 1
            MascaraDeTipo = EVENTO_MASCARA_ORO
        Case 2
            MascaraDeTipo = EVENTO_MASCARA_EXP
        Case 3
            MascaraDeTipo = EVENTO_MASCARA_RECOLECCION
        Case 4
            MascaraDeTipo = EVENTO_MASCARA_DROP
        Case 5
            MascaraDeTipo = EVENTO_MASCARA_ORO Or EVENTO_MASCARA_EXP
        Case 6
            MascaraDeTipo = EVENTO_MASCARA_ORO Or EVENTO_MASCARA_EXP Or EVENTO_MASCARA_RECOLECCION
        Case 7
            MascaraDeTipo = EVENTO_MASCARA_ORO Or EVENTO_MASCARA_EXP Or EVENTO_MASCARA_RECOLECCION Or EVENTO_MASCARA_DROP
        Case Else
            MascaraDeTipo = 0
    End Select
End Function

' Highest multiplier allowed for a type: the lowest cap among the multipliers it touches (the only place with the caps).
Public Function TopeMultiplicadorEvento(ByVal Tipo As Long) As Long
    Dim mascara As Long
    Dim tope As Long
    mascara = MascaraDeTipo(Tipo)
    If mascara = 0 Then Exit Function
    tope = INT16_MAX
    If (mascara And EVENTO_MASCARA_ORO) <> 0 And EVENTO_TOPE_ORO < tope Then tope = EVENTO_TOPE_ORO
    If (mascara And EVENTO_MASCARA_EXP) <> 0 And EVENTO_TOPE_EXP < tope Then tope = EVENTO_TOPE_EXP
    If (mascara And EVENTO_MASCARA_RECOLECCION) <> 0 And EVENTO_TOPE_RECOLECCION < tope Then tope = EVENTO_TOPE_RECOLECCION
    If (mascara And EVENTO_MASCARA_DROP) <> 0 And EVENTO_TOPE_DROP < tope Then tope = EVENTO_TOPE_DROP
    TopeMultiplicadorEvento = tope
End Function

' "" when valid, otherwise tipo_invalido | duracion_invalida | multi_invalida.
Public Function ValidarEvento(ByVal Tipo As Long, ByVal Duracion As Long, ByVal multi As Long) As String
    If Tipo < 1 Or Tipo > EVENTO_TIPO_MAX Then
        ValidarEvento = "tipo_invalido"
        Exit Function
    End If
    If Duracion < 1 Or Duracion > EVENTO_MINUTOS_MAX Then
        ValidarEvento = "duracion_invalida"
        Exit Function
    End If
    If multi < 1 Or multi > TopeMultiplicadorEvento(Tipo) Then
        ValidarEvento = "multi_invalida"
        Exit Function
    End If
End Function

Private Function TextoTipoEvento(ByVal Tipo As Long) As String
    Select Case Tipo
        Case 1
            TextoTipoEvento = "Oro multiplicado"
        Case 2
            TextoTipoEvento = "Experiencia multiplicada"
        Case 3
            TextoTipoEvento = "Recoleccion multiplicada"
        Case 4
            TextoTipoEvento = "Dropeo multiplicado"
        Case 5
            TextoTipoEvento = "Oro y experiencia multiplicados"
        Case 6
            TextoTipoEvento = "Oro, experiencia y recoleccion multiplicados"
        Case 7
            TextoTipoEvento = "Oro, experiencia, recoleccion y dropeo multiplicados"
    End Select
End Function

' Current values of the four multipliers, for the audit line and the door answer.
Public Function ValoresMultiplicadoresActuales() As String
    ValoresMultiplicadoresActuales = "exp=" & CStr(SvrConfig.GetValue("ExpMult")) & " oro=" & CStr(SvrConfig.GetValue("GoldMult")) & _
                                     " drop=" & CStr(SvrConfig.GetValue("DropMult")) & " recoleccion=" & CStr(SvrConfig.GetValue("RecoleccionMult"))
End Function

Private Function LimitarInt16(ByVal value As Long) As Integer
    If value > INT16_MAX Then value = INT16_MAX
    If value < 0 Then value = 0
    LimitarInt16 = CInt(value)
End Function

' Saves what SvrConfig holds now as the base values. Never call it while the multiplied values are in place.
Private Sub CapturarBaseEvento()
    m_BaseExp = CInt(SvrConfig.GetValue("ExpMult"))
    m_BaseOro = CInt(SvrConfig.GetValue("GoldMult"))
    m_BaseDrop = CInt(SvrConfig.GetValue("DropMult"))
    m_BaseRecoleccion = CDbl(SvrConfig.GetValue("RecoleccionMult"))
End Sub

' Writes base * multiplier for the multipliers of the active event.
Private Sub AplicarMultiplicadoresEvento()
    If (m_Mascara And EVENTO_MASCARA_EXP) <> 0 Then Call SvrConfig.SetValue("ExpMult", LimitarInt16(CLng(m_BaseExp) * m_Multi))
    If (m_Mascara And EVENTO_MASCARA_ORO) <> 0 Then Call SvrConfig.SetValue("GoldMult", LimitarInt16(CLng(m_BaseOro) * m_Multi))
    If (m_Mascara And EVENTO_MASCARA_DROP) <> 0 Then Call SvrConfig.SetValue("DropMult", LimitarInt16(CLng(m_BaseDrop) * m_Multi))
    If (m_Mascara And EVENTO_MASCARA_RECOLECCION) <> 0 Then Call SvrConfig.SetValue("RecoleccionMult", m_BaseRecoleccion * m_Multi)
End Sub

' Puts the saved base values back (only the ones the event touched).
Private Sub RestaurarBaseEvento()
    If (m_Mascara And EVENTO_MASCARA_EXP) <> 0 Then Call SvrConfig.SetValue("ExpMult", m_BaseExp)
    If (m_Mascara And EVENTO_MASCARA_ORO) <> 0 Then Call SvrConfig.SetValue("GoldMult", m_BaseOro)
    If (m_Mascara And EVENTO_MASCARA_DROP) <> 0 Then Call SvrConfig.SetValue("DropMult", m_BaseDrop)
    If (m_Mascara And EVENTO_MASCARA_RECOLECCION) <> 0 Then Call SvrConfig.SetValue("RecoleccionMult", m_BaseRecoleccion)
End Sub

' The one routine that starts an event (hourly schedule, /CREAREVENTO and the admin door). Returns "" when it started,
' otherwise the error code of ValidarEvento or evento_activo. quienVisible = "" means the hourly schedule.
' detalle = "antes[...] despues[...]" with the four multipliers (audit line and door answer).
Private Function ComenzarEvento(ByVal Tipo As Long, ByVal Duracion As Long, ByVal multi As Long, ByVal quienVisible As String, ByVal origen As String, ByRef detalle As String) As String
    On Error GoTo ComenzarEvento_Err
    Dim problema As String
    Dim aviso As String
    Dim antes As String
    Dim aplicado As Boolean
    If EventoActivo Then
        ComenzarEvento = "evento_activo"
        Exit Function
    End If
    problema = ValidarEvento(Tipo, Duracion, multi)
    If LenB(problema) > 0 Then
        ComenzarEvento = problema
        Exit Function
    End If
    antes = ValoresMultiplicadoresActuales()
    m_Mascara = MascaraDeTipo(Tipo)
    m_Multi = multi
    Call CapturarBaseEvento
    Call AplicarMultiplicadoresEvento
    aplicado = True
    EventoAcutal.Tipo = CByte(Tipo)
    EventoAcutal.Duracion = CInt(Duracion)
    EventoAcutal.multiplicacion = CByte(multi)
    TiempoRestanteEvento = Duracion
    EventoActivo = True
    ' Restart the one-minute timer so the first tick comes a full minute after the start.
    frmMain.Evento.Enabled = False
    frmMain.Evento.Enabled = True
    detalle = "antes[" & antes & "] despues[" & ValoresMultiplicadoresActuales() & "]"
    If LenB(quienVisible) = 0 Then
        aviso = "Eventos> Nuevo evento iniciado: "
    Else
        aviso = "Eventos> " & quienVisible & " inicio un nuevo evento: "
    End If
    aviso = aviso & TextoTipoEvento(Tipo) & " por " & multi & " - Duración del evento: " & Duracion & " minutos."
    PublicidadEvento = "Evento en curso> " & TextoTipoEvento(Tipo) & " por " & multi
    Call LogAudit("eventos", "inicio origen=" & origen & " tipo=" & Tipo & " multi=" & multi & " minutos=" & Duracion & " " & detalle)
    Call SendData(SendTarget.ToAll, 0, PrepareMessagePlayWave(553, NO_3D_SOUND, NO_3D_SOUND)) ' Explota un trueno
    Call AgregarAConsola(aviso)
    Call SendData(SendTarget.ToAll, 0, PrepareMessageConsoleMsg(aviso, e_TextChannel.TEXTCHANNEL_EVENT, e_FontTypeNames.FONTTYPE_New_Eventos))
    Exit Function
ComenzarEvento_Err:
    Call TraceError(Err.Number, Err.Description, "ModEventos.ComenzarEvento", Erl)
    ComenzarEvento = "error_interno"
    ' Roll back: an event that failed half way must not leave multipliers applied with EventoActivo = False
    ' (they would stick and the next event would multiply on top of them).
    If aplicado Then
        On Error Resume Next
        Call RestaurarBaseEvento
        EventoActivo = False
        TiempoRestanteEvento = 0
        frmMain.Evento.Enabled = False
    End If
End Function

Public Sub CheckEvento(ByVal Hora As Byte)
    On Error GoTo CheckEvento_Err
    Dim problema As String
    Dim detalle As String
    If EventoActivo Then Exit Sub
    If Evento(Hora).Tipo = 0 Then Exit Sub
    problema = ComenzarEvento(Evento(Hora).Tipo, Evento(Hora).Duracion, Evento(Hora).multiplicacion, vbNullString, "horario", detalle)
    If LenB(problema) > 0 Then
        Call LogError("ModEventos.CheckEvento: the event of hour " & Hora & " in Configuracion.ini [EVENTOS] was not started: " & problema)
    End If
    Exit Sub
CheckEvento_Err:
    Call TraceError(Err.Number, Err.Description, "ModEventos.CheckEvento", Erl)
End Sub

' Ends the active event: puts the base values back and tells everybody. Quien = "" when the time ran out.
Public Sub FinalizarEvento(Optional ByVal Quien As String = vbNullString)
    On Error GoTo FinalizarEvento_Err
    Dim antes As String
    frmMain.Evento.Enabled = False
    If Not EventoActivo Then Exit Sub
    antes = ValoresMultiplicadoresActuales()
    Call RestaurarBaseEvento
    EventoActivo = False
    TiempoRestanteEvento = 0
    Call LogAudit("eventos", "fin origen=" & IIf(LenB(Quien) = 0, "vencio", Quien) & " tipo=" & EventoAcutal.Tipo & " multi=" & EventoAcutal.multiplicacion & _
                  " antes[" & antes & "] despues[" & ValoresMultiplicadoresActuales() & "]")
    Call AgregarAConsola("Eventos > Evento finalizado.")
    Call SendData(SendTarget.ToAll, 0, PrepareMessageLocaleMsg(MSG_EVENTOS_EVENTO_FINALIZADO, vbNullString, e_TextChannel.TEXTCHANNEL_EVENT, e_FontTypeNames.FONTTYPE_New_Eventos)) 'Msg1563=Eventos > Evento finalizado.
    Call SendData(SendTarget.ToAll, 0, PrepareMessagePlayWave(551, NO_3D_SOUND, NO_3D_SOUND)) ' Explota un trueno
    Exit Sub
FinalizarEvento_Err:
    Call TraceError(Err.Number, Err.Description, "ModEventos.FinalizarEvento", Erl)
End Sub

' frmMain.Evento_Timer (every 60 s): counts the minutes down and ends the event at 0.
Public Sub EventoTickMinuto()
    On Error GoTo EventoTickMinuto_Err
    If Not EventoActivo Then
        frmMain.Evento.Enabled = False
        Exit Sub
    End If
    TiempoRestanteEvento = TiempoRestanteEvento - 1
    If TiempoRestanteEvento <= 0 Then Call FinalizarEvento
    Exit Sub
EventoTickMinuto_Err:
    Call TraceError(Err.Number, Err.Description, "ModEventos.EventoTickMinuto", Erl)
End Sub

' Called by LoadMainConfigFile right after a new SvrConfig was built from the file (recargar_config, panel button): the new
' object holds the file values again, so with an active event they become the new base and the multiplier goes back on top.
Public Sub EventoReaplicarTrasRecarga()
    On Error GoTo EventoReaplicarTrasRecarga_Err
    If Not EventoActivo Then Exit Sub
    Call CapturarBaseEvento
    Call AplicarMultiplicadoresEvento
    Call LogAudit("eventos", "recarga_config evento_sigue tipo=" & EventoAcutal.Tipo & " multi=" & EventoAcutal.multiplicacion & " " & ValoresMultiplicadoresActuales())
    Exit Sub
EventoReaplicarTrasRecarga_Err:
    Call TraceError(Err.Number, Err.Description, "ModEventos.EventoReaplicarTrasRecarga", Erl)
End Sub

Public Function DescribirEvento(ByVal Hora As Byte) As String
    On Error GoTo DescribirEvento_Err
    Dim aviso As String
    aviso = "("
    Select Case Evento(Hora).Tipo
        Case 1
            aviso = aviso & "Oro multiplicado por " & Evento(Hora).multiplicacion & " - Duración: " & Evento(Hora).Duracion & " minutos"
        Case 2
            aviso = aviso & "Experiencia multiplicada por " & Evento(Hora).multiplicacion & " - Duración: " & Evento(Hora).Duracion & " minutos"
        Case 3
            aviso = aviso & "Recoleccion multiplicada por " & Evento(Hora).multiplicacion & " - Duración: " & Evento(Hora).Duracion & " minutos"
        Case 4
            aviso = aviso & "Dropeo multiplicado por " & Evento(Hora).multiplicacion & " - Duración: " & Evento(Hora).Duracion & " minutos"
        Case 5
            aviso = aviso & "Oro y experiencia multiplicados por " & Evento(Hora).multiplicacion & " - Duración: " & Evento(Hora).Duracion & " minutos"
        Case 6
            aviso = aviso & "Oro, experiencia y recoleccion multiplicados por " & Evento(Hora).multiplicacion & " - Duración: " & Evento(Hora).Duracion & " minutos"
        Case 7
            aviso = aviso & "Oro, experiencia, recoleccion y dropeo multiplicados por " & Evento(Hora).multiplicacion & " - Duración: " & Evento(Hora).Duracion & " minutos"
        Case Else
            aviso = aviso & "sin información"
    End Select
    aviso = aviso & ")"
    DescribirEvento = aviso
    Exit Function
DescribirEvento_Err:
    Call TraceError(Err.Number, Err.Description, "ModEventos.DescribirEvento", Erl)
End Function

Private Function AcotarValor(ByVal value As Double, ByVal minimo As Long, ByVal maximo As Long) As Long
    If value < minimo Then value = minimo
    If value > maximo Then value = maximo
    AcotarValor = CLng(value)
End Function

Public Sub CargarEventos()
    On Error GoTo CargarEventos_Err
    Dim i          As Byte
    Dim EventoStrg As String
    For i = 0 To 23
        EventoStrg = GetVar(IniPath & "Configuracion.ini", "EVENTOS", i)
        Evento(i).Tipo = AcotarValor(val(ReadField(1, EventoStrg, Asc("-"))), 0, 255)
        Evento(i).Duracion = AcotarValor(val(ReadField(2, EventoStrg, Asc("-"))), 0, INT16_MAX)
        Evento(i).multiplicacion = AcotarValor(val(ReadField(3, EventoStrg, Asc("-"))), 0, 255)
    Next i
    Exit Sub
CargarEventos_Err:
    Call TraceError(Err.Number, Err.Description, "ModEventos.CargarEventos", Erl)
End Sub

' /CREAREVENTO: the GM must be online (Quien). The command carries the duration in a Byte (max 255); longer events go through the door.
Public Sub ForzarEvento(ByVal Tipo As Byte, ByVal Duracion As Integer, ByVal multi As Byte, ByVal Quien As String)
    On Error GoTo ForzarEvento_Err
    Dim tUser As t_UserReference
    Dim problema As String
    Dim detalle As String
    Dim displayName As String
    tUser = NameIndex(Quien)
    If Not IsValidUserRef(tUser) Then
        Call LogError("Failed to force event, unknown user: " & Quien)
        Exit Sub
    End If
    problema = ValidarEvento(Tipo, Duracion, multi)
    Select Case problema
        Case "tipo_invalido"
            Call WriteLocaleMsg(tUser.ArrayIndex, MSG_TIPO_EVENTO_INVALIDO, e_TextChannel.TEXTCHANNEL_EVENT, e_FontTypeNames.FONTTYPE_New_Eventos) ' Msg2071="Tipo de evento invalido."
            Exit Sub
        Case "duracion_invalida"
            Call WriteLocaleMsg(tUser.ArrayIndex, MSG_DURACION_INVALIDA_MAXIMA_MINUTOS, e_TextChannel.TEXTCHANNEL_EVENT, e_FontTypeNames.FONTTYPE_New_Eventos) ' Msg2072="Duracion invalida. maxima 59 minutos." (stale text: the command allows 1..255)
            Exit Sub
        Case "multi_invalida"
            Select Case Tipo
                Case 2
                    Call WriteLocaleMsg(tUser.ArrayIndex, MSG_MULTIPLICACION_INVALIDA_MAXIMA_2074, e_TextChannel.TEXTCHANNEL_EVENT, e_FontTypeNames.FONTTYPE_New_Eventos) ' Msg2074="Multiplicacion invalida. maxima x2."
                Case 3
                    Call WriteLocaleMsg(tUser.ArrayIndex, MSG_MULTIPLICACION_INVALIDA_MAXIMA_2075, e_TextChannel.TEXTCHANNEL_EVENT, e_FontTypeNames.FONTTYPE_New_Eventos) ' Msg2075="Multiplicacion invalida. maxima x5."
                Case Else
                    Call WriteLocaleMsg(tUser.ArrayIndex, MSG_MULTIPLICACION_INVALIDA_MAXIMA, e_TextChannel.TEXTCHANNEL_EVENT, e_FontTypeNames.FONTTYPE_New_Eventos) ' Msg2073="Multiplicacion invalida. maxima x2."
            End Select
            Exit Sub
    End Select
    displayName = GetUserDisplayName(tUser.ArrayIndex)
    If LenB(displayName) = 0 Then
        displayName = Quien
    End If
    problema = ComenzarEvento(Tipo, Duracion, multi, displayName, "comando " & displayName, detalle)
    Select Case problema
        Case vbNullString
        Case "evento_activo"
            Call WriteLocaleMsg(tUser.ArrayIndex, MSG_HAY_EVENTO_CURSO_FINALICELO_FINEVENTO_PRIMERO, e_TextChannel.TEXTCHANNEL_EVENT, e_FontTypeNames.FONTTYPE_New_Eventos) ' Msg732=Ya hay un evento en curso. Finalicelo con /FINEVENTO primero.
        Case Else
            Call WriteLocaleMsg(tUser.ArrayIndex, MSG_HA_OCURRIDO_UN_ERROR_INTERNO_EN_EL_SERVIDOR_ESTAMOS_TRATANDO_DE_RESOLVERLO, e_TextChannel.TEXTCHANNEL_EVENT, e_FontTypeNames.FONTTYPE_New_Eventos) ' Msg1784 generic internal error
    End Select
    Exit Sub
ForzarEvento_Err:
    Call TraceError(Err.Number, Err.Description, "ModEventos.ForzarEvento", Erl)
End Sub

' Admin door (evento_iniciar). "" = started, otherwise the error code. detalle: antes[...] despues[...].
Public Function IniciarEventoAdmin(ByVal Tipo As Long, ByVal Duracion As Long, ByVal multi As Long, ByVal Quien As String, ByRef detalle As String) As String
    IniciarEventoAdmin = ComenzarEvento(Tipo, Duracion, multi, Quien, "puerta " & Quien, detalle)
End Function

Public Sub IniciarEvento(ByVal Tipo As TipoEvento, ByVal data As Variant)
    Select Case Tipo
        Case TipoEvento.Invasion
            Call IniciarInvasion(data)
    End Select
End Sub
' Official 210c286a: tala, mineria y pesca read the gathering multiplier from here. In AO20 the multiplier events
' (plan 2026-12-03-eventos-multiplicadores) already scale SvrConfig "RecoleccionMult" while they last, so the
' combined value is the setting itself; multiplying again by the event would double it.
Public Function GetGatheringMultiplier() As Double
    On Error GoTo GetGatheringMultiplier_Err
    GetGatheringMultiplier = SvrConfig.GetValue("RecoleccionMult")
    If GetGatheringMultiplier <= 0 Then GetGatheringMultiplier = 1
    Exit Function
GetGatheringMultiplier_Err:
    Call TraceError(Err.Number, Err.Description, "ModEventos.GetGatheringMultiplier", Erl)
    GetGatheringMultiplier = 1
End Function
