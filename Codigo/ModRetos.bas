Attribute VB_Name = "ModRetos"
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
Option Explicit
' Plan 27.001 ola 6 (05.002): tabla del enfriamiento anti win-trading. La clave es el CONJUNTO
' exacto de participantes: si cambia uno solo es otro enfrentamiento y arranca de cero.
' Es tabla fija a proposito: 256 entradas sobran para una ventana de 45 minutos.
Private Const MAX_HISTORIAL_RETOS As Integer = 256

Private Type t_HistorialReto
    Clave        As String
    Repeticiones As Integer
    UltimoTick   As Long
End Type
Private Const APUESTA_MAXIMA_DEFAULT    As Long = 100000000 'AO20: sin ApuestaMaxima en Retos.dat se conserva el tope vigente (el oficial usa 1000000)
Private Const PUNTAJE_ABANDONO          As Integer = 123
Private Const NPC_BANQUERO_RETO         As Integer = 3
Private Const SIN_CUENTA_REGRESIVA      As Integer = -1
' Ported from 1fa12989: vencimientos de una solicitud enviada y de un reto en cola, y reglas del reto normal
Private Const CHALLENGE_REQUEST_TIMEOUT_SECONDS As Long = 120
Private Const CHALLENGE_QUEUE_TIMEOUT_SECONDS   As Long = 300
Private Const RONDAS_MAXIMAS                    As Byte = 3
Private Const VICTORIAS_PARA_GANAR              As Byte = 2

Public Retos          As t_Retos
' Clave: indice del oferente. Valor: su nombre, para validar que el slot siga siendo suyo al salir de la cola (oficial 60fdb7b1)
Private ListaDeEspera As New Dictionary
' Ported from 1fa12989. Clave: indice del oferente. Valor: su nombre. Solicitudes enviadas o en cola, para los vencimientos
Private PendingRequests As New Dictionary
' Sala -> clave del enfrentamiento registrado en IniciarReto (solo si se registro uno).
' Permite deshacer el registro si el reto se cancela en la cuenta regresiva.
Private ClavesSalas As New Dictionary
Private HistorialRetos(0 To MAX_HISTORIAL_RETOS - 1) As t_HistorialReto

Public Sub CargarInfoRetos()
    On Error GoTo CargarInfoRetos_Err
    Dim File As clsIniManager
    Set File = New clsIniManager
    Call File.Initialize(DatPath & "Retos.dat")
    With Retos
        .TamañoMaximoEquipo = val(File.GetValue("Retos", "MaximoEquipo"))
        .ApuestaMinima = val(File.GetValue("Retos", "ApuestaMinima"))
        .ApuestaMaxima = val(File.GetValue("Retos", "ApuestaMaxima"))
        If .ApuestaMaxima <= 0 Then .ApuestaMaxima = APUESTA_MAXIMA_DEFAULT
        .ImpuestoApuesta = val(File.GetValue("Retos", "ImpuestoApuesta"))
        .DuracionMaxima = val(File.GetValue("Retos", "DuracionMaxima"))
        .TiempoGuardarItems = LeerRetoAcotado(File, "TiempoGuardarItems", 60, 32767)
        .FactorK = LeerRetoAcotado(File, "FactorK", 24, 32767)
        .NivelMinimoELO = LeerRetoAcotado(File, "NivelMinimoELO", 35, 255)
        .MaximoRetosSeguidos = LeerRetoAcotado(File, "MaximoRetosSeguidos", 3, 32767)
        .MinutosEnfriamiento = LeerRetoAcotado(File, "MinutosEnfriamiento", 45, 32767)
        ' Defaults obligatorios (en LeerRetoAcotado): el binario y el .dat se despliegan por separado. Con un
        ' .dat viejo FactorK quedaria en 0 y el ELO de todo el servidor se congelaria sin
        ' que nadie se entere.
        #If DEBUGGING Then
            .TiempoConteo = 3
        #Else
            .TiempoConteo = val(File.GetValue("Retos", "TiempoConteo"))
        #End If
        .TotalSalas = val(File.GetValue("Salas", "Cantidad"))
        If .TotalSalas <= 0 Then Exit Sub
        ReDim .Salas(1 To .TotalSalas)
        .SalasLibres = .TotalSalas
        .AnchoSala = val(File.GetValue("Salas", "Ancho"))
        .AltoSala = val(File.GetValue("Salas", "Alto"))
        Dim Sala As Integer, SalaStr As String
        For Sala = 1 To .TotalSalas
            SalaStr = "Sala" & Sala
            With .Salas(Sala)
                .PosIzquierda.Map = val(File.GetValue(SalaStr, "Mapa"))
                .PosIzquierda.x = val(File.GetValue(SalaStr, "X"))
                .PosIzquierda.y = val(File.GetValue(SalaStr, "Y"))
                .PosDerecha.Map = .PosIzquierda.Map
                .PosDerecha.x = .PosIzquierda.x + Retos.AnchoSala - 1
                .PosDerecha.y = .PosIzquierda.y + Retos.AltoSala - 1
            End With
        Next
    End With
    Set File = Nothing
    Exit Sub
CargarInfoRetos_Err:
    Call TraceError(Err.Number, Err.Description, "ModRetos.CargarInfoRetos", Erl)
End Sub

' Lee un entero de Retos.dat acotado a 1..Maximo; fuera de rango (o 0/vacio) cae al default.
' val() devuelve Double: asignarlo directo a un Byte/Integer con un valor enorme da error 6.
Private Function LeerRetoAcotado(ByVal File As clsIniManager, ByVal Clave As String, ByVal ValorDefault As Long, ByVal Maximo As Long) As Long
    Dim Valor As Double
    Valor = val(File.GetValue("Retos", Clave))
    If Valor < 1# Or Valor > CDbl(Maximo) Then
        LeerRetoAcotado = ValorDefault
    Else
        LeerRetoAcotado = CLng(Fix(Valor))
    End If
End Function

Public Sub CrearReto(ByVal UserIndex As Integer, ByVal JugadoresStr As String, ByVal Apuesta As Long, ByVal PocionesMaximas As Integer, ByVal CaenItems As Boolean)
    On Error GoTo ErrHandler
    With UserList(UserIndex)
        If .flags.SolicitudReto.Estado <> e_SolicitudRetoEstado.Libre Then
            Call CancelarSolicitudReto(UserIndex, MSG_RETO_CANCELO_SOLICITUD, .name)
        ElseIf IsValidUserRef(.flags.AceptoReto) Then
            Call CancelarSolicitudReto(.flags.AceptoReto.ArrayIndex, MSG_RETO_CANCELO_ADMISION, .name)
        End If
        Dim TamanoReal As Byte: TamanoReal = Retos.TamañoMaximoEquipo * 2 - 1
        If LenB(JugadoresStr) <= 0 Then
            Call WriteLocaleMsg(UserIndex, MSG_RETO_LISTA_INVALIDA, e_TextChannel.TEXTCHANNEL_EVENT, e_FontTypeNames.FONTTYPE_New_Eventos, CStr(Retos.TamañoMaximoEquipo)) ' Msg2365=La lista de jugadores no es válida: los equipos deben ser parejos y de hasta ¬1 jugadores.
            Exit Sub
        End If
        Dim Jugadores() As String: Jugadores = Split(JugadoresStr, ";")
        If UBound(Jugadores) > TamanoReal - 1 Or UBound(Jugadores) Mod 2 = 1 Then
            Call WriteLocaleMsg(UserIndex, MSG_RETO_LISTA_INVALIDA, e_TextChannel.TEXTCHANNEL_EVENT, e_FontTypeNames.FONTTYPE_New_Eventos, CStr(Retos.TamañoMaximoEquipo)) ' Msg2365=La lista de jugadores no es válida: los equipos deben ser parejos y de hasta ¬1 jugadores.
            Exit Sub
        End If
        Dim nombreRepetido As String
        nombreRepetido = NombreRepetidoEnReto(.name, Jugadores)
        If LenB(nombreRepetido) > 0 Then
            Call WriteLocaleMsg(UserIndex, MSG_NO_USUARIO_PUEDE_JUGAR_RETO_MOMENTO, e_TextChannel.TEXTCHANNEL_EVENT, e_FontTypeNames.FONTTYPE_New_Eventos, nombreRepetido) ' Msg1445=El usuario ¬1 no puede jugar un reto en este momento.
            Exit Sub
        End If
        Dim MaxIndexEquipo As Integer: MaxIndexEquipo = UBound(Jugadores) \ 2
        If Apuesta < Retos.ApuestaMinima Then
            Call WriteLocaleMsg(UserIndex, MSG_APUESTA_MINIMA_MONEDAS_ORO, e_TextChannel.TEXTCHANNEL_EVENT, e_FontTypeNames.FONTTYPE_New_Eventos, PonerPuntos(Retos.ApuestaMinima)) ' Msg1958=La apuesta mínima es de ¬1 monedas de oro.
            Exit Sub
        End If
        If Apuesta > Retos.ApuestaMaxima Then
            Call WriteLocaleMsg(UserIndex, MSG_APUESTA_MAXIMA_MONEDAS_ORO, e_TextChannel.TEXTCHANNEL_EVENT, e_FontTypeNames.FONTTYPE_New_Eventos, PonerPuntos(Retos.ApuestaMaxima)) ' Msg2335=La apuesta máxima es de ¬1 monedas de oro.
            Exit Sub
        End If
        If Not CanJoinChallenge(UserIndex, True) Then Exit Sub
        If .Stats.GLD < Apuesta Then
            ' Msg588=No tienes el oro suficiente.
            Call WriteLocaleMsg(UserIndex, MSG_NO_TIENES_ORO_SUFICIENTE, e_TextChannel.TEXTCHANNEL_EVENT, e_FontTypeNames.FONTTYPE_New_Eventos)
            Exit Sub
        End If
        If PocionesMaximas >= 0 Then
            If CountHealthPotions(UserIndex) > PocionesMaximas Then
                Call WriteLocaleMsg(UserIndex, MSG_TIENES_DEMASIADAS_POCIONES_ROJAS_CANTIDAD_MAXIMA_1443, e_TextChannel.TEXTCHANNEL_EVENT, e_FontTypeNames.FONTTYPE_New_Eventos, PocionesMaximas) ' Msg1443=Tienes demasiadas pociones rojas (Cantidad máxima: ¬1).
                Exit Sub
            End If
        End If
        With .flags.SolicitudReto
            .Apuesta = Apuesta
            .PocionesMaximas = PocionesMaximas
            .CaenItems = CaenItems
            ReDim .Jugadores(0 To UBound(Jugadores))
            Dim i       As Integer, tIndex As t_UserReference
            Dim Equipo1 As String, Equipo2 As String
            Equipo1 = UserList(UserIndex).name
            For i = 0 To UBound(.Jugadores)
                With .Jugadores(i)
                    If EsGmChar(Jugadores(i)) Then
                        Call WriteLocaleMsg(UserIndex, MSG_PUEDES_JUGAR_RETOS_ADMINISTRADORES, e_TextChannel.TEXTCHANNEL_EVENT, e_FontTypeNames.FONTTYPE_New_Eventos) ' Msg1444=¡No puedes jugar retos con administradores!
                        Exit Sub
                    End If
                    tIndex = NameIndex(Jugadores(i))
                    If Not IsValidUserRef(tIndex) Then
                        Call WriteLocaleMsg(UserIndex, MSG_NO_USUARIO_PUEDE_JUGAR_RETO_MOMENTO, e_TextChannel.TEXTCHANNEL_EVENT, e_FontTypeNames.FONTTYPE_New_Eventos, Jugadores(i)) ' Msg1445=El usuario ¬1 no puede jugar un reto en este momento.
                        Exit Sub
                    End If
                    If Not CanJoinChallenge(tIndex.ArrayIndex, False) Then
                        Call WriteLocaleMsg(UserIndex, MSG_NO_USUARIO_PUEDE_JUGAR_RETO_MOMENTO, e_TextChannel.TEXTCHANNEL_EVENT, e_FontTypeNames.FONTTYPE_New_Eventos, UserList(tIndex.ArrayIndex).name) ' Msg1445=El usuario ¬1 no puede jugar un reto en este momento.
                        Exit Sub
                    End If
                    .CurIndex = tIndex
                    .nombre = UserList(.CurIndex.ArrayIndex).name
                    .Aceptado = False
                    If i Mod 2 Then
                        Equipo1 = Equipo1 & IIf((i + 1) \ 2 < MaxIndexEquipo, ", ", " y ") & .nombre
                    Else
                        If LenB(Equipo2) > 0 Then
                            Equipo2 = Equipo2 & IIf(i \ 2 < MaxIndexEquipo, ", ", " y ") & .nombre
                        Else
                            Equipo2 = .nombre
                        End If
                    End If
                End With
            Next
            ' Freno anti win-trading EN LA PUERTA: con los nombres ya resueltos pero antes de
            ' mandar una sola invitacion, y solo cuando el reto moveria ELO.
            If RetoOtorgaElo(UserIndex) Then
                Dim MinutosFaltan As Long
                MinutosFaltan = MinutosParaRepetir(ClaveEnfrentamiento(UserIndex))
                If MinutosFaltan > 0 Then
                    Call WriteConsoleMsg(UserIndex, "Ya jugaste " & Retos.MaximoRetosSeguidos & " retos seguidos contra ese mismo equipo. Faltan " & MinutosFaltan & " minutos para poder repetirlo.", e_TextChannel.TEXTCHANNEL_EVENT, e_FontTypeNames.FONTTYPE_New_Eventos)
                    Exit Sub
                End If
            End If
            Dim invitationExtra As String
            Dim detailMessageId As Integer
            Dim detailExtra     As String
            invitationExtra = UserList(UserIndex).name & Chr$(172) & UserList(UserIndex).Stats.ELV
            detailMessageId = IIf(CaenItems, MSG_RETO_DETALLE_CON_ITEMS, MSG_RETO_DETALLE)
            detailExtra = Equipo1 & Chr$(172) & Equipo2 & Chr$(172) & PonerPuntos(Apuesta)
            For i = 0 To UBound(.Jugadores)
                With .Jugadores(i)
                    Call WriteLocaleMsg(.CurIndex.ArrayIndex, MSG_RETO_INVITACION, e_TextChannel.TEXTCHANNEL_EVENT, e_FontTypeNames.FONTTYPE_New_Eventos, invitationExtra)
                    Call WriteLocaleMsg(.CurIndex.ArrayIndex, detailMessageId, e_TextChannel.TEXTCHANNEL_EVENT, e_FontTypeNames.FONTTYPE_New_Eventos, detailExtra)
                    If PocionesMaximas >= 0 Then
                        Call WriteLocaleMsg(.CurIndex.ArrayIndex, MSG_RETO_MAXIMO_POCIONES, e_TextChannel.TEXTCHANNEL_EVENT, e_FontTypeNames.FONTTYPE_New_Eventos, CStr(PocionesMaximas))
                    End If
                    Call WriteLocaleMsg(.CurIndex.ArrayIndex, MSG_RETO_ESCRIBE_ACEPTAR, e_TextChannel.TEXTCHANNEL_EVENT, e_FontTypeNames.FONTTYPE_New_Eventos, UCase$(UserList(UserIndex).name))
                End With
            Next
            .Estado = e_SolicitudRetoEstado.Enviada
        End With
        Call TrackPendingRequest(UserIndex)
        Call WriteLocaleMsg(UserIndex, MSG_ENVIADO_SOLICITUD_SIGUIENTE_RETO, e_TextChannel.TEXTCHANNEL_EVENT, e_FontTypeNames.FONTTYPE_New_Eventos) ' Msg1446=Has enviado una solicitud para el siguiente reto:
        Call WriteLocaleMsg(UserIndex, detailMessageId, e_TextChannel.TEXTCHANNEL_EVENT, e_FontTypeNames.FONTTYPE_New_Eventos, detailExtra)
        If PocionesMaximas >= 0 Then
            Call WriteLocaleMsg(UserIndex, MSG_RETO_MAXIMO_POCIONES, e_TextChannel.TEXTCHANNEL_EVENT, e_FontTypeNames.FONTTYPE_New_Eventos, CStr(PocionesMaximas))
        End If
        Call WriteLocaleMsg(UserIndex, MSG_ESCRIBE_CANCELAR_ANULAR_SOLICITUD, e_TextChannel.TEXTCHANNEL_EVENT, e_FontTypeNames.FONTTYPE_New_Eventos) ' Msg1447=Escribe /CANCELAR para anular la solicitud.
    End With
    Exit Sub
ErrHandler:
    Call TraceError(Err.Number, Err.Description, "ModRetos.CrearReto", Erl)
End Sub

Public Sub AceptarReto(ByVal UserIndex As Integer, ByVal OferenteName As String)
    On Error GoTo ErrHandler
    If Not CanJoinChallenge(UserIndex, True) Then Exit Sub
    If EsGmChar(OferenteName) Then
        Call WriteLocaleMsg(UserIndex, MSG_NO_PUEDES_JUGAR_RETOS_ADMINISTRADORES, e_TextChannel.TEXTCHANNEL_EVENT, e_FontTypeNames.FONTTYPE_New_Eventos, vbNullString) ' Msg1959=¡No puedes jugar retos con administradores!
        Exit Sub
    End If
    Dim Oferente As t_UserReference
    Oferente = NameIndex(OferenteName)
    If Not IsValidUserRef(Oferente) Then
        Call WriteLocaleMsg(UserIndex, MSG_NO_CONECTADO, e_TextChannel.TEXTCHANNEL_EVENT, e_FontTypeNames.FONTTYPE_New_Eventos, OferenteName) ' Msg1960=¬1 no está conectado.
        Exit Sub
    End If
    ' Oficial 1335a4cc: no se puede aceptar el reto propio
    If Oferente.ArrayIndex = UserIndex Then
        Call WriteLocaleMsg(UserIndex, MSG_NO_INVITADO_NINGUN_RETO_SIDO_CANCELADO, e_TextChannel.TEXTCHANNEL_EVENT, e_FontTypeNames.FONTTYPE_New_Eventos, UserList(UserIndex).name) ' Msg1961=¬1 no te ha invitado a ningún reto o ha sido cancelado.
        Exit Sub
    End If
    With UserList(UserIndex)
        ' Si ya habia aceptado este mismo reto, solo se le recuerda: no se cancela nada
        If IsValidUserRef(.flags.AceptoReto) Then
            If .flags.AceptoReto.ArrayIndex = Oferente.ArrayIndex Then
                Call WriteLocaleMsg(UserIndex, MSG_HAS_ACEPTADO_RETO, e_TextChannel.TEXTCHANNEL_EVENT, e_FontTypeNames.FONTTYPE_New_Eventos, UserList(Oferente.ArrayIndex).name) ' Msg1964=Has aceptado el reto de ¬1.
                Exit Sub
            End If
        End If
        ' Recien con la aceptacion valida se cancela lo que tenia armado
        If .flags.SolicitudReto.Estado <> e_SolicitudRetoEstado.Libre Then
            Call CancelarSolicitudReto(UserIndex, MSG_RETO_CANCELO_SOLICITUD, .name)
        ElseIf IsValidUserRef(.flags.AceptoReto) Then
            Call CancelarSolicitudReto(.flags.AceptoReto.ArrayIndex, MSG_RETO_CANCELO_ADMISION, .name)
        End If
    End With
    With UserList(Oferente.ArrayIndex).flags.SolicitudReto
        Dim JugadorIndex As Integer
        JugadorIndex = IndiceJugadorEnSolicitud(UserIndex, Oferente.ArrayIndex)
        If JugadorIndex < 0 Then
            Call WriteLocaleMsg(UserIndex, MSG_NO_INVITADO_NINGUN_RETO_SIDO_CANCELADO, e_TextChannel.TEXTCHANNEL_EVENT, e_FontTypeNames.FONTTYPE_New_Eventos, UserList(Oferente.ArrayIndex).name) ' Msg1961=¬1 no te ha invitado a ningún reto o ha sido cancelado.
            Exit Sub
        End If
        If UserList(UserIndex).Stats.GLD < .Apuesta Then
            Call WriteLocaleMsg(UserIndex, MSG_NECESITAS_MONEDAS_ORO_ACEPTAR_RETO, e_TextChannel.TEXTCHANNEL_EVENT, e_FontTypeNames.FONTTYPE_New_Eventos, PonerPuntos(.Apuesta)) ' Msg1962=Necesitas al menos ¬1 monedas de oro para aceptar este reto.
            Exit Sub
        End If
        If .PocionesMaximas >= 0 Then
            If CountHealthPotions(UserIndex) > .PocionesMaximas Then
                Call WriteLocaleMsg(UserIndex, MSG_TIENES_DEMASIADAS_POCIONES_ROJAS_CANTIDAD_MAXIMA, e_TextChannel.TEXTCHANNEL_EVENT, e_FontTypeNames.FONTTYPE_New_Eventos, .PocionesMaximas) ' Msg1963=Tienes demasiadas pociones rojas (Cantidad máxima: ¬1).
                Exit Sub
            End If
        End If
        Call MensajeATodosSolicitud(Oferente.ArrayIndex, MSG_RETO_JUGADOR_ACEPTO, UserList(UserIndex).name, e_FontTypeNames.FONTTYPE_INFO)
        .Jugadores(JugadorIndex).Aceptado = True
        Call SetUserRef(.Jugadores(JugadorIndex).CurIndex, UserIndex)
        UserList(UserIndex).flags.AceptoReto = Oferente
        Call WriteLocaleMsg(UserIndex, MSG_HAS_ACEPTADO_RETO, e_TextChannel.TEXTCHANNEL_EVENT, e_FontTypeNames.FONTTYPE_New_Eventos, UserList(Oferente.ArrayIndex).name) ' Msg1964=Has aceptado el reto de ¬1.
        Dim FaltanAceptar As String
        Dim i             As Integer
        For i = 0 To UBound(.Jugadores)
            If Not .Jugadores(i).Aceptado Then
                FaltanAceptar = FaltanAceptar & .Jugadores(i).nombre & " - "
            End If
        Next
        If LenB(FaltanAceptar) > 0 Then
            FaltanAceptar = Left$(FaltanAceptar, Len(FaltanAceptar) - 3)
            Call MensajeATodosSolicitud(Oferente.ArrayIndex, MSG_RETO_FALTAN_ACEPTAR, FaltanAceptar, e_FontTypeNames.FONTTYPE_New_Gris)
            Exit Sub
        End If
        Call MensajeATodosSolicitud(Oferente.ArrayIndex, MSG_RETO_TODOS_ACEPTARON, vbNullString, e_FontTypeNames.FONTTYPE_New_Gris)
        Call BuscarSala(Oferente.ArrayIndex)
    End With
    Exit Sub
ErrHandler:
    Call TraceError(Err.Number, Err.Description, "ModRetos.AceptarReto", Erl)
End Sub

Public Sub CancelarSolicitudReto(ByVal Oferente As Integer, ByVal MessageId As Integer, ByVal MessageExtra As String)
    On Error GoTo ErrHandler
    With UserList(Oferente).flags.SolicitudReto
        If .Estado = e_SolicitudRetoEstado.EnCola Then
            If ListaDeEspera.Exists(Oferente) Then Call ListaDeEspera.Remove(Oferente)
        End If
        .Estado = e_SolicitudRetoEstado.Libre
        Dim i As Integer, tUser As t_UserReference
        ' Enviamos a los invitados
        For i = 0 To UBound(.Jugadores)
            tUser = NameIndex(.Jugadores(i).nombre)
            If IsValidUserRef(tUser) Then
                Call WriteLocaleMsg(tUser.ArrayIndex, MessageId, e_TextChannel.TEXTCHANNEL_EVENT, e_FontTypeNames.FONTTYPE_New_Eventos, MessageExtra)
                Call WriteLocaleMsg(tUser.ArrayIndex, MSG_RETO_SIDO_CANCELADO, e_TextChannel.TEXTCHANNEL_EVENT, e_FontTypeNames.FONTTYPE_New_Eventos, vbNullString) ' Msg1965=El reto ha sido cancelado.
                If .Jugadores(i).Aceptado Then
                    Call SetUserRef(UserList(tUser.ArrayIndex).flags.AceptoReto, 0)
                End If
            End If
        Next
        ' Y al oferente por separado
        Call WriteLocaleMsg(Oferente, MessageId, e_TextChannel.TEXTCHANNEL_EVENT, e_FontTypeNames.FONTTYPE_New_Eventos, MessageExtra)
        Call WriteLocaleMsg(Oferente, MSG_RETO_SIDO_CANCELADO, e_TextChannel.TEXTCHANNEL_EVENT, e_FontTypeNames.FONTTYPE_New_Eventos, vbNullString) ' Msg1965=El reto ha sido cancelado.
    End With
    Exit Sub
ErrHandler:
    Call TraceError(Err.Number, Err.Description, "ModRetos.CancelarSolicitudReto", Erl)
End Sub

Private Sub BuscarSala(ByVal Oferente As Integer)
    On Error GoTo ErrHandler
    With UserList(Oferente).flags.SolicitudReto
        If Retos.SalasLibres <= 0 Then
            ' Plan 05.002 ola 1: el estado EnCola no se asignaba NUNCA, asi que el guard de
            ' CancelarSolicitudReto no disparaba y el oferente quedaba en ListaDeEspera para
            ' siempre: al liberarse una sala se le arrancaba un reto que ya habia cancelado.
            .Estado = e_SolicitudRetoEstado.EnCola
            ListaDeEspera.Item(Oferente) = UserList(Oferente).name
            Call TrackPendingRequest(Oferente)
            Call MensajeATodosSolicitud(Oferente, MSG_RETO_SIN_SALAS, vbNullString, e_FontTypeNames.FONTTYPE_FIGHT)
            Exit Sub
        End If
        Dim Sala As Integer, SalaAleatoria As Integer
        SalaAleatoria = RandomNumber(1, Retos.SalasLibres)
        For Sala = 1 To Retos.TotalSalas
            If Not Retos.Salas(Sala).EnUso Then
                SalaAleatoria = SalaAleatoria - 1
                If SalaAleatoria = 0 Then Exit For
            End If
        Next
        ' Oficial 1335a4cc: contador desincronizado, no hay ninguna sala libre de verdad: el reto espera en la cola
        If Sala > Retos.TotalSalas Then
            Call LogError("ModRetos.BuscarSala: SalasLibres desincronizado (" & Retos.SalasLibres & ")")
            .Estado = e_SolicitudRetoEstado.EnCola
            ListaDeEspera.Item(Oferente) = UserList(Oferente).name
            Call TrackPendingRequest(Oferente)
            Call MensajeATodosSolicitud(Oferente, MSG_RETO_SIN_SALAS, vbNullString, e_FontTypeNames.FONTTYPE_FIGHT)
            Exit Sub
        End If
        Call IniciarReto(Oferente, Sala)
    End With
    Exit Sub
ErrHandler:
    Call TraceError(Err.Number, Err.Description, "ModRetos.BuscarSala", Erl)
End Sub

Private Sub IniciarReto(ByVal Oferente As Integer, ByVal Sala As Integer)
    On Error GoTo ErrHandler
    ' Ported from 1fa12989: IniciarReto solo arma los equipos desde la solicitud; el arranque es StartChallengeFight
    Dim challengePlayers() As t_UserReference
    Dim challengeRules     As t_ChallengeRules
    Dim matchKey           As String
    Dim playerSlot         As Integer
    Dim invitedIndex       As Integer
    Dim coinSide           As Byte
    ' Última comprobación de si todos pueden entrar/pagar
    If Not TodosPuedenReto(Oferente) Then Exit Sub
    challengeRules = BuildNormalChallengeRules(Oferente)
    ' Clave del enfriamiento anti win-trading: sale de la solicitud, antes de liberarla
    matchKey = ClaveEnfrentamiento(Oferente)
    With UserList(Oferente).flags.SolicitudReto
        ReDim challengePlayers(0 To UBound(.Jugadores) + 1)
        ' Moneda 50-50: el oferente va al inicio (equipo izquierdo) o al final (equipo derecho)
        coinSide = RandomNumber(0, 1)
        If coinSide = 0 Then
            Call SetUserRef(challengePlayers(playerSlot), Oferente)
            playerSlot = playerSlot + 1
        End If
        ' Índices pares = equipo izquierdo, impares = equipo derecho (el array empieza en cero)
        For invitedIndex = 0 To UBound(.Jugadores)
            challengePlayers(playerSlot) = .Jugadores(invitedIndex).CurIndex
            playerSlot = playerSlot + 1
            Call SetUserRef(UserList(.Jugadores(invitedIndex).CurIndex.ArrayIndex).flags.AceptoReto, 0)
        Next
        If coinSide = 1 Then
            Call SetUserRef(challengePlayers(playerSlot), Oferente)
        End If
        ' La solicitud ya no se necesita
        .Estado = e_SolicitudRetoEstado.Libre
    End With
    Call StartChallengeFight(Sala, challengePlayers, challengeRules, matchKey)
    Exit Sub
ErrHandler:
    Call TraceError(Err.Number, Err.Description, "ModRetos.IniciarReto", Erl)
End Sub

' Ported from 1fa12989: unico punto de arranque de un combate en sala, con las reglas ya armadas. Se conserva
' lo nuestro: foto del ELO al arrancar, ELO apagado por misma IP/PC, enfriamiento anti win-trading y vigia del oro.
Private Sub StartChallengeFight(ByVal Sala As Integer, ByRef Players() As t_UserReference, ByRef Rules As t_ChallengeRules, ByVal MatchKey As String)
    On Error GoTo StartChallengeFight_Err
    Dim indiceJugador As Integer
    Dim playerIndex   As Integer
    Dim playerTeam    As e_EquipoReto
    Dim betStr        As String
    Dim EloSumaIzq    As Long
    Dim EloSumaDer    As Long
    betStr = PonerPuntos(Rules.Bet)
    With Retos.Salas(Sala)
        .Rules = Rules
        .EnUso = True
        .Fase = e_FaseReto.EnJuego
        .TiempoItems = 0
        .Puntaje = 0
        .Ronda = 1
        .RoundsPlayed = 0
        .LastRoundWinner = e_EquipoReto.Izquierda
        .HeldItemCount = 0
        Erase .HeldItems
        Erase .HeldItemTeams
        .TiempoRestante = Retos.DuracionMaxima
        .Jugadores = Players
        ' Índices pares = izquierda, impares = derecha
        .TamañoEquipoIzq = (UBound(.Jugadores) \ 2) + 1
        .TamañoEquipoDer = (UBound(.Jugadores) + 1) \ 2
        ' Foto del ELO y del plantel. Todo lo que el rating necesita se congela aca: si se
        ' leyera al final, el que abandona le cambiaria el rating al rival y el gate de
        ' nivel se evaluaria sobre los sobrevivientes.
        ReDim .EloSaldado(0 To UBound(.Jugadores))
        .TamañoInicialIzq = .TamañoEquipoIzq
        .TamañoInicialDer = .TamañoEquipoDer
        .EloHabilitado = Rules.AppliesElo
        .EloPromedioIzq = 0
        .EloPromedioDer = 0
        For indiceJugador = 0 To UBound(.Jugadores)
            .EloSaldado(indiceJugador) = False
            If IsValidUserRef(.Jugadores(indiceJugador)) Then
                If UserList(.Jugadores(indiceJugador).ArrayIndex).Stats.ELV < Retos.NivelMinimoELO Then .EloHabilitado = False
                If indiceJugador Mod 2 = 0 Then
                    EloSumaIzq = EloSumaIzq + UserList(.Jugadores(indiceJugador).ArrayIndex).Stats.ELO
                Else
                    EloSumaDer = EloSumaDer + UserList(.Jugadores(indiceJugador).ArrayIndex).Stats.ELO
                End If
            Else
                ' Falta alguien antes de empezar: mejor no mover rating que inventarlo.
                .EloHabilitado = False
            End If
        Next indiceJugador
        ' Plan 2026-10-29 E1b (duenio: "aplica la regla de misma IP tambien al ELO de retos"): si dos
        ' RIVALES comparten IP publica real o PC (misma regla, exclusiones y toggle que los kills,
        ' modAntitrampa) el reto se juega igual pero el ELO no se mueve para nadie. La apuesta no cambia.
        .EloMismoOrigen = False
        If .EloHabilitado Then
            If RetoRivalesMismoOrigen(Sala) Then
                .EloHabilitado = False
                .EloMismoOrigen = True
            End If
        End If
        If .TamañoInicialIzq > 0 Then .EloPromedioIzq = EloSumaIzq \ CLng(.TamañoInicialIzq)
        If .TamañoInicialDer > 0 Then .EloPromedioDer = EloSumaDer \ CLng(.TamañoInicialDer)
        ' Recien aca se registra el enfrentamiento para el enfriamiento: una solicitud que
        ' se cancela o que nunca arranca no gasta uno de los retos permitidos.
        If ClavesSalas.Exists(Sala) Then Call ClavesSalas.Remove(Sala)
        If .EloHabilitado And LenB(MatchKey) > 0 Then
            ClavesSalas.Add Sala, MatchKey
            Call RegistrarEnfrentamiento(MatchKey)
        End If
        For indiceJugador = 0 To UBound(.Jugadores)
            playerIndex = .Jugadores(indiceJugador).ArrayIndex
            If indiceJugador Mod 2 = 0 Then
                playerTeam = e_EquipoReto.Izquierda
            Else
                playerTeam = e_EquipoReto.Derecha
            End If
            Call PreparePlayerForChallenge(playerIndex, Sala, playerTeam)
            If Rules.Bet > 0 Then
                ' Le cobramos
                Call VigiaFuente(playerIndex, "reto")  ' E2 vigia (modVigia)
                UserList(playerIndex).Stats.GLD = UserList(playerIndex).Stats.GLD - Rules.Bet
                Call WriteUpdateGold(playerIndex)
                Call WriteLocaleMsg(playerIndex, MSG_OTORGAS_MONEDAS_ORO_POZO_RETO, e_TextChannel.TEXTCHANNEL_EVENT, e_FontTypeNames.FONTTYPE_New_Eventos, betStr) ' Msg1966=Otorgas ¬1 monedas de oro al pozo del reto.
            End If
            Call WriteLocaleMsg(playerIndex, MSG_COMENZADO_RETO, e_TextChannel.TEXTCHANNEL_EVENT, e_FontTypeNames.FONTTYPE_New_Eventos, vbNullString) ' Msg1967=¡Ha comenzado el reto!
            Call WriteLocaleMsg(playerIndex, MSG_ADMITIR_DERROTA_ESCRIBE_ABANDONAR, e_TextChannel.TEXTCHANNEL_EVENT, e_FontTypeNames.FONTTYPE_New_Eventos, vbNullString) ' Msg1968=Para admitir la derrota escribe /ABANDONAR.
        Next indiceJugador
    End With
    Retos.SalasLibres = Retos.SalasLibres - 1
    Call iniciarRonda(Sala)
    Exit Sub
StartChallengeFight_Err:
    Call TraceError(Err.Number, Err.Description, "ModRetos.StartChallengeFight", Erl)
End Sub

' Ported from 1fa12989: deja a un jugador listo para pelear en la sala (cancela lo pendiente, desmonta, deja de
' navegar, corta runas o /HOGAR, flags, posicion de retorno y dano del desempate en cero).
Private Sub PreparePlayerForChallenge(ByVal UserIndex As Integer, ByVal Sala As Integer, ByVal Equipo As e_EquipoReto)
    On Error GoTo PreparePlayerForChallenge_Err
    With UserList(UserIndex)
        ' Si tenia otra solicitud pendiente (propia o aceptada), se cancela
        If .flags.SolicitudReto.Estado <> e_SolicitudRetoEstado.Libre Then
            Call CancelarSolicitudReto(UserIndex, MSG_RETO_CANCELO_SOLICITUD, .name)
        ElseIf IsValidUserRef(.flags.AceptoReto) Then
            Call CancelarSolicitudReto(.flags.AceptoReto.ArrayIndex, MSG_RETO_CANCELO_ADMISION, .name)
        End If
        If .flags.Montado <> 0 Then
            Call DoMontar(UserIndex, ObjData(.invent.EquippedSaddleObjIndex), .invent.EquippedSaddleSlot, True)
        End If
        If .flags.Nadando <> 0 Or .flags.Navegando <> 0 Then
            Call DoNavega(UserIndex, ObjData(.invent.EquippedShipObjIndex), .invent.EquippedShipSlot)
        End If
        ' Una runa o /HOGAR en curso no puede completarse dentro de la arena
        If .Counters.TimerBarra > 0 Then
            Call CancelPendingAction(UserIndex)
        End If
        .flags.EnReto = True
        .flags.EquipoReto = Equipo
        .flags.SalaReto = Sala
        .flags.LastPos = .pos
        .flags.ChallengeDamageDealt = 0
    End With
    Exit Sub
PreparePlayerForChallenge_Err:
    Call TraceError(Err.Number, Err.Description, "ModRetos.PreparePlayerForChallenge", Erl)
End Sub

Private Function BuildNormalChallengeRules(ByVal Oferente As Integer) As t_ChallengeRules
    On Error GoTo BuildNormalChallengeRules_Err
    With UserList(Oferente).flags.SolicitudReto
        BuildNormalChallengeRules.Bet = .Apuesta
        BuildNormalChallengeRules.MaxPotions = .PocionesMaximas
        BuildNormalChallengeRules.DropItems = .CaenItems
        ' Un reto por items se desempata al agotarse el tiempo (ResolveTimeoutTiebreak)
        BuildNormalChallengeRules.AllowsDraw = Not .CaenItems
    End With
    BuildNormalChallengeRules.MaxRounds = RONDAS_MAXIMAS
    BuildNormalChallengeRules.WinsToWin = VICTORIAS_PARA_GANAR
    BuildNormalChallengeRules.AppliesElo = True
    BuildNormalChallengeRules.AnnounceResult = True
    Exit Function
BuildNormalChallengeRules_Err:
    Call TraceError(Err.Number, Err.Description, "ModRetos.BuildNormalChallengeRules", Erl)
End Function

Private Sub iniciarRonda(ByVal Sala As Integer)
    On Error GoTo iniciarRonda_Err
    With Retos.Salas(Sala)
        Dim i As Integer, tUser As t_UserReference
        For i = 0 To UBound(.Jugadores)
            tUser = .Jugadores(i)
            If IsValidUserRef(tUser) Then
                Call RevivirYLimpiar(tUser.ArrayIndex)
                ' Usando el número de ronda y el índice, decidimos el lado al que corresponde
                If (.Ronda + i) Mod 2 = 1 Then
                    ' Lado izquierdo
                    Call WarpToLegalPos(tUser.ArrayIndex, .PosIzquierda.Map, .PosIzquierda.x, .PosIzquierda.y, True)
                Else
                    ' Lado derecho
                    Call WarpToLegalPos(tUser.ArrayIndex, .PosDerecha.Map, .PosDerecha.x, .PosDerecha.y, True)
                End If
                ' Si usamos el conteo
                If Retos.TiempoConteo > 0 Then
                    ' Le ponemos el conteo
                    UserList(tUser.ArrayIndex).Counters.CuentaRegresiva = Retos.TiempoConteo
                    ' Lo stoppeamos
                    Call WriteStopped(tUser.ArrayIndex, True)
                End If
                Call WriteLocaleMsg(tUser.ArrayIndex, MSG_COMIENZA_RONDA_N, e_TextChannel.TEXTCHANNEL_EVENT, e_FontTypeNames.FONTTYPE_New_Eventos, .Ronda) ' Msg1969=Comienza la ronda Nº¬1
            End If
        Next
    End With
    Exit Sub
iniciarRonda_Err:
    Call TraceError(Err.Number, Err.Description, "ModRetos.iniciarRonda", Erl)
End Sub

Public Sub MuereEnReto(ByVal UserIndex As Integer)
    On Error GoTo ErrorHandler
    Dim Sala As Integer, Equipo As e_EquipoReto
    Sala = UserList(UserIndex).flags.SalaReto
    Equipo = UserList(UserIndex).flags.EquipoReto
    If Sala <= 0 Then Exit Sub
    ' Oficial 60fdb7b1: solo cuentan las muertes con la pelea en curso (en la fase de items el reto ya esta pagado)
    If Retos.Salas(Sala).Fase <> e_FaseReto.EnJuego Then Exit Sub
    If EquipoTieneVivos(Sala, Equipo) Then Exit Sub
    ' Están todos muertos, ganó el equipo contrario
    Call ProcesarRondaGanada(Sala, EquipoContrario(Equipo))
    Exit Sub
ErrorHandler:
    Call TraceError(Err.Number, Err.Description, "ModRetos.MuereEnReto", Erl)
End Sub

Private Sub ProcesarRondaGanada(ByVal Sala As Integer, ByVal Equipo As e_EquipoReto)
    ' El label ErrorHandler estaba escrito pero no habia On Error que lo activara: cualquier
    ' error de este Sub subia al handler de MuereEnReto con el origen mal.
    On Error GoTo ErrorHandler
    With Retos.Salas(Sala)
        ' Sumamos puntaje o restamos según el equipo
        If Equipo = e_EquipoReto.Derecha Then
            .Puntaje = .Puntaje + 1
        Else
            .Puntaje = .Puntaje - 1
        End If
        ' Para el desempate por tiempo (1fa12989): quien gano la ultima ronda completa
        .LastRoundWinner = Equipo
        .RoundsPlayed = .RoundsPlayed + 1
        ' Si terminó la última ronda o algún equipo ya tiene las victorias necesarias
        If .Ronda >= .Rules.MaxRounds Or Abs(.Puntaje) >= .Rules.WinsToWin Then
            Call FinalizarReto(Sala, False)
            Exit Sub
        End If
        ' Aumentamos el número de ronda
        .Ronda = .Ronda + 1
        ' Nombres del equipo ganador. El bucle viejo iba hasta 2 * TamañoEquipo - 1 con el
        ' tamano YA descontado por los abandonos, pero los slots del array no se compactan:
        ' salteaba sobrevivientes en indices altos y podia leer el slot vaciado del que se fue.
        ' Ahora se recorre el array entero filtrando por paridad (pares = izquierda) y por
        ' referencia viva.
        Dim i As Integer, nombres As String
        For i = IIf(Equipo = e_EquipoReto.Izquierda, 0, 1) To UBound(.Jugadores) Step 2
            If IsValidUserRef(.Jugadores(i)) Then
                If LenB(nombres) > 0 Then nombres = nombres & ", "
                nombres = nombres & UserList(.Jugadores(i).ArrayIndex).name
            End If
        Next
        ' Informamos el ganador de esta ronda
        For i = 0 To UBound(.Jugadores)
            If .Jugadores(i).ArrayIndex <> 0 Then
                Call WriteLocaleMsg(.Jugadores(i).ArrayIndex, MSG_RONDA, e_TextChannel.TEXTCHANNEL_EVENT, e_FontTypeNames.FONTTYPE_New_Eventos, nombres) ' Msg1970=Esta ronda es para ¬1.
                Call WriteConsoleMsg(.Jugadores(i).ArrayIndex, "", e_TextChannel.TEXTCHANNEL_EVENT, 0) ' Dejamos un espacio vertical
            End If
        Next
        ' Iniciamos la próxima ronda
        Call iniciarRonda(Sala)
    End With
    Exit Sub
ErrorHandler:
    Call TraceError(Err.Number, Err.Description, "ModRetos.ProcesarRondaGanada", Erl)
End Sub

Public Sub FinalizarReto(ByVal Sala As Integer, ByVal TiempoAgotado As Boolean)
    On Error GoTo ErrorHandler
    With Retos.Salas(Sala)
        ' Plan 05.002 ola 1 (patron de cierre, paso 1): marcar terminado ANTES de pagar.
        ' El timer de 10s (frmMain.TiempoRetos_Timer) vuelve a entrar aca mientras la sala
        ' siga EnUso, y en un reto con CaenItems la sala NO se libera al finalizar (queda
        ' el minuto de looteo): sin este guard el pozo se pagaba una y otra vez.
        ' Oficial 60fdb7b1: la fase reemplaza a la marca Finalizado (EnJuego -> Finalizando, una sola vez).
        If .Fase <> e_FaseReto.EnJuego Then Exit Sub
        .Fase = e_FaseReto.Finalizando
        ' Ported from 1fa12989/41536cc9: sin empate permitido (reto con caida de items), el tiempo agotado con el
        ' marcador parejo se desempata por dano y despues por la ultima ronda; si nada los separa, empate.
        ' Va antes de Sa: el ELO tiene que ver el resultado desempatado.
        If TiempoAgotado And .Puntaje = 0 And Not .Rules.AllowsDraw Then
            Call ResolveTimeoutTiebreak(Sala)
        End If
        ' Calculamos el oro total del premio
        Dim OroTotal As Long, Oro As Long, OroStr As String
        OroTotal = .Rules.Bet * (UBound(.Jugadores) + 1)
        ' Descontamos el impuesto
        OroTotal = OroTotal * (1 - Retos.ImpuestoApuesta)
        Dim i As Integer, tUser As t_UserReference, Equipo1 As String, Equipo2 As String
        Dim Presentes As Integer
        Dim LiberarSala As Boolean
        ' Sa es el puntaje del equipo IZQUIERDO: 1 gano, 0 perdio.
        Dim Sa As Double
        If .Puntaje < 0 Then
            Sa = 1
        Else
            Sa = 0
        End If
        ' El ELO se liquida ACA, antes de pagar el pozo y antes de tocar la sala. Antes se
        ' hacia al final del Sub, DESPUES de SalaLiberada/IniciarDepositoItems, y
        ' SalaLiberada arranca el reto que estaba esperando en la cola: el ReDim de
        ' IniciarReto pisaba .Jugadores y el rating terminaba cayendole a los jugadores del
        ' reto SIGUIENTE.
        ' Como el oficial (1fa12989/41536cc9, `If .Rules.AppliesElo And .Puntaje <> 0`; dueno 2026-12-18 "deja las
        ' desiciones como el oficial"): en empate el ELO no se mueve ni se avisa. Quien abandono ya pago en SaldarEloAbandono.
        If .Puntaje <> 0 Then
            Call AplicarEloReto(Sala, Sa)
        End If
        Equipo1 = ArmarNombresEquipo(Sala, e_EquipoReto.Izquierda)
        Equipo2 = ArmarNombresEquipo(Sala, e_EquipoReto.Derecha)
        ' Empate
        If .Puntaje = 0 Then
            ' Ported from 41536cc9: cada uno de los que siguen en la sala recupera su apuesta completa, sin
            ' impuesto. Quien abandono pierde lo que aposto (antes se repartia el pozo con impuesto entre los presentes).
            Oro = .Rules.Bet
            OroStr = PonerPuntos(Oro)
            For i = 0 To UBound(.Jugadores)
                tUser = .Jugadores(i)
                If IsValidUserRef(tUser) Then
                    If Oro > 0 Then
                        Call VigiaFuente(tUser.ArrayIndex, "reto")  ' E2 vigia (modVigia)
                        UserList(tUser.ArrayIndex).Stats.GLD = UserList(tUser.ArrayIndex).Stats.GLD + Oro
                        Call WriteUpdateGold(tUser.ArrayIndex)
                        Call WriteLocaleMsg(tUser.ArrayIndex, MSG_HAS_GANADO_MONEDAS_DE_ORO, e_TextChannel.TEXTCHANNEL_EVENT, e_FontTypeNames.FONTTYPE_New_Eventos, OroStr) ' Has ganado X monedas de oro
                    End If
                    Call RevivirYLimpiar(tUser.ArrayIndex)
                    ' Fuera del reto antes del warp: las mascotas que esperaban afuera vuelven con el dueno
                    Call SacarDeReto(tUser.ArrayIndex)
                    Call DevolverPosAnterior(tUser.ArrayIndex)
                    If TiempoAgotado Then
                        Call WriteLocaleMsg(tUser.ArrayIndex, MSG_AGOTADO_TIEMPO_RETO, e_TextChannel.TEXTCHANNEL_EVENT, e_FontTypeNames.FONTTYPE_New_Eventos, vbNullString) ' Msg1971=Se ha agotado el tiempo del reto.
                    End If
                End If
            Next
            ' Anuncio global
            If .Rules.AnnounceResult Then
                Call SendData(SendTarget.ToAll, 0, PrepareMessageLocaleMsg(MSG_RETOS_VS_NINGUNO_PUDO_VENCER_RIVAL, Equipo1 & "¬" & Equipo2, e_TextChannel.TEXTCHANNEL_EVENT, e_FontTypeNames.FONTTYPE_New_Eventos)) 'Msg1670=Retos » ¬1 vs ¬2. Ninguno pudo vencer a su rival.
            End If
            ' Ported from 41536cc9: los items retenidos de quien abandono no se pierden en el empate. Los jugadores ya
            ' volvieron a su posicion: si no les entra en el inventario, cae a sus pies.
            Call DeliverHeldItemsOnDraw(Sala)
            LiberarSala = True
            ' Hubo un ganador
        Else
            Dim Ganador As e_EquipoReto
            If .Puntaje < 0 Then
                Ganador = e_EquipoReto.Izquierda
            Else
                Ganador = e_EquipoReto.Derecha
            End If
            ' Pagamos a los ganadores que no abandonaron
            Presentes = ObtenerTamañoEquipo(Sala, Ganador)
            If Presentes > 0 Then Oro = OroTotal \ Presentes
            OroStr = PonerPuntos(Oro)
            For i = 0 To UBound(.Jugadores)
                tUser = .Jugadores(i)
                If IsValidUserRef(tUser) Then
                    Call RevivirYLimpiar(tUser.ArrayIndex)
                    If UserList(tUser.ArrayIndex).flags.EquipoReto = Ganador Then
                        If Oro > 0 Then
                            Call VigiaFuente(tUser.ArrayIndex, "reto")  ' E2 vigia (modVigia)
                            UserList(tUser.ArrayIndex).Stats.GLD = UserList(tUser.ArrayIndex).Stats.GLD + Oro
                            Call WriteUpdateGold(tUser.ArrayIndex)
                            Call WriteLocaleMsg(tUser.ArrayIndex, MSG_HAS_GANADO_MONEDAS_DE_ORO, e_TextChannel.TEXTCHANNEL_EVENT, e_FontTypeNames.FONTTYPE_New_Eventos, OroStr) ' Has ganado X monedas de oro
                        End If
                        If .Rules.DropItems Then
                            ' Se queda en la sala para levantar los items
                            UserList(tUser.ArrayIndex).Counters.CuentaRegresiva = SIN_CUENTA_REGRESIVA
                            Call WarpToLegalPos(tUser.ArrayIndex, .PosIzquierda.Map, .PosIzquierda.x, .PosIzquierda.y, True)
                        Else
                            Call SacarDeReto(tUser.ArrayIndex)
                            Call DevolverPosAnterior(tUser.ArrayIndex)
                        End If
                    Else
                        If .Rules.DropItems Then
                            Call TirarItemsEnPos(tUser.ArrayIndex, ((.PosDerecha.x - .PosIzquierda.x) \ 2) + .PosIzquierda.x, ((.PosDerecha.y - .PosIzquierda.y) \ 2) + _
                                    .PosIzquierda.y)
                        End If
                        Call SacarDeReto(tUser.ArrayIndex)
                        Call DevolverPosAnterior(tUser.ArrayIndex)
                    End If
                    If TiempoAgotado Then
                        Call WriteLocaleMsg(tUser.ArrayIndex, MSG_AGOTADO_TIEMPO_RETO, e_TextChannel.TEXTCHANNEL_EVENT, e_FontTypeNames.FONTTYPE_New_Eventos, vbNullString) ' Msg1971=Se ha agotado el tiempo del reto.
                    End If
                End If
            Next
            Dim equipoGanador As String, equipoPerdedor As String
            equipoGanador = IIf(Ganador = e_EquipoReto.Izquierda, Equipo1, Equipo2)
            equipoPerdedor = IIf(Ganador = e_EquipoReto.Izquierda, Equipo2, Equipo1)
            ' Anuncio global
            If Not .Rules.AnnounceResult Then
                ' Sin anuncio
            ElseIf UBound(.Jugadores) > 1 Then
                Call SendData(SendTarget.ToAll, 0, PrepareMessageLocaleMsg(MSG_RETOS_EQUIPO_VENCIO_EQUIPO_QUEDO_BOTIN_MONEDAS, equipoGanador & "¬" & equipoPerdedor & "¬" & PonerPuntos(OroTotal), e_TextChannel.TEXTCHANNEL_EVENT, e_FontTypeNames.FONTTYPE_New_Eventos)) 'Msg1671=Retos » El equipo ¬1 venció al equipo ¬2 y se quedó con el botín de: ¬3 monedas de oro.
            Else ' 1 vs 1
                Call SendData(SendTarget.ToAll, 0, PrepareMessageLocaleMsg(MSG_RETOS_VENCIO_QUEDO_BOTIN_MONEDAS_ORO, equipoGanador & "¬" & equipoPerdedor & "¬" & PonerPuntos(OroTotal), e_TextChannel.TEXTCHANNEL_EVENT, e_FontTypeNames.FONTTYPE_New_Eventos)) 'Msg1672=Retos » ¬1 venció a ¬2 y se quedó con el botín de: ¬3 monedas de oro.
            End If
            If .Rules.DropItems Then
                Call IniciarDepositoItems(Sala)
            Else
                LiberarSala = True
            End If
        End If
        ' El calculo del ELO se movio ARRIBA, a AplicarEloReto: corria despues de
        ' SalaLiberada / IniciarDepositoItems, o sea despues de que la sala pudiera haber
        ' sido reasignada al reto que esperaba en la cola.
    End With
    ' Oficial 60fdb7b1: se libera al final y fuera del With (la cola puede arrancar otro reto en esta sala).
    If LiberarSala Then Call SalaLiberada(Sala)
    Exit Sub
ErrorHandler:
    Call TraceError(Err.Number, Err.Description, "ModRetos.FinalizarReto", Erl)
    ' Si fallo a mitad de camino no dejamos la sala trabada (la fase ya impide pagar de nuevo).
    ' Antes de liberarla se saca a quien siga adentro: si no, quedaria con EnReto en una sala reasignada.
    If Retos.Salas(Sala).Fase = e_FaseReto.Finalizando Then
        Call ExpulsarJugadoresDeSala(Sala)
        Call SalaLiberada(Sala)
    End If
End Sub

' Saca de la arena a todo jugador valido que siga marcado en la sala (uso: recuperacion tras un error).
Private Sub ExpulsarJugadoresDeSala(ByVal Sala As Integer)
    On Error Resume Next
    Dim indiceJugador As Integer
    Dim tUser         As t_UserReference
    With Retos.Salas(Sala)
        For indiceJugador = 0 To UBound(.Jugadores)
            tUser = .Jugadores(indiceJugador)
            If IsValidUserRef(tUser) Then
                If UserList(tUser.ArrayIndex).flags.EnReto And UserList(tUser.ArrayIndex).flags.SalaReto = Sala Then
                    Call RevivirYLimpiar(tUser.ArrayIndex)
                    Call SacarDeReto(tUser.ArrayIndex)
                    Call DevolverPosAnterior(tUser.ArrayIndex)
                End If
            End If
        Next indiceJugador
    End With
End Sub

Public Sub TirarItemsEnPos(ByVal UserIndex As Integer, ByVal x As Byte, ByVal y As Byte)
    On Error GoTo TirarItemsEnPos_Err
    Dim i         As Byte
    Dim NuevaPos  As t_WorldPos
    Dim MiObj     As t_Obj
    Dim ItemIndex As Integer
    Dim posItems  As t_WorldPos
    With UserList(UserIndex)
        posItems.Map = .pos.Map
        posItems.x = x
        posItems.y = y
        For i = 1 To .CurrentInventorySlots
            ItemIndex = .invent.Object(i).ObjIndex
            If ItemIndex > 0 Then
                If ItemSeCae(ItemIndex) And PirataCaeItem(UserIndex, i) And Not ItemNewbieProtegidoAlMorir(UserIndex, ItemIndex) Then
                    NuevaPos.x = 0
                    NuevaPos.y = 0
                    MiObj.amount = .invent.Object(i).amount
                    MiObj.ObjIndex = ItemIndex
                    MiObj.ElementalTags = .invent.Object(i).ElementalTags
                    Call Tilelibre(posItems, NuevaPos, MiObj, True, True, False)
                    If NuevaPos.x <> 0 And NuevaPos.y <> 0 Then
                        Call DropObj(UserIndex, i, MiObj.amount, NuevaPos.Map, NuevaPos.x, NuevaPos.y)
                        '  Si no hay lugar, quemamos el item del inventario (nada de mochilas gratis)
                    Else
                        Call QuitarUserInvItem(UserIndex, i, MiObj.amount)
                        Call UpdateUserInv(False, UserIndex, i)
                    End If
                End If
            End If
        Next i
    End With
    Exit Sub
TirarItemsEnPos_Err:
    Call TraceError(Err.Number, Err.Description, "InvUsuario.TirarItemsEnPos", Erl)
End Sub

Public Sub IniciarDepositoItems(ByVal Sala As Integer)
    ' Este Sub no tenia On Error propio y el For de abajo indexaba UserList(0), que no
    ' existe (el array arranca en 1) cuando alguien habia abandonado y su slot quedaba en
    ' cero. El error subia a FinalizarReto, que abortaba SIN spawnear el banquero y SIN
    ' setear TiempoItems: la sala quedaba EnUso para siempre.
    On Error GoTo ErrHandler
    Dim i       As Byte
    Dim Ganador As e_EquipoReto
    With Retos.Salas(Sala)
        ' Oficial 60fdb7b1: primero la fase y el tiempo; si algo falla despues, el timer igual cierra la sala.
        .Fase = e_FaseReto.DepositoItems
        ' Retos.dat ya traia TiempoGuardarItems y el codigo lo ignoraba. El #If DEBUGGING que
        ' estaba aca dejaba el fix INERTE: Server.VBP declara DEBUGGING = 1 (y VB6 /make
        ' ignora el /d de la linea de comandos), asi que se compilaba el 20 hardcodeado.
        ' Ahora el .dat es la unica verdad.
        .TiempoItems = Retos.TiempoGuardarItems
        ' Ported from 1fa12989: los items de quienes abandonaron se suman al botin de la fase de items
        Call DropHeldItems(Sala)
        Ganador = ObtenerGanador(Sala)
        For i = 0 To UBound(.Jugadores)
            If IsValidUserRef(.Jugadores(i)) Then
                If UserList(.Jugadores(i).ArrayIndex).flags.EquipoReto = Ganador Then
                    Call WriteLocaleMsg(.Jugadores(i).ArrayIndex, MSG_TIENES_MINUTO_LEVANTAR_ITEMS_PISO, e_TextChannel.TEXTCHANNEL_EVENT, e_FontTypeNames.FONTTYPE_New_Eventos, CStr(.TiempoItems)) ' Msg1972=Tienes 1 minuto para levantar los items del piso.
                End If
            End If
        Next i
        Dim pos As t_WorldPos
        pos.Map = .PosIzquierda.Map
        pos.x = ((.PosDerecha.x - .PosIzquierda.x) \ 2) + .PosIzquierda.x
        pos.y = ((.PosDerecha.y - .PosIzquierda.y) \ 2) + .PosIzquierda.y
        'Spawneo un banquero (referencia versionada: el indice puede reusarse para otro NPC).
        Call SetNpcRef(.Banquero, SpawnNpc(NPC_BANQUERO_RETO, pos, True, False))
    End With
    Exit Sub
ErrHandler:
    Call TraceError(Err.Number, Err.Description, "ModRetos.IniciarDepositoItems", Erl)
    ' Pase lo que pase la sala tiene que quedar en un estado que el timer pueda cerrar.
    If Retos.Salas(Sala).TiempoItems <= 0 Then Retos.Salas(Sala).TiempoItems = Retos.TiempoGuardarItems
End Sub

Public Sub TerminarTiempoAgarrarItems(ByVal Sala As Integer)
    ' Plan 05.002 ola 1: esta Sub NO tenia On Error. Si QuitarNPC fallaba (banquero ya
    ' muerto o indice rancio) el error subia al timer de retos y abortaba el tick de TODAS
    ' las salas restantes, dejando esta sala EnUso para siempre.
    On Error GoTo ErrHandler
    Dim tUser As t_UserReference
    With Retos.Salas(Sala)
        ' Idempotente: se puede llegar aca por el timer y por AbandonarReto en el mismo tick.
        If Not .EnUso Then Exit Sub
        If .Fase <> e_FaseReto.DepositoItems Then Exit Sub
        .Fase = e_FaseReto.Finalizando
        .TiempoItems = 0
        ' Oficial 60fdb7b1: el banquero es una referencia versionada; si el indice ya es de otro NPC no se toca.
        If IsValidNpcRef(.Banquero) Then
            Call QuitarNPC(.Banquero.ArrayIndex, eChallenge)
        End If
        Call ClearNpcRef(.Banquero)
        ' Sacamos a los ganadores que siguen en la sala
        Dim i As Byte
        For i = 0 To UBound(.Jugadores)
            tUser = .Jugadores(i)
            If IsValidUserRef(tUser) Then
                If UserList(tUser.ArrayIndex).flags.EnReto And UserList(tUser.ArrayIndex).flags.SalaReto = Sala Then
                    Call RevivirYLimpiar(tUser.ArrayIndex)
                    Call SacarDeReto(tUser.ArrayIndex)
                    Call DevolverPosAnterior(tUser.ArrayIndex)
                End If
            End If
        Next i
        ' El piso lo limpia SalaLiberada (ClearChallengeRoomFloor, ported from 1fa12989)
    End With
    Call SalaLiberada(Sala)
    Exit Sub
ErrHandler:
    ' Aun si algo falla a mitad, la sala se libera: una sala colgada EnUso no se recupera
    ' sin reiniciar el server.
    Call TraceError(Err.Number, Err.Description, "ModRetos.TerminarTiempoAgarrarItems", Erl)
    Call SalaLiberada(Sala)
End Sub

Public Sub AbandonarReto(ByVal UserIndex As Integer, ByVal Desconexion As Boolean)
    On Error GoTo ErrHandler
    Dim Sala As Integer, Equipo As e_EquipoReto, EnConteo As Boolean
    With UserList(UserIndex)
        Sala = .flags.SalaReto
        Equipo = .flags.EquipoReto
        ' Cuenta regresiva activa = la ronda todavia no empezo: General.bas muestra "1" y deja
        ' el contador en 0; recien el tick siguiente manda "YA!" y lo deja en -1. Por eso >= 0.
        EnConteo = (.Counters.CuentaRegresiva >= 0)
    End With
    If Sala <= 0 Then
        Call SacarDeReto(UserIndex)
        Exit Sub
    End If
    ' Oficial 60fdb7b1: en la fase de items el reto ya esta pagado; solo cuenta que se vayan los GANADORES (son los
    ' unicos que siguen en la sala). El que se va vuelve a su posicion anterior y la sala se cierra si no queda ninguno.
    If Retos.Salas(Sala).Fase = e_FaseReto.DepositoItems Then
        Call AbandonarDepositoItems(UserIndex, Sala)
        Exit Sub
    End If
    Call SacarDeReto(UserIndex)
    ' Finalizando: otro flujo ya esta cerrando el reto.
    If Retos.Salas(Sala).Fase <> e_FaseReto.EnJuego Then Exit Sub
    With Retos.Salas(Sala)
        ' Plan 27.001 ola 6: irse durante la cuenta regresiva de la PRIMERA ronda cancela el
        ' reto sin tocar el ELO y devuelve la apuesta a cada uno. Despues de empezar, paga el
        ' que se va (rama de abajo).
        If EnConteo And .Ronda = 1 And .Puntaje = 0 Then
            Call CancelarRetoEnConteo(Sala, UserIndex, Desconexion)
            Exit Sub
        End If
        ' El que se va paga la derrota, y se le cobra ACA, antes de cualquier bifurcacion:
        ' en 1v1 la rama de abajo llama a FinalizarReto y sale, y en equipos la de mas abajo
        ' le borra la referencia del array; en ambos casos despues ya no hay a quien cobrarle.
        ' Vale para abandono voluntario y desconexion (TCP.ClearAndSaveUser entra por aca
        ' antes de SaveUser).
        Call SaldarEloAbandono(Sala, UserIndex, Equipo)
        If Not Desconexion Then
            Call WriteLocaleMsg(UserIndex, MSG_HAS_ABANDONADO_RETO, e_TextChannel.TEXTCHANNEL_EVENT, e_FontTypeNames.FONTTYPE_New_Eventos, vbNullString) ' Msg1973=Has abandonado el reto.
        End If
        ' Oficial 1335a4cc: avisamos al resto antes de nada, asi se enteran tambien cuando abandona el ultimo de un equipo
        Dim abandonMessageId As Integer
        If Desconexion Then
            abandonMessageId = MSG_RETO_DESCALIFICADO_DESCONEXION
        Else
            abandonMessageId = MSG_RETO_JUGADOR_ABANDONO
        End If
        Dim i As Integer
        For i = 0 To UBound(.Jugadores)
            If .Jugadores(i).ArrayIndex <> UserIndex Then
                If IsValidUserRef(.Jugadores(i)) Then
                    Call WriteLocaleMsg(.Jugadores(i).ArrayIndex, abandonMessageId, e_TextChannel.TEXTCHANNEL_EVENT, e_FontTypeNames.FONTTYPE_New_Eventos, UserList(UserIndex).name)
                End If
            End If
        Next
        ' Restamos un miembro al equipo y si llega a cero entonces procesamos la derrota
        ' (FinalizarReto lo procesa como perdedor, items incluidos)
        If Equipo = e_EquipoReto.Izquierda Then
            If .TamañoEquipoIzq > 1 Then
                .TamañoEquipoIzq = .TamañoEquipoIzq - 1
            Else
                .Puntaje = PUNTAJE_ABANDONO ' Forzamos la victoria del equipo derecho
                Call FinalizarReto(Sala, False)
                Exit Sub
            End If
        Else
            If .TamañoEquipoDer > 1 Then
                .TamañoEquipoDer = .TamañoEquipoDer - 1
            Else
                .Puntaje = -PUNTAJE_ABANDONO ' Forzamos la victoria del equipo izquierdo
                Call FinalizarReto(Sala, False)
                Exit Sub
            End If
        End If
        ' Oficial 1335a4cc: abandonar sin ser el ultimo del equipo tambien cuenta como perder. El ELO ya lo
        ' cobro SaldarEloAbandono (nuestra cuenta, con la foto del arranque); aca van los items. Ported from
        ' 1fa12989: con caida de items quedan RETENIDOS en la sala (antes se tiraban al centro con la pelea en
        ' curso y cualquiera podia levantarlos); se tiran al empezar la fase de items, o en empate se reparten.
        If .Rules.DropItems Then
            Call HoldAbandonedItems(UserIndex, Sala)
        End If
        Call RevivirYLimpiar(UserIndex)
        Call DevolverPosAnterior(UserIndex)
        For i = 0 To UBound(.Jugadores)
            If .Jugadores(i).ArrayIndex = UserIndex Then
                Call SetUserRef(.Jugadores(i), 0)
            End If
        Next
    End With
    ' Oficial 60fdb7b1: si en su equipo solo quedan muertos, la ronda es para el rival (antes se trababa hasta el timeout).
    If Not EquipoTieneVivos(Sala, Equipo) Then
        Call ProcesarRondaGanada(Sala, EquipoContrario(Equipo))
    End If
    Exit Sub
ErrHandler:
    Call TraceError(Err.Number, Err.Description, "ModRetos.AbandonarReto", Erl)
End Sub

' Cancela el reto de la sala durante la cuenta regresiva: sin ELO, sin ganador, cada jugador
' recupera exactamente su apuesta (sin impuesto) y el enfrentamiento no cuenta para el
' enfriamiento. Se libera la sala AL FINAL: SalaLiberada puede arrancar el reto de la cola
' y pisar .Jugadores.
Private Sub CancelarRetoEnConteo(ByVal Sala As Integer, ByVal Abandona As Integer, ByVal Desconexion As Boolean)
    On Error GoTo ErrHandler
    Dim i As Integer, Idx As Integer, texto As String
    With Retos.Salas(Sala)
        ' Mismo guard que FinalizarReto: la apuesta se devuelve una sola vez.
        If .Fase <> e_FaseReto.EnJuego Then Exit Sub
        .Fase = e_FaseReto.Finalizando
        If Desconexion Then
            texto = "El reto fue cancelado: " & UserList(Abandona).name & " se desconecto antes de empezar."
        Else
            texto = "El reto fue cancelado: " & UserList(Abandona).name & " se fue antes de empezar."
        End If
        ' Primero SOLO se acredita el oro (sin escrituras de red ni warps): si algo falla mas
        ' abajo, nadie pierde su apuesta.
        For i = 0 To UBound(.Jugadores)
            If IsValidUserRef(.Jugadores(i)) Then
                Idx = .Jugadores(i).ArrayIndex
                Call VigiaFuente(Idx, "reto")  ' E2 vigia (modVigia)
                UserList(Idx).Stats.GLD = UserList(Idx).Stats.GLD + .Rules.Bet
                ' La escritura al cliente llega despues (DevolverJugadorCancelado): medir ya, con la fuente puesta.
                Call DenunciaOro(Idx)  ' E2 vigia (modVigia)
            End If
        Next i
        ' Despues la limpieza jugador por jugador; un fallo en uno no corta a los demas.
        For i = 0 To UBound(.Jugadores)
            If IsValidUserRef(.Jugadores(i)) Then
                Idx = .Jugadores(i).ArrayIndex
                Call DevolverJugadorCancelado(Idx, texto, Desconexion And Idx = Abandona)
            End If
        Next i
        If ClavesSalas.Exists(Sala) Then
            Call DeshacerEnfrentamiento(ClavesSalas.Item(Sala))
            Call ClavesSalas.Remove(Sala)
        End If
    End With
    Call SalaLiberada(Sala)
    Exit Sub
ErrHandler:
    Call TraceError(Err.Number, Err.Description, "ModRetos.CancelarRetoEnConteo", Erl)
    Call SalaLiberada(Sala)
End Sub

' Limpieza de un jugador al cancelar el reto en la cuenta regresiva. Tiene su propio
' manejador de errores para que un fallo en uno no deje sin devolver a los demas.
Private Sub DevolverJugadorCancelado(ByVal Idx As Integer, ByVal texto As String, ByVal EsDesconectado As Boolean)
    On Error GoTo ErrHandler
    Call SacarDeReto(Idx)
    Call WriteUpdateGold(Idx)
    Call RevivirYLimpiar(Idx)
    Call DevolverPosAnterior(Idx)
    If Not EsDesconectado Then
        Call WriteConsoleMsg(Idx, texto, e_TextChannel.TEXTCHANNEL_EVENT, e_FontTypeNames.FONTTYPE_New_Eventos)
    End If
    Exit Sub
ErrHandler:
    Call TraceError(Err.Number, Err.Description, "ModRetos.DevolverJugadorCancelado", Erl)
End Sub

Private Sub SalaLiberada(ByVal Sala As Integer)
    On Error GoTo ErrHandler
    Dim Oferente       As Integer
    Dim NombreOferente As String
    ' Plan 05.002 ola 1: doble liberacion inflaba SalasLibres y podia arrancar un reto de
    ' la cola sobre una sala que otro flujo ya estaba reusando.
    If Not Retos.Salas(Sala).EnUso Then Exit Sub
    With Retos.Salas(Sala)
        ' Ported from 1fa12989: nada de items sueltos para el proximo reto de esta sala
        If .Rules.DropItems Then
            Call ClearChallengeRoomFloor(Sala)
        End If
        If .HeldItemCount > 0 Then
            Call LogError("ModRetos.SalaLiberada: sala " & Sala & " liberada con " & .HeldItemCount & " items retenidos sin entregar")
            .HeldItemCount = 0
            Erase .HeldItems
            Erase .HeldItemTeams
        End If
    End With
    Retos.Salas(Sala).EnUso = False
    Retos.Salas(Sala).Fase = e_FaseReto.Inactiva
    Retos.Salas(Sala).TiempoItems = 0
    Retos.SalasLibres = Retos.SalasLibres + 1
    ' Oficial 60fdb7b1: se prueba la cola en orden hasta que alguno arranque en esta sala. Cada entrada se valida
    ' por estado EnCola y por nombre (el indice pudo quedar en manos de otro personaje que se conecto despues).
    Do While ListaDeEspera.count > 0 And Not Retos.Salas(Sala).EnUso
        Oferente = ListaDeEspera.Keys(0)
        NombreOferente = ListaDeEspera.Item(Oferente)
        Call ListaDeEspera.Remove(Oferente)
        If EsOferenteEnColaValido(Oferente, NombreOferente) Then
            UserList(Oferente).flags.SolicitudReto.Estado = e_SolicitudRetoEstado.Enviada
            Call IniciarReto(Oferente, Sala)
        End If
    Loop
    Exit Sub
ErrHandler:
    Call TraceError(Err.Number, Err.Description, "ModRetos.SalaLiberada", Erl)
End Sub

' Ported from 1fa12989: PuedeReto y PuedeRetoConMensaje unificadas en una sola regla; el mensaje es opcional segun
' quien llama. Mapa como el oficial (dueno 2026-12-18 "deja las desiciones como el oficial"): cualquier mapa seguro,
' no solo ciudad (antes esCiudad, 6fe489a4). Se suma el chequeo de comercio al camino con mensaje.
Public Function CanJoinChallenge(ByVal UserIndex As Integer, ByVal ShowMessage As Boolean) As Boolean
    On Error GoTo CanJoinChallenge_Err
    Dim messageId As Integer
    With UserList(UserIndex)
        ' Un UserIndex sin posicion valida no puede retar (y ademas evita indexar MapData con mapa 0)
        If .pos.Map = 0 Or .pos.x = 0 Or .pos.y = 0 Then Exit Function
        If .flags.EnReto Then
            messageId = MSG_ENCUENTRAS_RETO ' Msg1974=Ya te encuentras en un reto.
        ElseIf .flags.EnConsulta Then
            messageId = MSG_NO_PUEDES_ACCEDER_RETO_CONSULTA ' Msg1975=No puedes acceder a un reto si estás en consulta.
        ElseIf .flags.jugando_captura = 1 Then
            messageId = MSG_NO_PUEDES_JUGAR_RETO_ESTANDO_EVENTO ' Msg1976=No puedes jugar un reto estando en un evento.
        ElseIf .flags.EnTorneo Then
            messageId = MSG_NO_PUEDES_IR_RETO_PARTICIPAS_TORNEO ' Msg1978=No puedes ir a un reto si participas de un torneo.
        ElseIf MapData(.pos.x, .pos.y, .pos.Map).trigger = CARCEL Then
            messageId = MSG_ENCARCELADO ' Msg1979=¡Estás encarcelado!
        ElseIf MapInfo(.pos.Map).Seguro = 0 Then
            messageId = MSG_NO_PUEDES_PARTICIPAR_RETO_MAPA_INSEGURO ' Msg1977=No puedes participar de un reto en un mapa inseguro.
        ElseIf .flags.Comerciando Then
            messageId = MSG_NO_PUEDES_REALIZAR_RETO_MOMENTO ' Msg1233=No puedes realizar un reto en este momento.
        End If
    End With
    If messageId <> 0 Then
        If ShowMessage Then
            Call WriteLocaleMsg(UserIndex, messageId, e_TextChannel.TEXTCHANNEL_EVENT, e_FontTypeNames.FONTTYPE_New_Eventos, vbNullString)
        End If
        Exit Function
    End If
    CanJoinChallenge = True
    Exit Function
CanJoinChallenge_Err:
    Call TraceError(Err.Number, Err.Description, "ModRetos.CanJoinChallenge", Erl)
End Function

Private Function IndiceJugadorEnSolicitud(ByVal UserIndex As Integer, ByVal Oferente As Integer) As Integer
    On Error GoTo IndiceJugadorEnSolicitud_Err
    With UserList(Oferente).flags.SolicitudReto
        IndiceJugadorEnSolicitud = -1
        If .Estado <> e_SolicitudRetoEstado.Enviada Then Exit Function
        Dim i As Integer
        For i = 0 To UBound(.Jugadores)
            If .Jugadores(i).nombre = UserList(UserIndex).name Then
                IndiceJugadorEnSolicitud = i
                Exit Function
            End If
        Next
    End With
    Exit Function
IndiceJugadorEnSolicitud_Err:
    Call TraceError(Err.Number, Err.Description, "ModRetos.IndiceJugadorEnSolicitud", Erl)
End Function

Private Sub MensajeATodosSolicitud(ByVal Oferente As Integer, ByVal MessageId As Integer, ByVal MessageExtra As String, ByVal Fuente As e_FontTypeNames)
    On Error GoTo MensajeATodosSolicitud_Err
    Dim indiceJugador As Integer
    With UserList(Oferente).flags.SolicitudReto
        For indiceJugador = 0 To UBound(.Jugadores)
            If .Jugadores(indiceJugador).Aceptado Then
                Call WriteLocaleMsg(.Jugadores(indiceJugador).CurIndex.ArrayIndex, MessageId, e_TextChannel.TEXTCHANNEL_EVENT, Fuente, MessageExtra)
            End If
        Next
        Call WriteLocaleMsg(Oferente, MessageId, e_TextChannel.TEXTCHANNEL_EVENT, Fuente, MessageExtra)
    End With
    Exit Sub
MensajeATodosSolicitud_Err:
    Call TraceError(Err.Number, Err.Description, "ModRetos.MensajeATodosSolicitud", Erl)
End Sub

Private Function TodosPuedenReto(ByVal Oferente As Integer) As Boolean
    On Error GoTo ErrHandler
    With UserList(Oferente).flags.SolicitudReto
        If Not CanJoinChallenge(Oferente, False) Then
            Call CancelarSolicitudReto(Oferente, MSG_RETO_JUGADOR_NO_PUEDE_ENTRAR, UserList(Oferente).name)
            Exit Function
        ElseIf UserList(Oferente).Stats.GLD < .Apuesta Then
            Call CancelarSolicitudReto(Oferente, MSG_RETO_JUGADOR_SIN_ORO, UserList(Oferente).name)
            Exit Function
        ElseIf .PocionesMaximas >= 0 Then
            If CountHealthPotions(Oferente) > .PocionesMaximas Then
                Call CancelarSolicitudReto(Oferente, MSG_RETO_JUGADOR_DEMASIADAS_POCIONES, UserList(Oferente).name & Chr$(172) & .PocionesMaximas)
                Exit Function
            End If
        End If
        Dim i As Integer
        For i = 0 To UBound(.Jugadores)
            If Not CanJoinChallenge(.Jugadores(i).CurIndex.ArrayIndex, False) Then
                Call CancelarSolicitudReto(Oferente, MSG_RETO_JUGADOR_NO_PUEDE_ENTRAR, UserList(.Jugadores(i).CurIndex.ArrayIndex).name)
                Exit Function
            ElseIf UserList(.Jugadores(i).CurIndex.ArrayIndex).Stats.GLD < .Apuesta Then
                Call CancelarSolicitudReto(Oferente, MSG_RETO_JUGADOR_SIN_ORO, UserList(.Jugadores(i).CurIndex.ArrayIndex).name)
                Exit Function
            ElseIf .PocionesMaximas >= 0 Then
                If CountHealthPotions(.Jugadores(i).CurIndex.ArrayIndex) > .PocionesMaximas Then
                    Call CancelarSolicitudReto(Oferente, MSG_RETO_JUGADOR_DEMASIADAS_POCIONES, UserList(.Jugadores(i).CurIndex.ArrayIndex).name & Chr$(172) & .PocionesMaximas)
                    Exit Function
                End If
            End If
        Next
        TodosPuedenReto = True
    End With
    Exit Function
ErrHandler:
    Call TraceError(Err.Number, Err.Description, "ModRetos.TodosPuedenReto", Erl)
End Function

Private Function EquipoContrario(ByVal Equipo As e_EquipoReto) As e_EquipoReto
    On Error GoTo EquipoContrario_Err
    If Equipo = e_EquipoReto.Izquierda Then
        EquipoContrario = e_EquipoReto.Derecha
    Else
        EquipoContrario = e_EquipoReto.Izquierda
    End If
    Exit Function
EquipoContrario_Err:
    Call TraceError(Err.Number, Err.Description, "ModRetos.EquipoContrario", Erl)
End Function

Private Function ObtenerTamañoEquipo(ByVal Sala As Integer, ByVal Equipo As e_EquipoReto) As Integer
    On Error GoTo ObtenerTamañoEquipo_Err
    If Equipo = e_EquipoReto.Izquierda Then
        ObtenerTamañoEquipo = Retos.Salas(Sala).TamañoEquipoIzq
    Else
        ObtenerTamañoEquipo = Retos.Salas(Sala).TamañoEquipoDer
    End If
    Exit Function
ObtenerTamañoEquipo_Err:
    Call TraceError(Err.Number, Err.Description, "ModRetos.ObtenerTamañoEquipo", Erl)
End Function

Private Sub RevivirYLimpiar(ByVal UserIndex As Integer)
    On Error GoTo RevivirYLimpiar_Err
    Call WriteStopped(UserIndex, False)
    ' 06.002 Ola 1: los DoTs/slows del motor y los caches de veneno no pasan de una ronda a otra
    ' (LimpiarEstadosAlterados solo cubre los estados legacy). Los encantamientos de arma/flechas
    ' se conservan: son preparacion del jugador, igual que sus pociones.
    Call ClearEffectList(UserList(UserIndex).EffectOverTime, e_EffectType.eAny, False)
    Call ClearModifiers(UserList(UserIndex).Modifiers)
    Call ClearPoisonEffectCaches(UserIndex)
    ' Si está vivo
    If UserList(UserIndex).flags.Muerto = 0 Then
        Call LimpiarEstadosAlterados(UserIndex)
    End If
    ' Si está muerto lo revivimos, sino lo curamos
    Call RevivirUsuario(UserIndex)
    Exit Sub
RevivirYLimpiar_Err:
    Call TraceError(Err.Number, Err.Description, "ModRetos.RevivirYLimpiar", Erl)
End Sub

' ---------------------------------------------------------------------------------------
' ELO (plan 27.001 ola 6 / 05.002)
' ---------------------------------------------------------------------------------------
' La formula vieja no era Elo: eloDiff = wins * (eloTotalRival * 0.1). Ahora es Elo
' clasico con K fijo (Retos.FactorK): el delta se calcula UNA sola vez para el equipo
' izquierdo y se niega para el derecho, asi ningun redondeo rompe la simetria.

' Delta ENTERO que le corresponde al equipo IZQUIERDO completo.
' Sa: 1 gano la izquierda, 0.5 empate, 0 perdio la izquierda.
Private Function DeltaEloEquipoIzq(ByVal Sala As Integer, ByVal Sa As Double) As Long
    Dim Exponente As Double, Ea As Double
    With Retos.Salas(Sala)
        ' Promedio y no suma: el 400 del Elo mide diferencia de rating, no de plantel. La
        ' ventaja numerica ya se cobra al repartir el delta entre mas jugadores.
        Exponente = (CDbl(.EloPromedioDer) - CDbl(.EloPromedioIzq)) / 400#
    End With
    ' Con ratings absurdos (dato corrupto) 10 ^ Exponente desborda el Double y tira error
    ' adentro de FinalizarReto. Saturamos.
    If Exponente > 40# Then Exponente = 40#
    If Exponente < -40# Then Exponente = -40#
    Ea = 1# / (1# + 10# ^ Exponente)
    DeltaEloEquipoIzq = CLng(CDbl(Retos.FactorK) * (Sa - Ea))
End Function

' Reparte Total entre Cantidad miembros sin perder ni inventar puntos: el resto se da de a
' uno a los primeros miembros, asi la suma de las cuotas es EXACTAMENTE Total. Funciona
' igual con Total negativo porque en VB6 "\" trunca hacia cero y Mod conserva el signo del
' dividendo (-15 \ 2 = -7 y -15 Mod 2 = -1, o sea -8 y -7, que suman -15).
Private Function CuotaElo(ByVal Total As Long, ByVal Cantidad As Integer, ByVal Orden As Integer) As Long
    If Cantidad <= 0 Then Exit Function
    Dim Base As Long, Resto As Long
    Base = Total \ Cantidad
    Resto = Total Mod Cantidad
    CuotaElo = Base
    If Orden < Abs(Resto) Then CuotaElo = Base + Sgn(Resto)
End Function

' Unico punto del modulo que escribe Stats.ELO.
Private Sub AjustarElo(ByVal UserIndex As Integer, ByVal Delta As Long)
    If Delta = 0 Then Exit Sub
    With UserList(UserIndex).Stats
        ' El rating no puede quedar negativo. Es el UNICO lugar donde el sistema deja de
        ' sumar cero (al recortar la perdida se inyectan hasta FactorK - 1 puntos), y solo
        ' le pasa a alguien con menos de FactorK.
        If .ELO + Delta < 0 Then Delta = -.ELO
        .ELO = .ELO + Delta
    End With
    If Delta > 0 Then
        Call SendData(SendTarget.ToIndex, UserIndex, PrepareMessageLocaleMsg(MSG_HAS_GANADO_PUNTOS_ELO, CStr(Delta), e_TextChannel.TEXTCHANNEL_EVENT, e_FontTypeNames.FONTTYPE_New_Eventos)) 'Msg1695=Has ganado ¬1 puntos de ELO!
    ElseIf Delta < 0 Then
        Call SendData(SendTarget.ToIndex, UserIndex, PrepareMessageLocaleMsg(MSG_HAS_PERDIDO_PUNTOS_ELO, CStr(-Delta), e_TextChannel.TEXTCHANNEL_EVENT, e_FontTypeNames.FONTTYPE_New_Eventos)) 'Msg1696=Has perdido ¬1 puntos de ELO!
    End If
End Sub

' Liquida el ELO de todos los que siguen en la sala y todavia no saldaron.
Private Sub AplicarEloReto(ByVal Sala As Integer, ByVal Sa As Double)
    On Error GoTo ErrHandler
    Dim i As Integer, DeltaIzq As Long, DeltaDer As Long
    With Retos.Salas(Sala)
        If Not .Rules.AppliesElo Then Exit Sub
        If Not .EloHabilitado Then
            ' El aviso habla del nivel minimo: con ELO apagado por misma IP/PC seria un motivo falso.
            If .EloMismoOrigen Then Exit Sub
            For i = 0 To UBound(.Jugadores)
                If IsValidUserRef(.Jugadores(i)) Then
                    Call SendData(SendTarget.ToIndex, .Jugadores(i).ArrayIndex, PrepareMessageLocaleMsg(MSG_PARTICIPANTE_RETO_TIENE_NIVEL_MENOR_ELO_PERMANECE, CStr(Retos.NivelMinimoELO), e_TextChannel.TEXTCHANNEL_EVENT, e_FontTypeNames.FONTTYPE_New_Eventos))
                End If
            Next i
            Exit Sub
        End If
        ' El divisor es el PLANTEL ORIGINAL, no los que quedan: con los presentes, el que se
        ' QUEDA pagaba la parte del que se fue (en un 5v5 con 4 desconectados, el unico leal
        ' comia el delta completo). El ordinal es estable (i \ 2, da 0,1,2 tanto para pares
        ' como impares): el que se fue y el que se quedo usan ordinales DISJUNTOS y las
        ' cuotas suman exactamente el delta del equipo.
        DeltaIzq = DeltaEloEquipoIzq(Sala, Sa)
        DeltaDer = -DeltaIzq
        For i = 0 To UBound(.Jugadores)
            If IsValidUserRef(.Jugadores(i)) And Not .EloSaldado(i) Then
                .EloSaldado(i) = True
                If i Mod 2 = 0 Then
                    Call AjustarElo(.Jugadores(i).ArrayIndex, CuotaElo(DeltaIzq, CInt(.TamañoInicialIzq), i \ 2))
                Else
                    Call AjustarElo(.Jugadores(i).ArrayIndex, CuotaElo(DeltaDer, CInt(.TamañoInicialDer), i \ 2))
                End If
            End If
        Next i
    End With
    Exit Sub
ErrHandler:
    Call TraceError(Err.Number, Err.Description, "ModRetos.AplicarEloReto", Erl)
End Sub

' Piso del castigo por abandono. El Elo puro devuelve 0 cuando la derrota estaba
' completamente descontada (a partir de unos 669 puntos de diferencia a favor del rival),
' y ahi abandonar seria gratis. Un punto de deflacion por abandono es barato al lado de eso.
Private Function PisoAbandono(ByVal Cuota As Long) As Long
    PisoAbandono = Cuota
    If Cuota = 0 Then PisoAbandono = -1
End Function

' Le cobra la derrota al que abandona o se desconecta: el delta que le habria tocado si su
' equipo perdia, dividido por el Tamaño ORIGINAL de su equipo. A proposito NO se le acredita
' a nadie (dos cuentas amigas farmearian rating entrando y saliendo): en equipos el abandono
' destruye puntos. En 1v1 el que se queda cobra esa misma cantidad en FinalizarReto.
Private Sub SaldarEloAbandono(ByVal Sala As Integer, ByVal UserIndex As Integer, ByVal Equipo As e_EquipoReto)
    On Error GoTo ErrHandler
    Dim i As Integer, Total As Long
    With Retos.Salas(Sala)
        If Not .EloHabilitado Then Exit Sub
        If .Fase <> e_FaseReto.EnJuego Then Exit Sub
        For i = 0 To UBound(.Jugadores)
            If .Jugadores(i).ArrayIndex = UserIndex Then
                If .EloSaldado(i) Then Exit Sub
                .EloSaldado(i) = True
                ' Mismo ordinal (i \ 2) que usara AplicarEloReto para los que se quedan.
                If Equipo = e_EquipoReto.Izquierda Then
                    Total = DeltaEloEquipoIzq(Sala, 0)
                    Call AjustarElo(UserIndex, PisoAbandono(CuotaElo(Total, CInt(.TamañoInicialIzq), i \ 2)))
                Else
                    Total = -DeltaEloEquipoIzq(Sala, 1)
                    Call AjustarElo(UserIndex, PisoAbandono(CuotaElo(Total, CInt(.TamañoInicialDer), i \ 2)))
                End If
                Exit Sub
            End If
        Next i
    End With
    Exit Sub
ErrHandler:
    Call TraceError(Err.Number, Err.Description, "ModRetos.SaldarEloAbandono", Erl)
End Sub

' ---------------------------------------------------------------------------------------
' Enfriamiento entre los mismos rivales (plan 27.001 ola 6 / 05.002)
' ---------------------------------------------------------------------------------------

' Clave canonica del enfrentamiento: nombres en mayusculas y ordenados, para que A vs B y
' B vs A sean el MISMO enfrentamiento. Si cambia un solo participante la clave cambia.
Private Function ClaveEnfrentamiento(ByVal Oferente As Integer) As String
    Dim Nombres() As String
    Dim i As Integer, j As Integer, Tmp As String
    With UserList(Oferente).flags.SolicitudReto
        ReDim Nombres(0 To UBound(.Jugadores) + 1)
        Nombres(0) = UCase$(UserList(Oferente).name)
        For i = 0 To UBound(.Jugadores)
            Nombres(i + 1) = UCase$(.Jugadores(i).nombre)
        Next i
    End With
    ' Insercion directa: son 10 nombres como maximo.
    For i = 1 To UBound(Nombres)
        Tmp = Nombres(i)
        j = i - 1
        Do While j >= 0
            If StrComp(Nombres(j), Tmp, vbBinaryCompare) <= 0 Then Exit Do
            Nombres(j + 1) = Nombres(j)
            j = j - 1
        Loop
        Nombres(j + 1) = Tmp
    Next i
    ClaveEnfrentamiento = Join(Nombres, "|")
End Function

' Minutos que faltan para que este mismo grupo pueda volver a retarse. 0 = puede.
Private Function MinutosParaRepetir(ByVal Clave As String) As Long
    Dim i As Integer, Transcurrido As Double, Ventana As Double
    If Retos.MaximoRetosSeguidos <= 0 Then Exit Function
    Ventana = CDbl(Retos.MinutosEnfriamiento) * 60000#
    If Ventana <= 0 Then Exit Function
    For i = 0 To MAX_HISTORIAL_RETOS - 1
        If HistorialRetos(i).Clave = Clave Then
            ' TicksElapsed es a prueba del wrap de 32 bits de timeGetTime (49.7 dias).
            Transcurrido = TicksElapsed(HistorialRetos(i).UltimoTick, GetTickCountRaw())
            If Transcurrido >= Ventana Then
                ' Paso el enfriamiento: el contador vuelve a cero.
                HistorialRetos(i).Clave = vbNullString
                HistorialRetos(i).Repeticiones = 0
                Exit Function
            End If
            If HistorialRetos(i).Repeticiones < Retos.MaximoRetosSeguidos Then Exit Function
            ' Redondeamos para arriba: "faltan 0 minutos" y rebotarlo igual es peor.
            MinutosParaRepetir = CLng(Fix((Ventana - Transcurrido) / 60000#)) + 1
            Exit Function
        End If
    Next i
End Function

Private Sub RegistrarEnfrentamiento(ByVal Clave As String)
    Dim i As Integer, Libre As Integer, MasViejo As Integer
    Dim Ahora As Long, Ventana As Double
    If LenB(Clave) = 0 Then Exit Sub
    Ahora = GetTickCountRaw()
    Ventana = CDbl(Retos.MinutosEnfriamiento) * 60000#
    Libre = -1
    MasViejo = 0
    For i = 0 To MAX_HISTORIAL_RETOS - 1
        If HistorialRetos(i).Clave = Clave Then
            If TicksElapsed(HistorialRetos(i).UltimoTick, Ahora) >= Ventana Then
                ' La ventana ya vencio (reto encolado o pedidos simultaneos): cuenta de nuevo desde 1.
                HistorialRetos(i).Repeticiones = 1
            Else
                HistorialRetos(i).Repeticiones = HistorialRetos(i).Repeticiones + 1
            End If
            HistorialRetos(i).UltimoTick = Ahora
            Exit Sub
        End If
        If Libre < 0 Then
            If LenB(HistorialRetos(i).Clave) = 0 Then
                Libre = i
            ElseIf TicksElapsed(HistorialRetos(i).UltimoTick, Ahora) >= Ventana Then
                Libre = i
            End If
        End If
        If TicksElapsed(HistorialRetos(i).UltimoTick, Ahora) > TicksElapsed(HistorialRetos(MasViejo).UltimoTick, Ahora) Then MasViejo = i
    Next i
    ' Si la tabla se lleno con enfrentamientos vivos pisamos el mas viejo (hacen falta 256
    ' grupos distintos en la ventana para llegar aca).
    If Libre < 0 Then Libre = MasViejo
    HistorialRetos(Libre).Clave = Clave
    HistorialRetos(Libre).Repeticiones = 1
    HistorialRetos(Libre).UltimoTick = Ahora
End Sub
Private Function CountHealthPotions(ByVal UserIndex As Integer) As Long
    On Error GoTo CountHealthPotions_Err
    Dim inventorySlot As Integer
    Dim itemIndex     As Integer
    Dim potionCount   As Long
    With UserList(UserIndex)
        For inventorySlot = 1 To .CurrentInventorySlots
            itemIndex = .invent.Object(inventorySlot).ObjIndex
            If itemIndex > 0 Then
                If ObjData(itemIndex).OBJType = e_OBJType.otPotions And ObjData(itemIndex).TipoPocion = e_PotionType.ModifiesHp Then
                    potionCount = potionCount + .invent.Object(inventorySlot).Amount
                End If
            End If
        Next
    End With
    CountHealthPotions = potionCount
    Exit Function
CountHealthPotions_Err:
    Call TraceError(Err.Number, Err.Description, "ModRetos.CountHealthPotions", Erl)
End Function

' Deshace UN registro de RegistrarEnfrentamiento (reto cancelado antes de empezar).
Private Sub DeshacerEnfrentamiento(ByVal Clave As String)
    Dim i As Integer
    If LenB(Clave) = 0 Then Exit Sub
    For i = 0 To MAX_HISTORIAL_RETOS - 1
        If HistorialRetos(i).Clave = Clave Then
            If HistorialRetos(i).Repeticiones > 1 Then
                HistorialRetos(i).Repeticiones = HistorialRetos(i).Repeticiones - 1
            Else
                HistorialRetos(i).Clave = vbNullString
                HistorialRetos(i).Repeticiones = 0
            End If
            Exit Sub
        End If
    Next i
End Sub

' Solo tiene sentido frenar el win-trading donde hay rating en juego. Si alguno no llega al
' nivel minimo el reto no mueve ELO y no hay razon para restringirlo.
Private Function RetoOtorgaElo(ByVal Oferente As Integer) As Boolean
    Dim i As Integer
    If UserList(Oferente).Stats.ELV < Retos.NivelMinimoELO Then Exit Function
    With UserList(Oferente).flags.SolicitudReto
        For i = 0 To UBound(.Jugadores)
            If Not IsValidUserRef(.Jugadores(i).CurIndex) Then Exit Function
            If UserList(.Jugadores(i).CurIndex.ArrayIndex).Stats.ELV < Retos.NivelMinimoELO Then Exit Function
        Next i
    End With
    RetoOtorgaElo = True
End Function

' Plan 2026-10-29 E1b: True si algun par de RIVALES (equipo izquierdo = indices pares, derecho = impares)
' comparte IP publica real o PC segun modAntitrampa; registra reto_misma_ip / reto_misma_pc una vez. En un
' reto por equipos basta un par: el ELO de un equipo es un promedio, asi que un solo jugador propio en el
' bando rival alcanza para pasarse rating. Companieros de equipo con la misma IP no importan.
Private Function RetoRivalesMismoOrigen(ByVal Sala As Integer) As Boolean
    On Error GoTo ErrHandler
    Dim i As Integer, j As Integer, motivo As String
    With Retos.Salas(Sala)
        For i = 0 To UBound(.Jugadores) Step 2
            If IsValidUserRef(.Jugadores(i)) Then
                For j = 1 To UBound(.Jugadores) Step 2
                    If IsValidUserRef(.Jugadores(j)) Then
                        motivo = AntitrampaKillMotivoMismoOrigen(.Jugadores(i).ArrayIndex, .Jugadores(j).ArrayIndex)
                        If LenB(motivo) > 0 Then
                            Call AntitrampaRetoRegistrar(.Jugadores(i).ArrayIndex, .Jugadores(j).ArrayIndex, Replace$(motivo, "kill_", "reto_"), _
                                    "sala=" & Sala & " jugadores=" & (UBound(.Jugadores) + 1) & " apuesta=" & .Rules.Bet)
                            RetoRivalesMismoOrigen = True
                            Exit Function
                        End If
                    End If
                Next j
            End If
        Next i
    End With
    Exit Function
ErrHandler:
    RetoRivalesMismoOrigen = False
    Call TraceError(Err.Number, Err.Description, "ModRetos.RetoRivalesMismoOrigen", Erl)
End Function

' ---------------------------------------------------------------------------------------
' Oficial 60fdb7b1: ciclo de vida de la sala y de la cola
' ---------------------------------------------------------------------------------------
Private Sub SacarDeReto(ByVal UserIndex As Integer)
    On Error GoTo SacarDeReto_Err
    With UserList(UserIndex)
        .flags.EnReto = False
        .flags.SalaReto = 0
        .Counters.CuentaRegresiva = SIN_CUENTA_REGRESIVA
    End With
    Exit Sub
SacarDeReto_Err:
    Call TraceError(Err.Number, Err.Description, "ModRetos.SacarDeReto", Erl)
End Sub

Private Function ObtenerGanador(ByVal Sala As Integer) As e_EquipoReto
    On Error GoTo ObtenerGanador_Err
    If Retos.Salas(Sala).Puntaje < 0 Then
        ObtenerGanador = e_EquipoReto.Izquierda
    Else
        ObtenerGanador = e_EquipoReto.Derecha
    End If
    Exit Function
ObtenerGanador_Err:
    Call TraceError(Err.Number, Err.Description, "ModRetos.ObtenerGanador", Erl)
End Function

Private Function EquipoTieneVivos(ByVal Sala As Integer, ByVal Equipo As e_EquipoReto) As Boolean
    On Error GoTo EquipoTieneVivos_Err
    Dim indiceJugador As Integer
    With Retos.Salas(Sala)
        ' El equipo izquierdo ocupa los indices pares y el derecho los impares
        For indiceJugador = IIf(Equipo = e_EquipoReto.Izquierda, 0, 1) To UBound(.Jugadores) Step 2
            If IsValidUserRef(.Jugadores(indiceJugador)) Then
                If UserList(.Jugadores(indiceJugador).ArrayIndex).flags.Muerto = 0 Then
                    EquipoTieneVivos = True
                    Exit Function
                End If
            End If
        Next
    End With
    Exit Function
EquipoTieneVivos_Err:
    Call TraceError(Err.Number, Err.Description, "ModRetos.EquipoTieneVivos", Erl)
End Function

Private Function ArmarNombresEquipo(ByVal Sala As Integer, ByVal Equipo As e_EquipoReto) As String
    On Error GoTo ArmarNombresEquipo_Err
    Dim indiceJugador As Integer
    Dim nombres       As String
    Dim ultimoNombre  As String
    With Retos.Salas(Sala)
        For indiceJugador = IIf(Equipo = e_EquipoReto.Izquierda, 0, 1) To UBound(.Jugadores) Step 2
            If IsValidUserRef(.Jugadores(indiceJugador)) Then
                If LenB(ultimoNombre) > 0 Then
                    nombres = nombres & IIf(LenB(nombres) > 0, ", ", vbNullString) & ultimoNombre
                End If
                ultimoNombre = UserList(.Jugadores(indiceJugador).ArrayIndex).name
            End If
        Next
    End With
    If LenB(nombres) > 0 Then
        ArmarNombresEquipo = nombres & " y " & ultimoNombre
    Else
        ArmarNombresEquipo = ultimoNombre
    End If
    Exit Function
ArmarNombresEquipo_Err:
    Call TraceError(Err.Number, Err.Description, "ModRetos.ArmarNombresEquipo", Erl)
End Function

Private Sub AbandonarDepositoItems(ByVal UserIndex As Integer, ByVal Sala As Integer)
    On Error GoTo AbandonarDepositoItems_Err
    Dim indiceJugador   As Integer
    Dim tUser           As t_UserReference
    Dim quedanGanadores As Boolean
    Call SacarDeReto(UserIndex)
    Call RevivirYLimpiar(UserIndex)
    Call DevolverPosAnterior(UserIndex)
    With Retos.Salas(Sala)
        For indiceJugador = 0 To UBound(.Jugadores)
            tUser = .Jugadores(indiceJugador)
            If tUser.ArrayIndex = UserIndex Then
                Call SetUserRef(.Jugadores(indiceJugador), 0)
            ElseIf IsValidUserRef(tUser) Then
                If UserList(tUser.ArrayIndex).flags.EnReto And UserList(tUser.ArrayIndex).flags.SalaReto = Sala Then
                    quedanGanadores = True
                End If
            End If
        Next
    End With
    If Not quedanGanadores Then
        Call TerminarTiempoAgarrarItems(Sala)
    End If
    Exit Sub
AbandonarDepositoItems_Err:
    Call TraceError(Err.Number, Err.Description, "ModRetos.AbandonarDepositoItems", Erl)
End Sub

Private Function EsOferenteEnColaValido(ByVal Oferente As Integer, ByVal NombreOferente As String) As Boolean
    On Error GoTo EsOferenteEnColaValido_Err
    Dim referencia As t_UserReference
    referencia = NameIndex(NombreOferente)
    If Not IsValidUserRef(referencia) Then Exit Function
    If referencia.ArrayIndex <> Oferente Then Exit Function
    If UserList(Oferente).flags.SolicitudReto.Estado <> e_SolicitudRetoEstado.EnCola Then Exit Function
    EsOferenteEnColaValido = True
    Exit Function
EsOferenteEnColaValido_Err:
    Call TraceError(Err.Number, Err.Description, "ModRetos.EsOferenteEnColaValido", Erl)
End Function

Private Function NombreRepetidoEnReto(ByVal NombreOferente As String, ByRef Jugadores() As String) As String
    On Error GoTo NombreRepetidoEnReto_Err
    Dim indiceJugador     As Integer
    Dim indiceComparacion As Integer
    For indiceJugador = 0 To UBound(Jugadores)
        If UCase$(Trim$(Jugadores(indiceJugador))) = UCase$(NombreOferente) Then
            NombreRepetidoEnReto = Jugadores(indiceJugador)
            Exit Function
        End If
        For indiceComparacion = indiceJugador + 1 To UBound(Jugadores)
            If UCase$(Trim$(Jugadores(indiceJugador))) = UCase$(Trim$(Jugadores(indiceComparacion))) Then
                NombreRepetidoEnReto = Jugadores(indiceJugador)
                Exit Function
            End If
        Next
    Next
    Exit Function
NombreRepetidoEnReto_Err:
    Call TraceError(Err.Number, Err.Description, "ModRetos.NombreRepetidoEnReto", Erl)
End Function


Public Function AreChallengeOpponents(ByVal FirstUserIndex As Integer, ByVal SecondUserIndex As Integer) As Boolean
    On Error GoTo AreChallengeOpponents_Err
    With UserList(FirstUserIndex).flags
        If Not .EnReto Or Not UserList(SecondUserIndex).flags.EnReto Then Exit Function
        If .SalaReto <> UserList(SecondUserIndex).flags.SalaReto Then Exit Function
        AreChallengeOpponents = (.EquipoReto <> UserList(SecondUserIndex).flags.EquipoReto)
    End With
    Exit Function
AreChallengeOpponents_Err:
    Call TraceError(Err.Number, Err.Description, "ModRetos.AreChallengeOpponents", Erl)
End Function

Public Function AreChallengeTeammates(ByVal FirstUserIndex As Integer, ByVal SecondUserIndex As Integer) As Boolean
    On Error GoTo AreChallengeTeammates_Err
    If FirstUserIndex = SecondUserIndex Then Exit Function
    With UserList(FirstUserIndex).flags
        If Not .EnReto Or Not UserList(SecondUserIndex).flags.EnReto Then Exit Function
        If .SalaReto <> UserList(SecondUserIndex).flags.SalaReto Then Exit Function
        AreChallengeTeammates = (.EquipoReto = UserList(SecondUserIndex).flags.EquipoReto)
    End With
    Exit Function
AreChallengeTeammates_Err:
    Call TraceError(Err.Number, Err.Description, "ModRetos.AreChallengeTeammates", Erl)
End Function


Public Function IsInChallengeFight(ByVal UserIndex As Integer) As Boolean
    On Error GoTo IsInChallengeFight_Err
    With UserList(UserIndex).flags
        If Not .EnReto Then Exit Function
        If .SalaReto <= 0 Then Exit Function
        IsInChallengeFight = (Retos.Salas(.SalaReto).Fase = e_FaseReto.EnJuego)
    End With
    Exit Function
IsInChallengeFight_Err:
    Call TraceError(Err.Number, Err.Description, "ModRetos.IsInChallengeFight", Erl)
End Function


Public Function IsInChallengeCountdown(ByVal UserIndex As Integer) As Boolean
    On Error GoTo IsInChallengeCountdown_Err
    With UserList(UserIndex)
        If Not .flags.EnReto Then Exit Function
        ' La cuenta va de TiempoConteo a 0 (el "¡YA!" sale en 0) y después queda en SIN_CUENTA_REGRESIVA
        IsInChallengeCountdown = (.Counters.CuentaRegresiva >= 0)
    End With
    Exit Function
IsInChallengeCountdown_Err:
    Call TraceError(Err.Number, Err.Description, "ModRetos.IsInChallengeCountdown", Erl)
End Function

' ---------------------------------------------------------------------------------------
' Ported from 1fa12989 + 41536cc9: vencimientos, desempate por tiempo, items retenidos
' ---------------------------------------------------------------------------------------

' Al enviarse y al entrar a la cola: cada estado tiene su propio plazo desde ese momento.
Private Sub TrackPendingRequest(ByVal Oferente As Integer)
    On Error GoTo TrackPendingRequest_Err
    UserList(Oferente).flags.SolicitudReto.SentTick = GetTickCountRaw()
    PendingRequests.Item(Oferente) = UserList(Oferente).name
    Exit Sub
TrackPendingRequest_Err:
    Call TraceError(Err.Number, Err.Description, "ModRetos.TrackPendingRequest", Erl)
End Sub

' Timer de retos (cada 10 s): una solicitud enviada vence a los 2 minutos si no aceptan todos y un reto en cola a
' los 5 minutos si no se libera ninguna sala. Antes podian quedar colgados para siempre.
Public Sub CheckChallengeRequestTimeouts()
    On Error GoTo CheckChallengeRequestTimeouts_Err
    Dim pendingKeys As Variant
    Dim keyIndex    As Long
    Dim Oferente    As Integer
    Dim elapsedMs   As Double
    If PendingRequests.count = 0 Then Exit Sub
    ' Copia de las claves: se pueden quitar entradas mientras se recorre
    pendingKeys = PendingRequests.Keys
    For keyIndex = 0 To UBound(pendingKeys)
        Oferente = pendingKeys(keyIndex)
        If Not IsPendingRequestOwner(Oferente, PendingRequests.Item(Oferente)) Then
            ' Ya arranco, se cancelo o el slot es de otro personaje
            Call PendingRequests.Remove(Oferente)
        Else
            With UserList(Oferente).flags.SolicitudReto
                ' TicksElapsed es a prueba de la vuelta del contador de 32 bits
                elapsedMs = TicksElapsed(.SentTick, GetTickCountRaw())
                If .Estado = e_SolicitudRetoEstado.Enviada And elapsedMs >= CDbl(CHALLENGE_REQUEST_TIMEOUT_SECONDS) * 1000# Then
                    Call PendingRequests.Remove(Oferente)
                    Call CancelarSolicitudReto(Oferente, MSG_RETO_SOLICITUD_VENCIDA, vbNullString) ' Msg2363
                ElseIf .Estado = e_SolicitudRetoEstado.EnCola And elapsedMs >= CDbl(CHALLENGE_QUEUE_TIMEOUT_SECONDS) * 1000# Then
                    Call PendingRequests.Remove(Oferente)
                    Call CancelarSolicitudReto(Oferente, MSG_RETO_COLA_VENCIDA, vbNullString) ' Msg2364
                End If
            End With
        End If
    Next keyIndex
    Exit Sub
CheckChallengeRequestTimeouts_Err:
    Call TraceError(Err.Number, Err.Description, "ModRetos.CheckChallengeRequestTimeouts", Erl)
End Sub

Private Function IsPendingRequestOwner(ByVal Oferente As Integer, ByVal NombreOferente As String) As Boolean
    On Error GoTo IsPendingRequestOwner_Err
    Dim referencia As t_UserReference
    referencia = NameIndex(NombreOferente)
    If Not IsValidUserRef(referencia) Then Exit Function
    If referencia.ArrayIndex <> Oferente Then Exit Function
    If UserList(Oferente).flags.SolicitudReto.Estado = e_SolicitudRetoEstado.Libre Then Exit Function
    IsPendingRequestOwner = True
    Exit Function
IsPendingRequestOwner_Err:
    Call TraceError(Err.Number, Err.Description, "ModRetos.IsPendingRequestOwner", Erl)
End Function

' Tiempo agotado con el marcador parejo en un reto sin empate permitido: 1) mas dano infligido, 2) ganador de la
' ultima ronda completa, 3) empate (41536cc9: antes era sorteo). Avisa solo a los jugadores de la sala.
Private Sub ResolveTimeoutTiebreak(ByVal Sala As Integer)
    On Error GoTo ResolveTimeoutTiebreak_Err
    Dim leftDamage    As Long
    Dim rightDamage   As Long
    Dim WinnerTeam    As e_EquipoReto
    Dim messageId     As Integer
    Dim messageExtra  As String
    Dim isDraw        As Boolean
    Dim indiceJugador As Integer
    leftDamage = GetTeamDamage(Sala, e_EquipoReto.Izquierda)
    rightDamage = GetTeamDamage(Sala, e_EquipoReto.Derecha)
    With Retos.Salas(Sala)
        If leftDamage <> rightDamage Then
            ' 1) Mas dano infligido
            If leftDamage > rightDamage Then
                WinnerTeam = e_EquipoReto.Izquierda
                messageExtra = ArmarNombresEquipo(Sala, WinnerTeam) & Chr$(172) & PonerPuntos(leftDamage) & Chr$(172) & PonerPuntos(rightDamage)
            Else
                WinnerTeam = e_EquipoReto.Derecha
                messageExtra = ArmarNombresEquipo(Sala, WinnerTeam) & Chr$(172) & PonerPuntos(rightDamage) & Chr$(172) & PonerPuntos(leftDamage)
            End If
            messageId = MSG_RETO_DESEMPATE_DANIO ' Msg2366
        ElseIf .RoundsPlayed > 0 Then
            ' 2) Ganador de la ultima ronda completa
            WinnerTeam = .LastRoundWinner
            messageId = MSG_RETO_DESEMPATE_ULTIMA_RONDA ' Msg2367
            messageExtra = ArmarNombresEquipo(Sala, WinnerTeam)
        Else
            ' 3) Ni el dano ni las rondas los separan: empate (el puntaje queda en 0)
            isDraw = True
            messageId = MSG_RETO_DESEMPATE_EMPATE ' Msg2368
            messageExtra = vbNullString
        End If
        ' ObtenerGanador lee el signo del puntaje: negativo = izquierda, positivo = derecha
        If Not isDraw Then
            If WinnerTeam = e_EquipoReto.Derecha Then
                .Puntaje = 1
            Else
                .Puntaje = -1
            End If
        End If
        ' Solo a los jugadores de la sala: el anuncio global lo hace FinalizarReto
        For indiceJugador = 0 To UBound(.Jugadores)
            If IsValidUserRef(.Jugadores(indiceJugador)) Then
                Call WriteLocaleMsg(.Jugadores(indiceJugador).ArrayIndex, messageId, e_TextChannel.TEXTCHANNEL_EVENT, e_FontTypeNames.FONTTYPE_New_Eventos, messageExtra)
            End If
        Next indiceJugador
    End With
    Exit Sub
ResolveTimeoutTiebreak_Err:
    Call TraceError(Err.Number, Err.Description, "ModRetos.ResolveTimeoutTiebreak", Erl)
End Sub

Private Function GetTeamDamage(ByVal Sala As Integer, ByVal Equipo As e_EquipoReto) As Long
    On Error GoTo GetTeamDamage_Err
    Dim indiceJugador As Integer
    Dim teamDamage    As Long
    With Retos.Salas(Sala)
        ' El equipo izquierdo ocupa los indices pares y el derecho los impares; quien abandono ya no suma
        For indiceJugador = IIf(Equipo = e_EquipoReto.Izquierda, 0, 1) To UBound(.Jugadores) Step 2
            If IsValidUserRef(.Jugadores(indiceJugador)) Then
                teamDamage = teamDamage + UserList(.Jugadores(indiceJugador).ArrayIndex).flags.ChallengeDamageDealt
            End If
        Next indiceJugador
    End With
    GetTeamDamage = teamDamage
    Exit Function
GetTeamDamage_Err:
    Call TraceError(Err.Number, Err.Description, "ModRetos.GetTeamDamage", Erl)
End Function

' Llamado desde DoDamageOrHeal antes de restar la vida: todo el dano entre jugadores pasa por ahi (golpes, hechizos,
' proyectiles, trampas y dano en el tiempo). Cuenta solo la vida que realmente le quito; companeros y otras salas no.
Public Sub RegisterChallengeDamage(ByVal AttackerIndex As Integer, ByVal VictimIndex As Integer, ByVal DamageAmount As Long)
    On Error GoTo RegisterChallengeDamage_Err
    Dim effectiveDamage As Long
    If DamageAmount <= 0 Then Exit Sub
    If Not AreChallengeOpponents(AttackerIndex, VictimIndex) Then Exit Sub
    If Not IsInChallengeFight(AttackerIndex) Then Exit Sub
    effectiveDamage = DamageAmount
    If effectiveDamage > UserList(VictimIndex).Stats.MinHp Then
        effectiveDamage = UserList(VictimIndex).Stats.MinHp
    End If
    If effectiveDamage <= 0 Then Exit Sub
    With UserList(AttackerIndex).flags
        .ChallengeDamageDealt = .ChallengeDamageDealt + effectiveDamage
    End With
    Exit Sub
RegisterChallengeDamage_Err:
    Call TraceError(Err.Number, Err.Description, "ModRetos.RegisterChallengeDamage", Erl)
End Sub

' Abandono en un reto con caida de items: los items que caerian al morir salen del inventario en el momento (sin
' duplicado aunque se desconecte) y quedan retenidos en la sala con el equipo de quien los dejo.
Private Sub HoldAbandonedItems(ByVal UserIndex As Integer, ByVal Sala As Integer)
    On Error GoTo HoldAbandonedItems_Err
    Dim inventorySlot As Byte
    Dim itemIndex     As Integer
    Dim heldItem      As t_Obj
    Dim heldBefore    As Integer
    heldBefore = Retos.Salas(Sala).HeldItemCount
    With UserList(UserIndex)
        For inventorySlot = 1 To .CurrentInventorySlots
            itemIndex = .invent.Object(inventorySlot).ObjIndex
            If itemIndex > 0 Then
                ' Mismo criterio que la caida normal del reto (TirarItemsEnPos)
                If ItemSeCae(itemIndex) And PirataCaeItem(UserIndex, inventorySlot) And Not ItemNewbieProtegidoAlMorir(UserIndex, itemIndex) Then
                    heldItem.ObjIndex = itemIndex
                    heldItem.amount = .invent.Object(inventorySlot).amount
                    heldItem.ElementalTags = .invent.Object(inventorySlot).ElementalTags
                    Retos.Salas(Sala).HeldItemCount = Retos.Salas(Sala).HeldItemCount + 1
                    ReDim Preserve Retos.Salas(Sala).HeldItems(1 To Retos.Salas(Sala).HeldItemCount)
                    Retos.Salas(Sala).HeldItems(Retos.Salas(Sala).HeldItemCount) = heldItem
                    ReDim Preserve Retos.Salas(Sala).HeldItemTeams(1 To Retos.Salas(Sala).HeldItemCount)
                    Retos.Salas(Sala).HeldItemTeams(Retos.Salas(Sala).HeldItemCount) = .flags.EquipoReto
                    ' Sale del inventario (se desequipa si estaba puesto)
                    Call QuitarUserInvItem(UserIndex, inventorySlot, heldItem.amount)
                    Call UpdateUserInv(False, UserIndex, inventorySlot)
                End If
            End If
        Next inventorySlot
    End With
    If Retos.Salas(Sala).HeldItemCount > heldBefore Then
        Call WriteLocaleMsg(UserIndex, MSG_RETO_ITEMS_RETENIDOS, e_TextChannel.TEXTCHANNEL_EVENT, e_FontTypeNames.FONTTYPE_New_Eventos, vbNullString) ' Msg2369=Abandonaste un reto con caída de items: tus items quedan para el ganador.
    End If
    Exit Sub
HoldAbandonedItems_Err:
    Call TraceError(Err.Number, Err.Description, "ModRetos.HoldAbandonedItems", Erl)
End Sub

' Al empezar la fase de items: los retenidos caen en el centro de la sala junto con los de los perdedores.
Private Sub DropHeldItems(ByVal Sala As Integer)
    On Error GoTo DropHeldItems_Err
    Dim heldIndex As Integer
    Dim centerPos As t_WorldPos
    Dim freePos   As t_WorldPos
    With Retos.Salas(Sala)
        If .HeldItemCount <= 0 Then Exit Sub
        centerPos = GetChallengeRoomCenter(Sala)
        For heldIndex = 1 To .HeldItemCount
            freePos.x = 0
            freePos.y = 0
            Call Tilelibre(centerPos, freePos, .HeldItems(heldIndex), True, True, False)
            If freePos.x <> 0 And freePos.y <> 0 Then
                Call MakeObj(.HeldItems(heldIndex), freePos.Map, freePos.x, freePos.y, True)
            Else
                ' Sin lugar en la sala: se pierde, igual que en TirarItemsEnPos
                Call LogError("ModRetos.DropHeldItems: sin lugar en sala " & Sala & " para obj " & .HeldItems(heldIndex).ObjIndex & " x" & .HeldItems(heldIndex).amount)
            End If
        Next heldIndex
        .HeldItemCount = 0
        Erase .HeldItems
        Erase .HeldItemTeams
    End With
    Exit Sub
DropHeldItems_Err:
    Call TraceError(Err.Number, Err.Description, "ModRetos.DropHeldItems", Erl)
End Sub

' Empate con items retenidos (41536cc9): si abandonaron de un solo lado van al equipo rival; si abandonaron de los
' dos lados cada equipo recupera lo de su companero. Directo al inventario o, si no entra, a los pies.
Private Sub DeliverHeldItemsOnDraw(ByVal Sala As Integer)
    On Error GoTo DeliverHeldItemsOnDraw_Err
    Dim heldIndex     As Integer
    Dim hasLeftHeld   As Boolean
    Dim hasRightHeld  As Boolean
    Dim receiverTeam  As e_EquipoReto
    Dim receiverIndex As Integer
    With Retos.Salas(Sala)
        If .HeldItemCount <= 0 Then Exit Sub
        For heldIndex = 1 To .HeldItemCount
            If .HeldItemTeams(heldIndex) = e_EquipoReto.Izquierda Then
                hasLeftHeld = True
            Else
                hasRightHeld = True
            End If
        Next heldIndex
        For heldIndex = 1 To .HeldItemCount
            If hasLeftHeld And hasRightHeld Then
                receiverTeam = .HeldItemTeams(heldIndex)
            Else
                receiverTeam = EquipoContrario(.HeldItemTeams(heldIndex))
            End If
            receiverIndex = FindTeamMember(Sala, receiverTeam)
            If receiverIndex = 0 Then
                receiverIndex = FindTeamMember(Sala, EquipoContrario(receiverTeam))
            End If
            If receiverIndex > 0 Then
                If Not MeterItemEnInventario(receiverIndex, .HeldItems(heldIndex)) Then
                    Call TirarItemAlPiso(UserList(receiverIndex).pos, .HeldItems(heldIndex))
                End If
            Else
                Call LogError("ModRetos.DeliverHeldItemsOnDraw: sin receptor en sala " & Sala & " para obj " & .HeldItems(heldIndex).ObjIndex & " x" & .HeldItems(heldIndex).amount)
            End If
        Next heldIndex
        .HeldItemCount = 0
        Erase .HeldItems
        Erase .HeldItemTeams
    End With
    Exit Sub
DeliverHeldItemsOnDraw_Err:
    Call TraceError(Err.Number, Err.Description, "ModRetos.DeliverHeldItemsOnDraw", Erl)
End Sub

Private Function FindTeamMember(ByVal Sala As Integer, ByVal Equipo As e_EquipoReto) As Integer
    On Error GoTo FindTeamMember_Err
    Dim indiceJugador As Integer
    With Retos.Salas(Sala)
        ' El equipo izquierdo ocupa los indices pares y el derecho los impares
        For indiceJugador = IIf(Equipo = e_EquipoReto.Izquierda, 0, 1) To UBound(.Jugadores) Step 2
            If IsValidUserRef(.Jugadores(indiceJugador)) Then
                FindTeamMember = .Jugadores(indiceJugador).ArrayIndex
                Exit Function
            End If
        Next indiceJugador
    End With
    Exit Function
FindTeamMember_Err:
    Call TraceError(Err.Number, Err.Description, "ModRetos.FindTeamMember", Erl)
End Function

' Solo las casillas con objeto: EraseObj avisa al area aunque la casilla este vacia (antes 437 paquetes por sala).
Private Sub ClearChallengeRoomFloor(ByVal Sala As Integer)
    On Error GoTo ClearChallengeRoomFloor_Err
    Dim posX As Integer
    Dim posY As Integer
    With Retos.Salas(Sala)
        For posX = .PosIzquierda.x To .PosDerecha.x
            For posY = .PosIzquierda.y To .PosDerecha.y
                If MapData(posX, posY, .PosIzquierda.Map).ObjInfo.ObjIndex > 0 Then
                    Call EraseObj(MapData(posX, posY, .PosIzquierda.Map).ObjInfo.amount, .PosIzquierda.Map, posX, posY)
                End If
            Next posY
        Next posX
    End With
    Exit Sub
ClearChallengeRoomFloor_Err:
    Call TraceError(Err.Number, Err.Description, "ModRetos.ClearChallengeRoomFloor", Erl)
End Sub

Private Function GetChallengeRoomCenter(ByVal Sala As Integer) As t_WorldPos
    On Error GoTo GetChallengeRoomCenter_Err
    With Retos.Salas(Sala)
        GetChallengeRoomCenter.Map = .PosIzquierda.Map
        GetChallengeRoomCenter.x = ((.PosDerecha.x - .PosIzquierda.x) \ 2) + .PosIzquierda.x
        GetChallengeRoomCenter.y = ((.PosDerecha.y - .PosIzquierda.y) \ 2) + .PosIzquierda.y
    End With
    Exit Function
GetChallengeRoomCenter_Err:
    Call TraceError(Err.Number, Err.Description, "ModRetos.GetChallengeRoomCenter", Erl)
End Function

' Login: mapas de las salas de Retos.dat (reemplaza los 324/372/389/390 escritos a mano).
Public Function IsChallengeMap(ByVal Map As Integer) As Boolean
    On Error GoTo IsChallengeMap_Err
    Dim Sala As Integer
    For Sala = 1 To Retos.TotalSalas
        If Retos.Salas(Sala).PosIzquierda.Map = Map Then
            IsChallengeMap = True
            Exit Function
        End If
    Next Sala
    Exit Function
IsChallengeMap_Err:
    Call TraceError(Err.Number, Err.Description, "ModRetos.IsChallengeMap", Erl)
End Function
