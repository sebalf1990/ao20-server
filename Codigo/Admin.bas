Attribute VB_Name = "Admin"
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
Public AdministratorAccounts As Dictionary
' Cuentas (email) EXENTAS del cupo de personajes: solo Admines y Dioses del Server.ini
' (decision del dueno 2026-08-07). No incluye SemiDioses/Consejeros/RM: esos siguen
' con el cupo de su tier. Se llena en loadAdministrativeUsers (FileIO.bas).
Public UnlimitedCharAccounts As Dictionary

Public Type t_Motd
    texto As String
    Formato As String
End Type

Public MaxLines As Integer
Public MOTD()   As t_Motd

Public Type tAPuestas
    Ganancias As Long
    Perdidas As Long
    Jugadas As Long
End Type

Public Apuestas                      As tAPuestas
Public NPCs                          As Long
Public DebugSocket                   As Boolean
Public horas                         As Long
Public dias                          As Long
Public MinsRunning                   As Long
Public ReiniciarServer               As Long
Public tInicioServer                 As Long
'INTERVALOS
Public SanaIntervaloSinDescansar     As Integer
Public StaminaIntervaloSinDescansar  As Integer
Public SanaIntervaloDescansar        As Integer
Public StaminaIntervaloDescansar     As Integer
Public IntervaloPerderStamina        As Integer
Public IntervaloSed                  As Integer
Public IntervaloHambre               As Integer
Public IntervaloVeneno               As Integer
'Ladder
Public IntervaloIncineracion         As Integer
Public IntervaloInmovilizado         As Integer
Public IntervaloMaldicion            As Integer
'Ladder
Public IntervaloParalizado           As Integer
Public IntervaloInvisible            As Integer
Public IntervaloFrio                 As Integer
Public IntervaloWavFx                As Integer
Public IntervaloNPCPuedeAtacar       As Integer
Public IntervaloInvocacion           As Integer
Public IntervaloOculto               As Long
Public IntervaloTalk                 As Long
Public IntervaloLeftClick            As Long
Public IntervaloUserPuedeAtacar      As Long
Public IntervaloMagiaGolpe           As Long
Public IntervaloGolpeMagia           As Long
Public IntervaloUserPuedeCastear     As Long
Public IntervaloTrabajarExtraer      As Long
Public IntervaloNpcOwner             As Long
Public IntervaloTrabajarConstruir    As Long
Public IntervaloCerrarConexion       As Long '[Gonzalo]
Public IntervaloCerrarConexionEnDungeon As Long
Public IntervaloUserPuedeUsarU       As Long
Public IntervaloUserPuedeUsarClic    As Long
Public IntervaloGolpeUsar            As Long
Public IntervaloFlechasCazadores     As Long
Public TimeoutPrimerPaquete          As Long
Public TimeoutEsperandoLoggear       As Long
Public IntervaloTirar                As Long
Public IntervaloMeditar              As Long
Public IntervaloCaminar              As Long
Public IntervaloEnCombate            As Long
Public IntervaloPuedeSerAtacado      As Long
Public IntervaloGuardarUsuarios      As Long
Public LimiteGuardarUsuarios         As Integer
Public IntervaloTimerGuardarUsuarios As Long
Public IntervaloMensajeGlobal        As Long
Public Const IntervaloConsultaGM     As Long = 300000
Public IntervalAutomatedAction       As Long
Public IntervalPhoenixSpawn          As Long
Public IntervalPhoenixSpawnJitter    As Long
Public IntervalUnderworldSpawn       As Long
Public IntervalChangeGlobalQuestsState       As Long
'BALANCE
Public PorcentajeRecuperoMana        As Integer
Public RecoveryMana                  As Integer
Public MultiplierManaxSkills         As Currency
Public ManaCommonLute                As Integer
Public ManaMagicLute                 As Integer
Public ManaElvenLute                 As Integer
Public DificultadSubirSkill          As Integer
Public RequiredSpellDisplayTime      As Integer
Public MaxInvisibleSpellDisplayTime  As Integer
Public DesbalancePromedioVidas       As Single
Public RangoVidas                    As Single
Public CapVidaMax                    As Single
Public CapVidaMin                    As Single
Public ExpLevelUp(1 To STAT_MAXELV)  As Long
Public InfluenciaPromedioVidas       As Single
Public CriticalHitDmgModifier          As Single
Public IgnoreArmorChance            As Single
Public ExtraBackstabChance  As Single
Public AssasinStabbingChance             As Single
Public HunterStabbingChance              As Single
Public BardStabbingChance                As Single
Public GenericStabbingChance                As Single
Public BanditCriticalHitChance           As Single
Public MinutosWs                         As Long
Public PlayerStunTime                    As Long
Public GuildCallCooldown                 As Long
Public NpcStunTime                       As Long
Public PlayerInmuneTime                  As Long
Public MultiShotReduction                As Single
Public HomeTimer                         As Integer
Public HomeTimerAdventurer               As Integer
Public HomeTimerHero                     As Integer
Public HomeTimerLegend                   As Integer
Public MagicSkillBonusDamageModifier     As Single
Public MRSkillProtectionModifier         As Single
Public MRSkillNpcProtectionModifier      As Single
Public AssistDamageValidTime             As Long 'valid time for damage to count as assit
Public AssistHelpValidTime               As Long 'valid time for helpful spell to count as assist
Public HideAfterHitTime                  As Long 'required time to hide again after a hit remove us from this state
Public FactionReKillTime                 As Long 'required time between killing the same user to get factions points
Public KillsMismaParejaPorDia            As Long 'plan 2026-10-29 E1b: kills que cuentan por dia por pareja asesino->victima (0 = sin tope)
Public AirHitReductParalisisTime         As Integer 'you can hit to the air to reduce inmo/paralisis time
Public PorcentajePescaSegura             As Integer 'Porcentaje de reducción a la pesca en zona segura
Public DivineBloodHealingMultiplierBonus As Single
Public DivineBloodManaCostMultiplier     As Single
Public WarriorLifeStealOnHitMultiplier   As Single
Public Puerto                            As Long
Public ListenIp                          As String
Public MAXPASOS                          As Long
Public BootDelBackUp                     As Byte
Public Lloviendo                         As Boolean
Public Nebando                           As Boolean
Public Nieblando                         As Boolean
Public IpList                            As New Collection
Public Baneos                            As New Collection

Sub ReSpawnOrigPosNpcs()
    On Error GoTo Handler
    Dim i     As Integer
    Dim MiNPC As t_Npc
    For i = 1 To LastNPC
        'OJO
        If NpcList(i).flags.NPCActive Then
            If InMapBounds(NpcList(i).Orig.Map, NpcList(i).Orig.x, NpcList(i).Orig.y) And NpcList(i).Numero = Guardias Then
                MiNPC = NpcList(i)
                Call QuitarNPC(i, eResetPos)
                Call ReSpawnNpc(MiNPC)
            End If
        End If
    Next i
    Exit Sub
Handler:
    Call TraceError(Err.Number, Err.Description, "Admin.ReSpawnOrigPosNpcs", Erl)
End Sub

Sub WorldSave()
    On Error GoTo Handler
    Dim LoopX As Integer
    Call SendData(SendTarget.ToAll, 0, PrepareMessageLocaleMsg(MSG_SERVIDOR_INICIANDO_WORLDSAVE, vbNullString, e_TextChannel.TEXTCHANNEL_SERVER_STAFF, e_FontTypeNames.FONTTYPE_SERVER)) 'Msg1732=Servidor » Iniciando WorldSave
    Call ReSpawnOrigPosNpcs 'respawn de los guardias en las pos originales
    Dim j As Integer, k As Integer
    For j = 1 To NumMaps
        If MapInfo(j).backup_mode = 1 Then k = k + 1
    Next j
    FrmStat.ProgressBar1.Min = 0
    FrmStat.ProgressBar1.max = k
    FrmStat.ProgressBar1.value = 0
    For LoopX = 1 To NumMaps
        'DoEvents
        If MapInfo(LoopX).backup_mode = 1 Then
            FrmStat.ProgressBar1.value = FrmStat.ProgressBar1.value + 1
        End If
    Next LoopX
    FrmStat.Visible = False
    Call SendData(SendTarget.ToAll, 0, PrepareMessageLocaleMsg(MSG_WORLD_SAVE_NOTIFICATION, vbNullString, e_TextChannel.TEXTCHANNEL_SERVER_STAFF, e_FontTypeNames.FONTTYPE_SERVER))
    Exit Sub
Handler:
    Call TraceError(Err.Number, Err.Description, "Admin.WorldSave", Erl)
End Sub

Public Sub PurgarPenas()
    On Error GoTo PurgarPenas_Err
    Dim i As Long
    For i = 1 To LastUser
        If UserList(i).flags.UserLogged Then
            If UserList(i).Counters.Pena > 0 And UserList(i).flags.Muerto = 0 Then
                UserList(i).Counters.Pena = UserList(i).Counters.Pena - 1
                If UserList(i).Counters.Pena < 1 Then
                    UserList(i).Counters.Pena = 0
                    Call WarpUserChar(i, Libertad.Map, Libertad.x, Libertad.y, True)
                    'Msg1103= Has sido liberado.
                    Call WriteLocaleMsg(i, MSG_HAS_SIDO_LIBERADO, e_TextChannel.TEXTCHANNEL_SERVER_STAFF, e_FontTypeNames.FONTTYPE_SERVER)
                End If
            End If
        End If
    Next i
    Exit Sub
PurgarPenas_Err:
    Call TraceError(Err.Number, Err.Description, "Admin.PurgarPenas", Erl)
End Sub


Private Sub DetenerTrabajoPorCarcel(ByVal UserIndex As Integer)
    On Error GoTo DetenerTrabajoPorCarcel_Err

    With UserList(UserIndex)
        If .Counters.Trabajando > 0 Or .Counters.LastTrabajo > 0 Or .flags.UsandoMacro Or .AutomatedAction.IsActive Then
            Call WriteMacroTrabajoToggle(UserIndex, False)
            Call WriteWorkRequestTarget(UserIndex, 0)
            Call ResetUserAutomatedActions(UserIndex)
        End If

        .Counters.LastTrabajo = 0
        .flags.TargetObj = 0
        .flags.TargetObjMap = 0
        .flags.TargetObjX = 0
        .flags.TargetObjY = 0
        .flags.TargetObjInvIndex = 0
        .flags.TargetObjInvSlot = 0
    End With

    Exit Sub
DetenerTrabajoPorCarcel_Err:
    Call TraceError(Err.Number, Err.Description, "Admin.DetenerTrabajoPorCarcel", Erl)
End Sub


Private Function IsRemovableInventoryItemInJail(ByVal ObjIndex As Integer) As Boolean
    With ObjData(ObjIndex)
        'fish
        If .OBJType = otUseOnce And .Subtipo = 1 Then
            IsRemovableInventoryItemInJail = True
            Exit Function
        End If
        If .OBJType = otWood Then
            IsRemovableInventoryItemInJail = True
            Exit Function
        End If
        If .OBJType = otMinerals Then
            IsRemovableInventoryItemInJail = True
            Exit Function
        End If
    End With
End Function

Private Sub RemoveCriticalObjectsWhileEnteringJail(ByVal UserIndex As Integer)
    On Error GoTo RemoveCriticalObjectsWhileEnteringJail_Err
    Dim Slot As Integer
    With UserList(UserIndex)
        For Slot = 1 To .CurrentInventorySlots
                If .invent.Object(Slot).ObjIndex > 0 Then
                    If IsRemovableInventoryItemInJail(.invent.Object(Slot).ObjIndex) Then
                        Call QuitarUserInvItem(UserIndex, CByte(Slot), .invent.Object(Slot).Amount)
                    End If
                End If
        Next Slot
        Call UpdateUserInv(True, UserIndex, 0)
    End With
    Exit Sub
RemoveCriticalObjectsWhileEnteringJail_Err:
    Call TraceError(Err.Number, Err.Description, "Admin.RemoveCriticalObjectsWhileEnteringJail", Erl)
End Sub

Public Sub Encarcelar(ByVal UserIndex As Integer, ByVal minutos As Long, Optional ByVal GmName As String = vbNullString)
    On Error GoTo Encarcelar_Err
    Dim JailIssuer As String
    If EsGM(UserIndex) Then Exit Sub
    ' Si estaba en un reto, primero lo abandona (pierde el reto) y después va a la cárcel
    If UserList(UserIndex).flags.EnReto Then
        Call AbandonarReto(UserIndex, False)
    End If
    UserList(UserIndex).Counters.Pena = minutos
    Call DetenerTrabajoPorCarcel(UserIndex)
    Call RemoveCriticalObjectsWhileEnteringJail(UserIndex)
    Call WarpUserChar(UserIndex, Prision.Map, Prision.x, Prision.y, True)
    If LenB(GmName) = 0 Then
        'Msg1107= Has sido encarcelado, deberas permanecer en la carcel  ¬1 minutos.
        Call WriteLocaleMsg(UserIndex, MSG_SIDO_ENCARCELADO_DEBERAS_PERMANECER_CARCEL_MINUTOS, e_TextChannel.TEXTCHANNEL_SERVER_STAFF, e_FontTypeNames.FONTTYPE_SERVER, minutos)
    Else
        Call WriteLocaleMsg(UserIndex, MSG_HA_ENCARCELADO_DEBERAS_PERMANECER_CARCEL_MINUTOS, e_TextChannel.TEXTCHANNEL_SERVER_STAFF, e_FontTypeNames.FONTTYPE_SERVER, GmName & "¬" & minutos) 'Msg1617=¬1 te ha encarcelado, deberás permanecer en la cárcel ¬2 minutos.
    End If
    If LenB(GmName) = 0 Then
        JailIssuer = "el sistema"
    Else
        JailIssuer = GmName
    End If
    Call LogBanByName(UserList(UserIndex).name, JailIssuer, "Encarcelado durante " & minutos & " minutos")
    Exit Sub
Encarcelar_Err:
    Call TraceError(Err.Number, Err.Description, "Admin.Encarcelar", Erl)
End Sub

Public Function BANCheck(ByVal name As String) As Boolean
    On Error GoTo BANCheck_Err
    BANCheck = BANCheckDatabase(name)
    Exit Function
BANCheck_Err:
    Call TraceError(Err.Number, Err.Description, "Admin.BANCheck", Erl)
End Function


Public Function PersonajeExiste(ByVal name As String) As Boolean
    On Error GoTo PersonajeExiste_Err

    ' ------------------------------------------------------------------
    ' Purpose:
    '   Check if a character with the given name exists in the database.
    '
    ' Why this implementation:
    '   - Uses SELECT 1 ... LIMIT 1 instead of COUNT(*)
    '   - This allows SQLite to stop at the FIRST match (much faster)
    '   - Avoids scanning all matching rows unnecessarily
    '
    ' Case-insensitive comparison:
    '   - Uses "COLLATE NOCASE" so we don't rely on LCase$()
    '   - This preserves index usage and avoids string allocations
    '
    ' Expected behavior:
    '   - Returns True if at least one row exists
    '   - Returns False if no rows match
    ' ------------------------------------------------------------------

    Dim RS As ADODB.Recordset

    Set RS = Query( _
        "SELECT 1 FROM user WHERE name = ? COLLATE NOCASE LIMIT 1;", _
        Name _
    )

    ' If the recordset is valid and not empty, at least one match exists
    If Not RS Is Nothing Then
        PersonajeExiste = Not RS.EOF
    Else
        PersonajeExiste = False
    End If

    Exit Function

PersonajeExiste_Err:
    ' Log error with full context for debugging
    Call TraceError(Err.Number, Err.Description, "Admin.PersonajeExiste", Erl)

    ' Safe fallback
    PersonajeExiste = False
End Function

' Plan borrar-personaje: existe un personaje VIVO (deleted = 0) con ese nombre. Para los flujos de clan por
' nombre: un nombre que solo usa un personaje borrado cuenta como inexistente.
Public Function PersonajeVivoExiste(ByVal name As String) As Boolean
    On Error GoTo PersonajeVivoExiste_Err
    Dim RS As ADODB.Recordset
    Set RS = Query("SELECT 1 FROM user WHERE name = ? COLLATE NOCASE AND deleted = 0 LIMIT 1;", name)
    If Not RS Is Nothing Then PersonajeVivoExiste = Not RS.EOF
    Exit Function
PersonajeVivoExiste_Err:
    Call TraceError(Err.Number, Err.Description, "Admin.PersonajeVivoExiste", Erl)
    PersonajeVivoExiste = False
End Function

' Plan borrar-personaje: nombre libre para CREAR un personaje. Un nombre es libre si ningun personaje
' vivo (deleted = 0) lo usa y no esta reservado para un GM/rol (las listas de Server.ini se resuelven por
' NOMBRE: un nombre liberado por un borrado no puede volver a crearse si figura ahi). Ante un error de
' base se cierra (False): mejor negar una creacion que pisar un nombre. PersonajeExiste queda como esta
' para los comandos GM, que si tienen que poder encontrar un personaje borrado.
Public Function NombreDisponible(ByVal name As String) As Boolean
    On Error GoTo NombreDisponible_Err
    NombreDisponible = False
    Dim upperName As String
    upperName = UCase$(Trim$(name))
    If EsGmChar(upperName) Then Exit Function
    If EsRolesMaster(upperName) Then Exit Function
    Dim RS As ADODB.Recordset
    Set RS = Query("SELECT 1 FROM user WHERE name = ? COLLATE NOCASE AND deleted = 0 LIMIT 1;", name)
    If RS Is Nothing Then Exit Function
    NombreDisponible = RS.EOF
    Exit Function
NombreDisponible_Err:
    Call TraceError(Err.Number, Err.Description, "Admin.NombreDisponible", Erl)
    NombreDisponible = False
End Function

Public Function IsValidUserId(ByVal UserId As Long) As Boolean
    IsValidUserId = GetUserValueById(UserId, "COUNT(*)") > 0
End Function

Public Sub UnBan(ByVal name As String)
    On Error GoTo UnBan_Err
    Call UnBanDatabase(name)
    'Remove it from the banned people database
    Call WriteVar(App.path & "\logs\" & "BanDetail.dat", name, "BannedBy", "")
    Call WriteVar(App.path & "\logs\" & "BanDetail.dat", name, "Reason", "")
    Exit Sub
UnBan_Err:
    Call TraceError(Err.Number, Err.Description, "Admin.UnBan", Erl)
End Sub

' ---------------------------------------------------------------------------
' UserDarPrivilegioLevel
'
' LA WEB ES LA FUENTE DE LOS PRIVILEGIOS (plan 31.001, ola 5, decision D6).
'
' Antes el rango salia de cruzar el NOMBRE del personaje contra las secciones
' [Admines]/[Dioses]/[SemiDioses]/[Consejeros] de Server.ini. Eso no tenia
' ningun vinculo con la cuenta: dos listas independientes -quien entra al
' panel de la web y quien es GM en el juego- que nadie podia cruzar.
'
' Con el bridge prendido el rango sale del mapa que la web mando en el login
' de ESA cuenta (UserList(UserIndex).GmCharsBridge). El vinculo cuenta-rango
' es estructural: no hace falta preguntarse de quien es un personaje, porque
' el mapa YA es de la cuenta que se autentico. Sin entrada para ese nombre, el
' resultado es User.
'
' SERVER.INI QUEDA SOLO COMO FALLBACK DE DEV LOCAL (bridge apagado). Con el
' bridge prendido NO se consulta, y es a proposito: si se consultara, un
' Server.ini viejo olvidado en la VM podria ELEVAR a alguien que la web ya no
' considera GM, y el punto de esta ola es que haya una sola lista.
'
' UserIndex es OPCIONAL porque hay llamadores que preguntan por un personaje
' que NO esta conectado (Penas.Ban, los comandos de GM sobre alguien offline).
' Esos siguen cayendo en Server.ini: el mapa de una cuenta solo existe mientras
' esa cuenta tiene una sesion abierta. Consecuencia conocida y aceptada: con el
' bridge prendido, comparar privilegios contra un GM OFFLINE devuelve User.
' Se acepta porque el unico efecto es que la comparacion no lo proteja estando
' desconectado; estando conectado, .flags.Privilegios ya tiene el valor bueno.
' ---------------------------------------------------------------------------
Public Function UserDarPrivilegioLevel(ByVal name As String, _
                                       Optional ByVal UserIndex As Integer = 0) As e_PlayerType
    On Error GoTo UserDarPrivilegioLevel_Err
    '***************************************************
    'Author: Unknown
    'Last Modification: 03/02/07
    'Last Modified By: Juan Martín Sotuyo Dodero (Maraxus)
    '***************************************************
    ' Default explicito: si algo falla y salta al manejador de error, el valor
    ' devuelto tiene que ser un e_PlayerType valido y el mas bajo, no un 0 que
    ' no corresponde a ningun miembro del enum.
    UserDarPrivilegioLevel = e_PlayerType.User
    If UserIndex > 0 Then
        If AccountBridge_Enabled() Then
            UserDarPrivilegioLevel = AccountBridge_PrivilegiosDePersonaje( _
                    UserList(UserIndex).GmCharsBridge, name)
            Exit Function
        End If
    End If
    If EsAdmin(name) Then
        UserDarPrivilegioLevel = e_PlayerType.Admin
    ElseIf EsDios(name) Then
        UserDarPrivilegioLevel = e_PlayerType.Dios
    ElseIf EsSemiDios(name) Then
        UserDarPrivilegioLevel = e_PlayerType.SemiDios
    ElseIf EsConsejero(name) Then
        UserDarPrivilegioLevel = e_PlayerType.Consejero
    Else
        UserDarPrivilegioLevel = e_PlayerType.User
    End If
    Exit Function
UserDarPrivilegioLevel_Err:
    Call TraceError(Err.Number, Err.Description, "Admin.UserDarPrivilegioLevel", Erl)
End Function

Public Sub BanTemporal(ByVal nombre As String, ByVal dias As Integer, Causa As String, Baneador As String)
    On Error GoTo BanTemporal_Err
    Dim tBan As tBaneo
    Set tBan = New tBaneo
    tBan.name = UCase$(nombre)
    tBan.FechaLiberacion = (Now + dias)
    tBan.Causa = Causa
    tBan.Baneador = Baneador
    Call Baneos.Add(tBan)
    Call SaveBan(Baneos.count)
    Call LogBanByName(tBan.name, tBan.Baneador, tBan.Causa)
    Call SendData(SendTarget.ToAdminsYDioses, 0, PrepareMessageLocaleMsg(MSG_BANEADO_DURANTE_PROXIMOS_DIAS_MEDIDA_TOMADA, nombre & "¬" & Causa & "¬" & dias & "¬" & Baneador, e_TextChannel.TEXTCHANNEL_SERVER_STAFF, e_FontTypeNames.FONTTYPE_WARNING)) 'Msg1705=¬1 fue baneado por ¬2 durante los próximos ¬3 días. La medida fue tomada por: ¬4.
    Exit Sub
BanTemporal_Err:
    Call TraceError(Err.Number, Err.Description, "Admin.BanTemporal", Erl)
End Sub

Sub SaveBans()
    On Error GoTo SaveBans_Err
    Dim num As Integer
    Call WriteVar(DatPath & "baneos.dat", "INIT", "NumeroBans", Baneos.count)
    For num = 1 To Baneos.count
        Call WriteVar(DatPath & "baneos.dat", "BANEO" & num, "USER", Baneos(num).name)
        Call WriteVar(DatPath & "baneos.dat", "BANEO" & num, "FECHA", Baneos(num).FechaLiberacion)
        Call WriteVar(DatPath & "baneos.dat", "BANEO" & num, "BANEADOR", Baneos(num).Baneador)
        Call WriteVar(DatPath & "baneos.dat", "BANEO" & num, "CAUSA", Baneos(num).Causa)
    Next
    Exit Sub
SaveBans_Err:
    Call TraceError(Err.Number, Err.Description, "Admin.SaveBans", Erl)
End Sub

Sub SaveBan(num As Integer)
    On Error GoTo SaveBan_Err
    Call WriteVar(DatPath & "baneos.dat", "INIT", "NumeroBans", Baneos.count)
    Call WriteVar(DatPath & "baneos.dat", "BANEO" & num, "USER", Baneos(num).name)
    Call WriteVar(DatPath & "baneos.dat", "BANEO" & num, "FECHA", Baneos(num).FechaLiberacion)
    Call WriteVar(DatPath & "baneos.dat", "BANEO" & num, "BANEADOR", Baneos(num).Baneador)
    Call WriteVar(DatPath & "baneos.dat", "BANEO" & num, "CAUSA", Baneos(num).Causa)
    Call SaveBanDatabase(Baneos(num).name, Baneos(num).Causa, Baneos(num).Baneador)
    Exit Sub
SaveBan_Err:
    Call TraceError(Err.Number, Err.Description, "Argentum20Server.Admin.SaveBan", Erl)
End Sub

Sub LoadBans()
    On Error GoTo LoadBans_Err
    Dim BaneosTemporales As Integer
    Dim tBan             As tBaneo, i As Integer
    If Not FileExist(DatPath & "baneos.dat", vbNormal) Then Exit Sub
    BaneosTemporales = val(GetVar(DatPath & "baneos.dat", "INIT", "NumeroBans"))
    If BaneosTemporales > 0 Then
        For i = 1 To BaneosTemporales
            Set tBan = New tBaneo
            With tBan
                .name = GetVar(DatPath & "baneos.dat", "BANEO" & i, "USER")
                .FechaLiberacion = GetVar(DatPath & "baneos.dat", "BANEO" & i, "FECHA")
                .Causa = GetVar(DatPath & "baneos.dat", "BANEO" & i, "CAUSA")
                .Baneador = GetVar(DatPath & "baneos.dat", "BANEO" & i, "BANEADOR")
                Call Baneos.Add(tBan)
            End With
        Next
    End If
    Exit Sub
LoadBans_Err:
    Call TraceError(Err.Number, Err.Description, "Argentum20Server.Admin.LoadBans", Erl)
End Sub

Public Function CompararUserPrivilegios(ByVal Personaje_1 As Integer, ByVal Personaje_2 As Integer) As Integer
    CompararUserPrivilegios = CompararPrivilegios(UserList(Personaje_1).flags.Privilegios, UserList(Personaje_2).flags.Privilegios)
End Function

Public Function CompararPrivilegiosUser(ByVal Personaje_1 As Integer, ByVal Personaje_2 As Integer) As Integer
    On Error GoTo CompararPrivilegiosUser_Err
    CompararPrivilegiosUser = CompararPrivilegios(UserList(Personaje_1).flags.Privilegios, UserList(Personaje_2).flags.Privilegios)
    Exit Function
CompararPrivilegiosUser_Err:
    Call TraceError(Err.Number, Err.Description, "Admin.CompararPrivilegiosUser", Erl)
End Function

Public Function CompararPrivilegios(ByVal Izquierda As e_PlayerType, ByVal Derecha As e_PlayerType) As Integer
    '**************************************************************************************************************************
    'Author: Jopi
    'Last Modification: 05/07/2020
    '   Funcion encargada de comparar los privilegios entre 2 Game Masters.
    '   Funciona de la misma forma que el operador spaceship de PHP.
    '       - Si los privilegios de el de la izquierda son MAYORES que el de la derecha, devuelve 1
    '       - Si los privilegios de el de la izquierda son IGUALES que el de la derecha, devuelve 0
    '       - Si los privilegios de el de la izquierda son MENORES que el de la derecha, devuelve -1
    '**************************************************************************************************************************
    On Error GoTo CompararPrivilegios_Err
    Dim PrivilegiosGM As e_PlayerType
    ' ROLEMASTER FUERA DE LA MASCARA (plan 31.001, ola 5).
    ' Estaba adentro y alteraba la jerarquia por accidente: los valores de
    ' e_PlayerType son bits (RoleMaster = &H2) y esta funcion compara los
    ' numeros enteros resultantes, asi que un Consejero con RM (4 Or 2 = 6) le
    ' ganaba a un Consejero sin RM (4). O sea que el flag de rol -que no es un
    ' escalon de autoridad, es un rol de evento- desempataba a dos GMs del mismo
    ' rango. Sacarlo deja la comparacion sobre lo unico que si es jerarquia:
    ' Consejero < SemiDios < Dios < Admin.
    PrivilegiosGM = e_PlayerType.Admin Or e_PlayerType.Dios Or e_PlayerType.SemiDios Or e_PlayerType.Consejero
    ' Obtenemos el rango de los 2 personajes.
    Izquierda = (Izquierda And PrivilegiosGM)
    Derecha = (Derecha And PrivilegiosGM)
    Select Case Izquierda
        Case Is > Derecha
            CompararPrivilegios = 1
        Case Is = Derecha
            CompararPrivilegios = 0
        Case Is < Derecha
            CompararPrivilegios = -1
    End Select
    Exit Function
CompararPrivilegios_Err:
    Call TraceError(Err.Number, Err.Description, "Admin.CompararPrivilegios", Erl)
End Function

Public Function CanPrivilegesSeeAdminInvisible(ByVal ViewerPrivileges As e_PlayerType, _
                                                ByVal TargetPrivileges As e_PlayerType, _
                                                ByVal TargetAdminInvisible As Boolean) As Boolean
    On Error GoTo CanPrivilegesSeeAdminInvisible_Err
    If Not TargetAdminInvisible Then
        CanPrivilegesSeeAdminInvisible = True
        Exit Function
    End If
    Dim gmPrivileges As e_PlayerType
    gmPrivileges = e_PlayerType.Admin Or e_PlayerType.Dios Or e_PlayerType.SemiDios Or e_PlayerType.Consejero Or e_PlayerType.RoleMaster
    If (ViewerPrivileges And gmPrivileges) = 0 Then Exit Function
    CanPrivilegesSeeAdminInvisible = CompararPrivilegios(ViewerPrivileges, TargetPrivileges) >= 0
    Exit Function
CanPrivilegesSeeAdminInvisible_Err:
    Call TraceError(Err.Number, Err.Description, "Admin.CanPrivilegesSeeAdminInvisible", Erl)
End Function

Public Function CanUserSeeAdminInvisible(ByVal ViewerIndex As Integer, ByVal TargetIndex As Integer) As Boolean
    On Error GoTo CanUserSeeAdminInvisible_Err
    CanUserSeeAdminInvisible = CanPrivilegesSeeAdminInvisible(UserList(ViewerIndex).flags.Privilegios, _
            UserList(TargetIndex).flags.Privilegios, UserList(TargetIndex).flags.AdminInvisible = 1)
    Exit Function
CanUserSeeAdminInvisible_Err:
    Call TraceError(Err.Number, Err.Description, "Admin.CanUserSeeAdminInvisible", Erl)
End Function
