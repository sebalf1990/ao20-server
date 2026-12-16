Attribute VB_Name = "ModLobby"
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
Const WaitingForPlayersTime = 300000 '5 minutes
Private Const DEFAULT_EVENT_NAME As String = "Evento"

Public Type PlayerInLobby
    SummonedFrom As t_WorldPos
    IsSummoned As Boolean
    User As t_UserReference
    UserId As Long
    Connected As Boolean
    ReturnOnReconnect As Boolean
    team As Integer
End Type

Public Enum e_LobbyState
    UnInitilized
    Initialized
    AcceptingPlayers
    InProgress
    Completed
    Closed
End Enum

Public Enum e_TeamTypes
    ePremade
    eRandom
End Enum

Public Enum e_SortType
    eFixedTeamSize
    eFixedTeamCount
End Enum

Public Type t_NewScenearioSettings
    MinLevel As Byte
    MaxLevel As Byte
    MinPlayers As Byte
    MaxPlayers As Byte
    TeamSize As Byte
    InscriptionFee As Long
    ScenearioType As Byte
    TeamType As Byte
    RoundNumber As Byte
    Description As String
    Password As String
End Type

Type t_Lobby
    MinLevel As Byte
    MaxLevel As Byte
    MaxPlayers As Integer
    MinPlayers As Integer
    Players() As PlayerInLobby
    SummonCoordinates As t_WorldPos
    RegisteredPlayers As Integer
    ClassFilter As Integer 'check for e_Class or <= 0 for no filter
    State As e_LobbyState
    SummonAfterInscription As Boolean
    Scenario As IBaseScenario
    TeamSize As Integer
    IsPublic As Boolean
    TeamType As e_TeamTypes
    SortType As e_SortType
    TeamSortDone As Boolean
    NextTeamId As Integer
    InscriptionPrice As Long
    AvailableInscriptionMoney As Long
    Canceled As Boolean
    Description As String
    Password As String
    IsGlobal As Boolean
    MapOpenTime As Long
    BroadOpenEvent As t_Timer
    RoundCount As Byte ' Cantidad de rondas que tendrá el lobby/evento
    ScenearioType As Byte ' e_EventType this lobby was created for (ActiveEventType derives from it)
    PrizesPaid As Boolean ' True once any prize gold left the pool (see GiveGoldToPlayer / ForceReset)
End Type

Public Type t_response
    Success As Boolean
    Message As Integer
End Type

Public Enum e_EventType
    Generic = 0
    CaptureTheFlag = 1
    NpcHunt = 2
    DeathMatch = 3
    NavalBattle = 4
End Enum

Public Enum e_LobbyCommandId
    eSetSpawnPos
    eSetMaxLevel
    eSetMinLevel
    eSetClassLimit
    eRegisterPlayer
    eSummonSinglePlayer
    eSummonAll
    eReturnSinglePlayer
    eReturnAllSummoned
    eOpenLobby
    eStartEvent
    eEndEvent
    eCancelEvent
    eListPlayers
    eKickPlayer
    eForceReset
    eSetTeamSize
    eAddPlayer
    eSetInscriptionPrice
End Enum

Public GlobalLobbyIndex         As Integer
' Plan 05.002 wave 3 (class C). The public scalar CurrentActiveEventType is gone: it had 3
' writers and 3 readers, was written BEFORE validating and never reset on finish, so it
' went stale (CTF stomp, ghost lobby, /PARTICIPAR misrouted). The active public event
' type is now DERIVED from the live structures (see ActiveEventType).
Public Const NO_ACTIVE_EVENT As Integer = -1
' Merge oficial E5-9 (rescued from 3cdfc73a): event setup limits and the "no requester" index (automatic events).
Public Const MAX_EVENT_PLAYERS As Integer = 48
Public Const MAX_EVENT_LEVEL   As Integer = 47
Public Const EVENT_NO_USER     As Integer = 0
Const LobbyCount = 200
Public LobbyList(0 To LobbyCount) As t_Lobby
Private AvailableLobby            As t_IndexHeap
Private ActiveLobby               As t_IndexHeap
' B3 (plan 2026-11-24): set when the server starts closing (CancelarEventoActivoPorApagado). From then on
' no new public event is created (the fee would be charged after the save) and offline refunds are
' written synchronously. Cleared only if the close is aborted (ReabrirEventosTrasCierreFallido).
Private m_Cerrando                As Boolean

Public Sub InitializeLobbyList()
    ReDim AvailableLobby.IndexInfo(0 To LobbyCount) As Integer
    ReDim ActiveLobby.IndexInfo(0 To LobbyCount) As Integer
    For i = 0 To LobbyCount
        AvailableLobby.IndexInfo(i) = LobbyCount - i
    Next i
    AvailableLobby.currentIndex = LobbyCount
    ActiveLobby.currentIndex = -1
    GlobalLobbyIndex = -1
End Sub

Public Sub ReleaseLobby(ByVal LobbyIndex As Integer)
    Dim i                As Integer
    Dim FoundActiveLobby As Boolean
    For i = 0 To ActiveLobby.currentIndex
        If ActiveLobby.IndexInfo(i) = LobbyIndex Then
            ActiveLobby.IndexInfo(i) = ActiveLobby.IndexInfo(ActiveLobby.currentIndex)
            ActiveLobby.currentIndex = ActiveLobby.currentIndex - 1
            FoundActiveLobby = True
            Exit For
        End If
    Next i
    If Not FoundActiveLobby Then
        LogError ("Trying to release a lobby twice")
        Exit Sub
    End If
    AvailableLobby.currentIndex = AvailableLobby.currentIndex + 1
    AvailableLobby.IndexInfo(AvailableLobby.currentIndex) = LobbyIndex
    If GlobalLobbyIndex = LobbyIndex Then
        GlobalLobbyIndex = -1
    End If
    Call LogLobbyPool("release", LobbyIndex)
    ' Automatic events calendar: closes the row of the event it opened (single exit of every way an event ends).
    Call CalendarioEventos_LobbyLiberado(LobbyIndex)
End Sub

Public Function LobbiesDisponibles() As Integer
    ' Plan 05.002 ola 1: el pool era inobservable (AvailableLobby es Private y no se
    ' logueaba), asi que "el pool vuelve al mismo tamano" no se podia verificar. Todas las
    ' olas siguientes lo necesitan para demostrar que no filtran slots.
    LobbiesDisponibles = AvailableLobby.currentIndex + 1
End Function

Public Function LobbiesEnUso() As Integer
    LobbiesEnUso = ActiveLobby.currentIndex + 1
End Function

Private Sub LogLobbyPool(ByVal accion As String, ByVal LobbyIndex As Integer)
    On Error Resume Next
    Call LogInfoServidor("[LobbyPool] " & accion & " idx=" & LobbyIndex & " libres=" & LobbiesDisponibles() & "/" & (LobbyCount + 1) & " activos=" & LobbiesEnUso())
End Sub

Public Function GetAvailableLobby() As Integer
    If AvailableLobby.currentIndex < 0 Then
        GetAvailableLobby = -1
        Exit Function
    End If
    GetAvailableLobby = AvailableLobby.IndexInfo(AvailableLobby.currentIndex)
    AvailableLobby.currentIndex = AvailableLobby.currentIndex - 1
    ActiveLobby.currentIndex = ActiveLobby.currentIndex + 1
    ActiveLobby.IndexInfo(ActiveLobby.currentIndex) = GetAvailableLobby
    Call LogLobbyPool("reserve", GetAvailableLobby)
End Function

Public Sub InitializeLobby(ByRef instance As t_Lobby)
    instance.MinLevel = 1
    instance.MaxLevel = 47
    instance.MaxPlayers = 100
    instance.MinPlayers = 1
    instance.SummonAfterInscription = True
    instance.RegisteredPlayers = 0
    instance.State = Initialized
    instance.SummonCoordinates.Map = -1
    instance.TeamSize = -1
    instance.TeamType = eRandom
    ' Plan 05.002 wave 5: without this SortType was inherited from the previous occupant of the
    ' slot (a plain lobby could start with the eFixedTeamCount a Naval Boarding left behind).
    instance.SortType = eFixedTeamSize
    ' The slot is recycled: do not let it report the previous event's type or prize state.
    instance.ScenearioType = 0
    instance.PrizesPaid = False
    instance.TeamSortDone = False
    instance.NextTeamId = 1
    instance.AvailableInscriptionMoney = 0
    instance.InscriptionPrice = 0
    instance.Canceled = False
    instance.Password = ""
    instance.Description = ""
    instance.MapOpenTime = 0
    instance.IsGlobal = False
End Sub

Public Sub SetupLobby(ByRef instance As t_Lobby, ByRef LobbySettings As t_NewScenearioSettings)
    instance.MinLevel = LobbySettings.MinLevel
    instance.MaxLevel = LobbySettings.MaxLevel
    instance.MinPlayers = LobbySettings.MinPlayers
    Call SetMaxPlayers(instance, LobbySettings.MaxPlayers)
    instance.TeamSize = LobbySettings.TeamSize
    instance.TeamType = LobbySettings.TeamType
    instance.Description = LobbySettings.Description
    instance.Password = LobbySettings.Password
    instance.InscriptionPrice = LobbySettings.InscriptionFee
    instance.RoundCount = LobbySettings.RoundNumber
    ' The lobby remembers its event type so ActiveEventType can derive it instead of
    ' relying on a global scalar that got out of sync.
    instance.ScenearioType = LobbySettings.ScenearioType
End Sub

Public Sub SetSummonCoordinates(ByRef instance As t_Lobby, ByVal Map As Integer, ByVal PosX As Integer, ByVal PosY As Integer)
    instance.SummonCoordinates.Map = Map
    instance.SummonCoordinates.x = PosX
    instance.SummonCoordinates.y = PosY
End Sub

Public Sub SetMaxPlayers(ByRef instance As t_Lobby, ByVal playerCount As Integer)
    instance.MaxPlayers = playerCount
    ReDim instance.Players(0 To playerCount - 1)
End Sub

Public Sub SetMinPlayers(ByRef instance As t_Lobby, ByVal playerCount As Integer)
    instance.MinPlayers = playerCount
End Sub

Public Sub SetMinLevel(ByRef instance As t_Lobby, ByVal level As Byte)
    instance.MinLevel = level
End Sub

Public Sub SetMaxLevel(ByRef instance As t_Lobby, ByVal level As Byte)
    instance.MaxLevel = level
End Sub

Public Sub SetClassFilter(ByRef instance As t_Lobby, ByVal Class As Integer)
    instance.ClassFilter = Class
End Sub

Public Sub UpdateLobbyState(ByRef instance As t_Lobby, ByVal NewState As e_LobbyState)
    If Not instance.Scenario Is Nothing Then
        Call instance.Scenario.UpdateLobbyState(instance.State, NewState)
    End If
    instance.State = NewState
End Sub

Private Sub ClearUserSocket(ByRef instance As t_Lobby, ByVal Index As Integer)
    Dim i As Integer
    For i = Index To instance.RegisteredPlayers - 2
        instance.Players(i) = instance.Players(i + 1)
    Next i
    instance.Players(i).Connected = False
    instance.Players(i).IsSummoned = False
    instance.Players(i).ReturnOnReconnect = False
    instance.Players(i).team = -1
    ' Plan 27.001 (05.002 wave 5/7): the slot is REUSED. Without clearing the origin, the guard in
    ' SummonPlayer (`.SummonedFrom.Map = 0`) is false for the next occupant and ReturnPlayer sends
    ' him back to the previous player's spot.
    instance.Players(i).SummonedFrom.Map = 0
    instance.Players(i).SummonedFrom.x = 0
    instance.Players(i).SummonedFrom.y = 0
    Call ClearUserRef(instance.Players(i).User)
    instance.Players(i).UserId = 0
    instance.RegisteredPlayers = instance.RegisteredPlayers - 1
End Sub

Public Function CanPlayerJoin(ByRef instance As t_Lobby, ByVal UserIndex As Integer) As t_response
    On Error GoTo CanPlayerJoin_Err
    With UserList(UserIndex)
        If .Stats.ELV < instance.MinLevel Or .Stats.ELV > instance.MaxLevel Then
            CanPlayerJoin.Success = False
            CanPlayerJoin.Message = ForbiddenLevelMessage
            Exit Function
        End If
        If instance.RegisteredPlayers >= instance.MaxPlayers Then
            CanPlayerJoin.Success = False
            CanPlayerJoin.Message = LobbyIsFullMessage
            Exit Function
        End If
        If instance.ClassFilter > 0 And .clase <> instance.ClassFilter Then
            CanPlayerJoin.Success = False
            CanPlayerJoin.Message = ForbiddenClassMessage
            Exit Function
        End If
        If .flags.Muerto = 1 Then
            CanPlayerJoin.Success = False
            CanPlayerJoin.Message = MsgCantJoinEventDeath
            Exit Function
        End If
        If .flags.EnReto Then
            CanPlayerJoin.Success = False
            CanPlayerJoin.Message = MsgCantJoinWhileAnotherEvent
            Exit Function
        End If
        If .flags.EnConsulta Then
            CanPlayerJoin.Success = False
            CanPlayerJoin.Message = MsgCantJoinWhileAnotherEvent
            Exit Function
        End If
        If .pos.Map = 0 Or .pos.x = 0 Or .pos.y = 0 Then
            CanPlayerJoin.Success = False
            CanPlayerJoin.Message = MsgCantJoinWhileAnotherEvent
            Exit Function
        End If
        If .flags.EnTorneo Then
            CanPlayerJoin.Success = False
            CanPlayerJoin.Message = MsgCantJoinWhileAnotherEvent
            Exit Function
        End If
        If .Stats.GLD < instance.InscriptionPrice Then
            CanPlayerJoin.Success = False
            CanPlayerJoin.Message = MsgNotEnouthMoneyToParticipate
            Exit Function
        End If
        If MapData(.pos.x, .pos.y, .pos.Map).trigger = CARCEL Then
            CanPlayerJoin.Success = False
            CanPlayerJoin.Message = MsgYouAreInJail
            Exit Function
        End If
        If Not instance.Scenario Is Nothing Then
            CanPlayerJoin.Message = instance.Scenario.ValidateUser(UserIndex)
            If CanPlayerJoin.Message > 0 Then
                CanPlayerJoin.Success = False
                Exit Function
            End If
        End If
        Dim i As Integer
        For i = 0 To instance.RegisteredPlayers - 1
            If instance.Players(i).UserId = .Id Then
                CanPlayerJoin.Success = False
                CanPlayerJoin.Message = AlreadyRegisteredMessage
                Exit Function
            End If
        Next i
        CanPlayerJoin.Success = True
        CanPlayerJoin.Message = 0
    End With
    Exit Function
CanPlayerJoin_Err:
    Call TraceError(Err.Number, Err.Description, "ModLobby.CanPlayerJoin", Erl)
End Function

Public Function AddPlayer(ByRef instance As t_Lobby, ByVal UserIndex As Integer, Optional team As Integer = 0) As t_response
    On Error GoTo AddPlayer_Err
    With UserList(UserIndex)
        AddPlayer = CanPlayerJoin(instance, UserIndex)
        If Not AddPlayer.Success Then
            Exit Function
        End If
        If instance.InscriptionPrice > 0 Then
            If Not RemoveGold(UserIndex, instance.InscriptionPrice) Then
                AddPlayer.Success = False
                AddPlayer.Message = MsgNotEnouthMoneyToParticipate
                Exit Function
            Else
                instance.AvailableInscriptionMoney = instance.AvailableInscriptionMoney + instance.InscriptionPrice
                ' B3: one audit line per paid inscription. The lobby lives only in RAM, so after a crash
                ' this line is the only evidence for a manual refund (UserId is stable, slots are not).
                Call LogAudit("EVENTO_INSCRIPCION", "UserId=" & .Id & " fee=" & instance.InscriptionPrice & " type=" & instance.ScenearioType & " lobbyOpenedAt=" & instance.MapOpenTime & " pot=" & instance.AvailableInscriptionMoney)
            End If
        End If
        Dim playerPos As Integer: playerPos = instance.RegisteredPlayers
        Call SetUserRef(instance.Players(playerPos).User, UserIndex)
        instance.Players(playerPos).UserId = UserList(UserIndex).Id
        instance.Players(playerPos).IsSummoned = False
        instance.Players(playerPos).Connected = True
        UserList(UserIndex).flags.CurrentTeam = team
        instance.Players(playerPos).ReturnOnReconnect = False
        instance.Players(playerPos).team = team
        instance.RegisteredPlayers = instance.RegisteredPlayers + 1
        AddPlayer.Message = JoinSuccessMessage
        AddPlayer.Success = True
        If Not instance.Scenario Is Nothing Then
            Call instance.Scenario.SendRules(UserIndex)
        End If
        If instance.SummonAfterInscription Then
            Call SummonPlayer(instance, playerPos)
        End If
    End With
    Exit Function
AddPlayer_Err:
    Call TraceError(Err.Number, Err.Description, "ModLobby.AddPlayer", Erl)
End Function

Public Function AddPlayerOrGroup(ByRef instance As t_Lobby, ByVal UserIndex As Integer, ByVal Password As String) As t_response
    On Error GoTo AddPlayerOrGroup_Err
    With UserList(UserIndex)
        If Password <> instance.Password Then
            AddPlayerOrGroup.Message = MsgInvalidPassword
            AddPlayerOrGroup.Success = False
            Exit Function
        End If
        If instance.TeamSize > 1 And instance.TeamType = ePremade Then
            If Not .Grupo.EnGrupo Then
                AddPlayerOrGroup.Message = MsgTeamRequiredToJoin
                AddPlayerOrGroup.Success = False
                Exit Function
            End If
            If Not .Grupo.Lider.ArrayIndex = UserIndex Then
                AddPlayerOrGroup.Message = MsgOnlyLeaderCanJoin
                AddPlayerOrGroup.Success = False
                Exit Function
            End If
            If .Grupo.CantidadMiembros <> instance.TeamSize Then
                AddPlayerOrGroup.Message = MsgNotEnoughPlayersInGroup
                AddPlayerOrGroup.Success = False
                Exit Function
            End If
            Dim i As Integer
            For i = 1 To UBound(.Grupo.Miembros)
                If IsValidUserRef(.Grupo.Miembros(i)) Then
                    AddPlayerOrGroup = CanPlayerJoin(instance, .Grupo.Miembros(i).ArrayIndex)
                    If Not AddPlayerOrGroup.Success Then
                        Call WriteLocaleMsg(UserIndex, MSG_NO_TEAM_MEMBER_CANNOT_PARTICIPATE_REASON, e_TextChannel.TEXTCHANNEL_EVENT, e_FontTypeNames.FONTTYPE_New_Verde_Oscuro, UserList(.Grupo.Miembros(i).ArrayIndex).name) 'Msg1604= ¬1: no puede participar, motivo: 'ver ReyarB
                        Call WriteLocaleMsg(UserIndex, AddPlayerOrGroup.Message, e_TextChannel.TEXTCHANNEL_EVENT, e_FontTypeNames.FONTTYPE_New_Eventos)
                        Exit Function
                    End If
                End If
            Next i
            For i = 1 To UBound(.Grupo.Miembros)
                If IsValidUserRef(.Grupo.Miembros(i)) Then
                    AddPlayerOrGroup = AddPlayer(instance, .Grupo.Miembros(i).ArrayIndex, instance.NextTeamId)
                End If
            Next i
            instance.NextTeamId = instance.NextTeamId + 1
        Else
            AddPlayerOrGroup = CanPlayerJoin(instance, UserIndex)
            If Not AddPlayerOrGroup.Success Then
                Exit Function
            End If
            AddPlayerOrGroup = AddPlayer(instance, UserIndex)
        End If
    End With
    Exit Function
AddPlayerOrGroup_Err:
    Call TraceError(Err.Number, Err.Description, "ModLobby.AddPlayerOrGroup", Erl)
End Function

Public Sub SummonPlayer(ByRef instance As t_Lobby, ByVal User As Integer)
    On Error GoTo SummonPlayer_Err
    Dim UserIndex As Integer
    With instance.Players(User)
        If Not IsValidUserRef(.User) Then
            Call LogUserRefError(.User, "SummonPlayer")
            Exit Sub
        End If
        If Not .IsSummoned And .SummonedFrom.Map = 0 Then
            .SummonedFrom = UserList(.User.ArrayIndex).pos
        End If
        ' Plan 27.001 (05.002 wave 7): ReturnPlayer clears CurrentTeam but SummonPlayer did not
        ' restore it, so /lobby returnplayer + summonsingleplayer put the player back into the event
        ' with team 0 (outside the CTF respawn queue, flag never dropped on death, friendly fire
        ' reaching him). RegisterReconnectedUserOnLobby already did this by hand. Compared
        ' explicitly: .team is Integer (-1 after ClearUserSocket) and flags.CurrentTeam is Byte.
        If .team > 0 And .team < 256 Then
            UserList(.User.ArrayIndex).flags.CurrentTeam = CByte(.team)
        Else
            UserList(.User.ArrayIndex).flags.CurrentTeam = 0
        End If
        If Not instance.Scenario Is Nothing Then
            Call instance.Scenario.WillSummonPlayer(.User.ArrayIndex)
        End If
        Call WarpToLegalPos(.User.ArrayIndex, instance.SummonCoordinates.Map, instance.SummonCoordinates.x, instance.SummonCoordinates.y, True, True)
        .IsSummoned = True
    End With
    Exit Sub
SummonPlayer_Err:
    Call TraceError(Err.Number, Err.Description, "ModLobby.SummonPlayer_Err", Erl)
End Sub

Public Sub SummonAll(ByRef instance As t_Lobby)
    On Error GoTo ReturnAllPlayer_Err
    Dim i As Integer
    For i = 0 To instance.RegisteredPlayers - 1
        Call SummonPlayer(instance, i)
    Next i
    Exit Sub
ReturnAllPlayer_Err:
    Call TraceError(Err.Number, Err.Description, "ModLobby.SummonAll", Erl)
End Sub

Public Sub ReturnPlayer(ByRef instance As t_Lobby, ByVal User As Integer)
    On Error GoTo ReturnPlayer_Err
    With instance.Players(User)
        If Not IsValidUserRef(.User) Then
            Call LogUserRefError(.User, "ReturnPlayer")
            Exit Sub
        End If
        ' Plan 27.001 (05.002 wave 7): the Exit Sub below used to hide the team cleanup. If
        ' SummonPlayer failed midway the player kept the CurrentTeam AddPlayer wrote and no lobby
        ' close cleared it (CanHelpUser then refuses to let him help anyone until he logs out).
        ' The team is player state, not warp state.
        ' CTF: a carrier must drop the flag while CurrentTeam is still set (TirarBanderaDe exits
        ' early with team 0) and leave jugando_captura clean.
        If Not instance.Scenario Is Nothing Then
            If TypeOf instance.Scenario Is ScenarioCaptureTheFlag Then
                Dim ctf As ScenarioCaptureTheFlag
                Set ctf = instance.Scenario
                Call ctf.OnPlayerRemoved(.User.ArrayIndex)
            End If
        End If
        UserList(.User.ArrayIndex).flags.CurrentTeam = 0
        If Not .IsSummoned Then
            Exit Sub
        End If
        Call WarpToLegalPos(.User.ArrayIndex, .SummonedFrom.Map, .SummonedFrom.x, .SummonedFrom.y, True, True)
        .IsSummoned = False
    End With
    Exit Sub
ReturnPlayer_Err:
    Call TraceError(Err.Number, Err.Description, "ModLobby.ReturnPlayer return user:" & User, Erl)
End Sub

Public Sub ReturnAllPlayers(ByRef instance As t_Lobby)
    On Error GoTo ReturnAllPlayer_Err
    Dim i As Integer
    For i = 0 To instance.RegisteredPlayers - 1
        Call ReturnPlayer(instance, i)
    Next i
    Exit Sub
ReturnAllPlayer_Err:
    Call TraceError(Err.Number, Err.Description, "ModLobby.ReturnAllPlayer", Erl)
End Sub

Public Sub CancelLobby(ByRef instance As t_Lobby)
    On Error GoTo CancelLobby_Err
    instance.Canceled = True
    If instance.InscriptionPrice > 0 Then
        Dim i As Integer
        For i = 0 To instance.RegisteredPlayers - 1
            ' Refunds disconnected players too (see GiveGoldToPlayer).
            Call RefundPlayer(instance, i)
        Next i
    End If
    Call ReturnAllPlayers(instance)
    Call UpdateLobbyState(instance, Closed)
    instance.RegisteredPlayers = 0
    Exit Sub
CancelLobby_Err:
    Call TraceError(Err.Number, Err.Description, "ModLobby.CancelLobby", Erl)
End Sub

Public Function GiveGoldToPlayer(ByRef instance As t_Lobby, ByVal UserSlotIndex As Integer, ByVal amount As Long) As Boolean
    ' Prize payout door. Plan 05.002 wave 5 (decision W3): paying a prize marks the lobby as
    ' PrizesPaid, which is the signal ForceReset uses to decide whether to refund. The refunds
    ' go through RefundPlayer -> PayOutGold directly and do NOT set the flag.
    Dim Paid As Boolean
    Paid = PayOutGold(instance, UserSlotIndex, amount)
    If Paid Then instance.PrizesPaid = True
    GiveGoldToPlayer = Paid
End Function

Private Function PayOutGold(ByRef instance As t_Lobby, ByVal UserSlotIndex As Integer, ByVal amount As Long) As Boolean
    ' Plan 05.002 wave 2 (class A). This is the ONLY door through which gold leaves an event:
    ' the cancel refund and the prize payout of all scenarios use it. It used to pay only if
    ' the user reference was still alive, so a disconnected player silently lost both the
    ' inscription and the prize. Now, if offline, the gold is credited in the database by
    ' UserId, which is a stable identity (the UserList slot is recycled between players).
    On Error GoTo GiveMoneyToPlayer_Err
    If amount <= 0 Then Exit Function
    If amount > instance.AvailableInscriptionMoney Then
        Call LogError("Instance is trying to give gold to " & instance.Players(UserSlotIndex).UserId & " but there is not enought gold collected")
        Exit Function
    End If
    If IsValidUserRef(instance.Players(UserSlotIndex).User) Then
        Call VigiaFuente(instance.Players(UserSlotIndex).User.ArrayIndex, "evento")  ' E2 vigia (modVigia)
        Call AddGold(instance.Players(UserSlotIndex).User.ArrayIndex, amount)
        instance.AvailableInscriptionMoney = instance.AvailableInscriptionMoney - amount
        PayOutGold = True
    ElseIf instance.Players(UserSlotIndex).UserId > 0 Then
        ' Offline: written to the database. Safe precisely because the user is NOT logged in;
        ' if they were, the logout save would overwrite the value with the in-memory one.
        If AcreditarOroOffline(instance.Players(UserSlotIndex).UserId, amount) Then
            instance.AvailableInscriptionMoney = instance.AvailableInscriptionMoney - amount
            Call LogInfoServidor("[Evento] Oro acreditado offline: user_id=" & instance.Players(UserSlotIndex).UserId & " monto=" & amount)
            PayOutGold = True
        End If
    End If
    Exit Function
GiveMoneyToPlayer_Err:
    Call TraceError(Err.Number, Err.Description, "ModLobby.GiveGoldToPlayer", Erl)
End Function

Private Function AcreditarOroOffline(ByVal UserId As Long, ByVal amount As Long) As Boolean
    ' Offline credit by UserId. Execute is synchronous, so the write is complete when it returns.
    ' The credit is relative (gold + amount): if the character has a pending save batch it is appended to it,
    ' so it runs after the batch instead of being overwritten by it.
    On Error GoTo AcreditarOroOffline_Err
    AcreditarOroOffline = ExecuteForCharacter(UserId, "UPDATE user SET gold = gold + ? WHERE id = ?;", amount, UserId)
    Exit Function
AcreditarOroOffline_Err:
    Call TraceError(Err.Number, Err.Description, "ModLobby.AcreditarOroOffline", Erl)
End Function

Public Sub RefundPlayer(ByRef instance As t_Lobby, ByVal UserSlotIndex As Integer)
    ' Plan 05.002 wave 2: refund the inscription of ONE slot. Every exit path that must refund
    ' goes through here, so it is not reimplemented in each flow.
    On Error GoTo RefundPlayer_Err
    If instance.InscriptionPrice <= 0 Then Exit Sub
    Call PayOutGold(instance, UserSlotIndex, instance.InscriptionPrice)
    Exit Sub
RefundPlayer_Err:
    Call TraceError(Err.Number, Err.Description, "ModLobby.RefundPlayer", Erl)
End Sub

Public Sub RemovePlayerFromEvent(ByRef instance As t_Lobby, ByVal UserSlotIndex As Integer, ByVal Refund As Boolean)
    ' Plan 05.002 wave 2 (class A): the exit of ONE player from an event, in a single place.
    ' NOTE: ClearUserSocket compacts the array and decrements RegisteredPlayers, so whoever
    ' iterates over several slots must do it BACKWARDS.
    On Error GoTo RemovePlayerFromEvent_Err
    If Refund Then Call RefundPlayer(instance, UserSlotIndex)
    Call ReturnPlayer(instance, UserSlotIndex)
    Call ClearUserSocket(instance, UserSlotIndex)
    Exit Sub
RemovePlayerFromEvent_Err:
    Call TraceError(Err.Number, Err.Description, "ModLobby.RemovePlayerFromEvent", Erl)
End Sub

Public Sub ListPlayers(ByRef instance As t_Lobby, ByVal UserIndex As Integer)
    On Error GoTo ListPlayers_Err
    Dim i As Integer
    For i = 0 To instance.RegisteredPlayers - 1
        If instance.Players(i).Connected And IsValidUserRef(instance.Players(i).User) Then
            Call WriteConsoleMsg(UserIndex, i & ") " & UserList(instance.Players(i).User.ArrayIndex).name, e_TextChannel.TEXTCHANNEL_EVENT, e_FontTypeNames.FONTTYPE_New_Eventos)
        Else
            Call WriteConsoleMsg(UserIndex, i & ") " & "Disconnected player.", e_TextChannel.TEXTCHANNEL_EVENT, e_FontTypeNames.FONTTYPE_New_Eventos)
        End If
    Next i
    Exit Sub
ListPlayers_Err:
    Call TraceError(Err.Number, Err.Description, "ModLobby.ListPlayers", Erl)
End Sub

Public Function OpenLobby(ByRef instance As t_Lobby, ByVal IsPublic As Boolean) As t_response
    On Error GoTo OpenLobby_Err
    Dim Ret           As t_response
    Dim RequiresSpawn As Boolean
    If Not instance.Scenario Is Nothing Then
        RequiresSpawn = instance.Scenario.RequiresSpawn
    End If
    ' Plan 05.002 wave 3: the guard was inverted. It rejected when a spawn point WAS set
    ' (/lobby setspawnpos made the lobby impossible to open). Reject only when the
    ' scenario requires a spawn and none was set.
    If RequiresSpawn And instance.SummonCoordinates.Map <= 0 Then
        Ret.Success = False
        Ret.Message = 400
        OpenLobby = Ret
        Exit Function
    End If
    instance.IsPublic = IsPublic
    Call UpdateLobbyState(instance, AcceptingPlayers)
    If IsPublic Then
        Dim EventName As String
        If Len(instance.Description) > 0 Then
            EventName = instance.Description
        ElseIf Not instance.Scenario Is Nothing Then
            EventName = instance.Scenario.GetScenarioName()
        Else
            EventName = DEFAULT_EVENT_NAME
        End If
        Call SendData(SendTarget.ToAll, 0, PrepareMessageLocaleMsg(MsgCreateEventRoom, EventName & "¬" & instance.MaxPlayers & "¬" & instance.MinLevel & "¬" & instance.MaxLevel _
                & "¬" & instance.InscriptionPrice, e_TextChannel.TEXTCHANNEL_EVENT, e_FontTypeNames.FONTTYPE_New_Eventos))
        If Not instance.Scenario Is Nothing Then
            Call instance.Scenario.BroadcastOpenScenario
        End If
        If instance.InscriptionPrice > 0 Then
            Call SendData(SendTarget.ToAll, 0, PrepareMessageLocaleMsg(MsgBoardcastInscriptionPrice, instance.InscriptionPrice, e_TextChannel.TEXTCHANNEL_EVENT, e_FontTypeNames.FONTTYPE_New_Eventos))
        End If
    End If
    Call SetTimer(instance.BroadOpenEvent, 30000)
    instance.MapOpenTime = GlobalFrameTime
    Ret.Message = 401
    Ret.Success = True
    OpenLobby = Ret
    Exit Function
OpenLobby_Err:
    Call TraceError(Err.Number, Err.Description, "ModLobby.OpenLobby", Erl)
End Function

Public Function WaitForPlayersTimeUp(ByRef instance As t_Lobby) As Boolean
    'global events waiting time is handled by game masters
    If instance.IsGlobal Then Exit Function
    WaitForPlayersTimeUp = TicksElapsed(instance.MapOpenTime, GlobalFrameTime) > WaitingForPlayersTime
End Function

Public Sub UpdateWaitingForPlayers(ByVal frametime As Long, ByRef instance As t_Lobby)
    Dim i As Integer
    If instance.IsPublic Then
        If UpdateTime(instance.BroadOpenEvent, frametime) Then
            If instance.IsGlobal Then
                Call BroadcastOpenLobby(instance)
            Else
                For i = 0 To instance.RegisteredPlayers - 1
                    If IsValidUserRef(instance.Players(i).User) Then
                        Dim Seconds As Long
                        Dim Minutes As Long
                        Seconds = (WaitingForPlayersTime - (TicksElapsed(instance.MapOpenTime, GlobalFrameTime))) / 1000
                        Minutes = Seconds / 60
                        Seconds = Seconds - (Minutes * 60)
                        Call SendData(SendTarget.ToIndex, instance.Players(i).User.ArrayIndex, PrepareMessageLocaleMsg(MSG_ESPERANDO_JUGADORES_PARTIDA_INICIARA_CUANDO_LLENE_SALA, GetTimeString(Minutes, Seconds), e_TextChannel.TEXTCHANNEL_EVENT, e_FontTypeNames.FONTTYPE_New_Eventos)) 'Msg1727=Esperando jugadores, La partida iniciara en ¬1 o cuando se llene la sala
                        Call SendData(SendTarget.ToIndex, instance.Players(i).User.ArrayIndex, PrepareMessageLocaleMsg(MSG_MOMENTO_HAY_REQUIERE_MINIMO_PUEDA_INICIAR, instance.RegisteredPlayers & "¬" & _
                                instance.MaxPlayers & "¬" & instance.MinPlayers, e_TextChannel.TEXTCHANNEL_EVENT, e_FontTypeNames.FONTTYPE_New_Eventos)) 'Msg1728=En este momento hay ¬1 / ¬2 y se requiere un minimo de ¬3 para que pueda iniciar
                    End If
                Next i
            End If
        End If
    End If
    If WaitForPlayersTimeUp(instance) Then
        If instance.RegisteredPlayers >= instance.MinPlayers Then
            Call StartLobby(instance, -1)
        Else
            For i = 0 To instance.RegisteredPlayers - 1
                If IsValidUserRef(instance.Players(i).User) Then
                    Call SendData(SendTarget.ToIndex, instance.Players(i).User.ArrayIndex, PrepareMessageLocaleMsg(MSG_EVENTO_CANCELADO_FALTA_JUGADORES, "", e_TextChannel.TEXTCHANNEL_EVENT, e_FontTypeNames.FONTTYPE_New_Eventos)) 'Msg1729=Evento cancelado por falta de jugadores
                End If
            Next i
            Call CancelLobby(instance)
        End If
    Else
        If instance.RegisteredPlayers >= instance.MaxPlayers Then
            Call SendData(sendTarget.ToAll, 0, PrepareMessageLocaleMsg(MSG_LOBBY_CUPOS_COMPLETOS, vbNullString, e_TextChannel.TEXTCHANNEL_EVENT, e_FontTypeNames.FONTTYPE_New_Eventos))
            Call StartLobby(instance, -1)
        End If
    End If
End Sub

Public Sub UpdateLobbiesWithoutScenario(ByVal frametime As Long)
    ' Plan 05.002 wave 5. The lobby tick lived INSIDE the scenarios: the only callers of
    ' UpdateWaitingForPlayers are the IBaseScenario_Update implementations. A Generic lobby has
    ' no scenario (CustomScenarios.PrepareNewEvent assigns none), so nobody advanced it: it was
    ' not cancelled after 5 minutes nor did it give its slot back, and since it stayed in
    ' AcceptingPlayers ActiveEventType() counted it as an active event and blocked every later
    ' public event until a GM ran /cancelarevento.
    ' Auto-start by capacity is NOT enabled: a Generic is a MANUAL event started by the GM with
    ' /lobby startevent. If it could start by itself it would move to InProgress, which this
    ' sweep does not tick, and the zombie would change state instead of dying.
    On Error GoTo UpdateLobbiesWithoutScenario_Err
    Dim i   As Integer
    Dim j   As Integer
    Dim idx As Integer
    ' BACKWARDS: ReleaseLobby compacts ActiveLobby by moving the last element into the hole.
    For i = ActiveLobby.currentIndex To 0 Step -1
        idx = ActiveLobby.IndexInfo(i)
        If idx >= 0 And idx <= UBound(LobbyList) Then
            If LobbyList(idx).Scenario Is Nothing Then
                If LobbyList(idx).State = e_LobbyState.AcceptingPlayers Then
                    ' UpdateWaitingForPlayers is NOT reused: it has TWO automatic starts and the
                    ' expiry one (RegisteredPlayers >= MinPlayers) would take the manual lobby to
                    ' InProgress, where this sweep does not look. Only what fits a manual event:
                    ' announce while waiting, and cancel if it expired without people.
                    If LobbyList(idx).IsPublic Then
                        If UpdateTime(LobbyList(idx).BroadOpenEvent, frametime) Then
                            Call BroadcastOpenLobby(LobbyList(idx))
                        End If
                    End If
                    If WaitForPlayersTimeUp(LobbyList(idx)) Then
                        ' Same notice the scenario path sends before cancelling (Msg1729).
                        For j = 0 To LobbyList(idx).RegisteredPlayers - 1
                            If IsValidUserRef(LobbyList(idx).Players(j).User) Then
                                Call SendData(SendTarget.ToIndex, LobbyList(idx).Players(j).User.ArrayIndex, PrepareMessageLocaleMsg(MSG_EVENTO_CANCELADO_FALTA_JUGADORES, "", e_TextChannel.TEXTCHANNEL_EVENT, e_FontTypeNames.FONTTYPE_New_Eventos)) 'Msg1729=Evento cancelado por falta de jugadores
                            End If
                        Next j
                        Call CancelLobby(LobbyList(idx))
                    End If
                ElseIf LobbyList(idx).State = e_LobbyState.InProgress Then
                    ' Watchdog: the GM started it with /lobby startevent and no scenario will
                    ' end it. If the last registered player left nobody can close it and the
                    ' slot would stay taken, blocking every public event.
                    If LobbyList(idx).RegisteredPlayers <= 0 Then
                        Call LogError("[Eventos] Lobby manual " & idx & " cerrado por watchdog: quedo en curso sin inscriptos.")
                        Call CancelLobby(LobbyList(idx))
                    End If
                ElseIf LobbyList(idx).State >= e_LobbyState.Closed Then
                    Call ReleaseLobby(idx)
                End If
            End If
        End If
    Next i
    Exit Sub
UpdateLobbiesWithoutScenario_Err:
    Call TraceError(Err.Number, Err.Description, "ModLobby.UpdateLobbiesWithoutScenario", Erl)
End Sub

Public Sub BroadcastOpenLobby(ByRef instance As t_Lobby)
    If Not instance.IsGlobal Then Exit Sub
    Dim EventName As String: EventName = "Evento"
    If Not instance.Scenario Is Nothing Then
        EventName = instance.Scenario.GetScenarioName()
    End If
    Call SendData(SendTarget.ToAll, 0, PrepareMessageLocaleMsg(MsgOpenEventBroadcast, EventName, e_TextChannel.TEXTCHANNEL_EVENT, e_FontTypeNames.FONTTYPE_New_Eventos))
    If instance.InscriptionPrice > 0 Then
        Call SendData(SendTarget.ToAll, 0, PrepareMessageLocaleMsg(MsgBoardcastInscriptionPrice, instance.InscriptionPrice, e_TextChannel.TEXTCHANNEL_EVENT, e_FontTypeNames.FONTTYPE_New_Eventos))
    End If
End Sub

Public Function PrizesAlreadyPaid(ByRef instance As t_Lobby) As Boolean
    ' Plan 05.002 wave 5 (decision W3): "did this event already reach the prize stage?".
    ' Two independent signals, either one is enough, so the answer errs on the side of NOT
    ' refunding (never pay the same pool twice):
    '  - PrizesPaid: set by GiveGoldToPlayer the moment any prize gold leaves the pool. It is
    '    the exact signal, and it survives a scenario that failed halfway through its payout
    '    while the lobby state was still InProgress.
    '  - State >= Completed: the scenarios flip to Completed in the same call chain that pays
    '    (DeathMatch and Hunt set it BEFORE GiveRewards; Naval Boarding right after), so it
    '    also covers an event whose rewards were all zero or failed before the first payment.
    PrizesAlreadyPaid = instance.PrizesPaid Or (instance.State >= e_LobbyState.Completed)
End Function

Public Sub ForceReset(ByRef instance As t_Lobby, ByVal LobbyIndex As Integer)
    On Error GoTo ForceReset_Err
    ' Plan 05.002 wave 2: it used to drop the players array without returning the players or
    ' refunding: they stayed trapped in the instance map and the gold was lost. Walk BACKWARDS
    ' because ClearUserSocket compacts the array.
    ' Wave 5 (decision W3): the inscription is refunded ONLY if the event did not pay prizes
    ' yet. Refunding after the payout would hand the leftover of the pool to the players who
    ' already played and were already paid. Decided BEFORE the loop: the state is rewritten below.
    Dim p              As Integer
    Dim RefundPlayers  As Boolean
    RefundPlayers = Not PrizesAlreadyPaid(instance)
    If Not RefundPlayers Then
        Call LogInfoServidor("[Evento] ForceReset del lobby " & LobbyIndex & " sin reembolso: el evento ya pago premios (estado " & instance.State & ").")
    End If
    For p = instance.RegisteredPlayers - 1 To 0 Step -1
        Call RemovePlayerFromEvent(instance, p, RefundPlayers)
    Next p
    instance.MinLevel = 1
    instance.MaxLevel = 47
    instance.MaxPlayers = 0
    instance.MinPlayers = 1
    instance.SummonAfterInscription = True
    instance.RegisteredPlayers = 0
    instance.State = UnInitilized
    instance.SummonCoordinates.Map = -1
    instance.ClassFilter = -1
    If Not instance.Scenario Is Nothing Then
        Call instance.Scenario.Reset
        ' Reset is a Sub with no return value and the implementations swallow their own
        ' errors, so "I called it" proves nothing about it having unregistered. The
        ' postcondition is verified: if the scenario is still in the tick the slot does NOT go
        ' back to the pool. Leaking 1 of 201 lobbies is far cheaper than handing the same slot
        ' to two events.
        If CustomScenarios.IsScenarioInUpdateList(instance.Scenario) Then
            Call LogError("ModLobby.ForceReset: el escenario del lobby " & LobbyIndex & " NO se desregistro del tick. El slot no se devuelve al pool.")
            Set instance.Scenario = Nothing
            Erase instance.Players
            Exit Sub
        End If
    End If
    Set instance.Scenario = Nothing
    Erase instance.Players
    ' Wave 5: the slot goes back to the pool (it used to burn one of the 201 per use).
    ' The order is mandatory: AFTER Scenario.Reset, the only thing that takes the scenario out
    ' of CustomScenarioList and of the tick list. Otherwise the old scenario would keep ticking
    ' over a LobbyIndex the pool may already have given to ANOTHER event.
    Call ReleaseLobby(LobbyIndex)
    Exit Sub
ForceReset_Err:
    ' No Resume Next: with ReleaseLobby inside it stopped being harmless. If Scenario.Reset
    ' failed, Resume Next would carry on and return to the pool a slot whose scenario never
    ' unregistered, which is exactly the catastrophe the order above avoids.
    Call TraceError(Err.Number, Err.Description, "ModLobby.ForceReset", Erl)
End Sub

Public Sub RegisterDisconnectedUser(ByVal DisconnectedUserIndex As Integer)
    ' Plan 05.002 wave 2: it iterated LobbyList(i) using the heap COUNTER as if it were the lobby
    ' index. They only match while the active lobbies are {0..currentIndex} with no holes; once
    ' one in the middle is released, the loop touched the wrong lobbies and skipped the real one.
    Dim i As Integer
    For i = 0 To ActiveLobby.currentIndex
        Call RegisterDisconnectedUserOnLobby(LobbyList(ActiveLobby.IndexInfo(i)), DisconnectedUserIndex)
    Next i
End Sub

Public Sub RegisterDisconnectedUserOnLobby(ByRef instance As t_Lobby, ByVal DisconnectedUserIndex As Integer)
    On Error GoTo RegisterDisconnectedUser_Err
    If instance.State < AcceptingPlayers Then
        Exit Sub
    End If
    Dim i As Integer
    For i = 0 To instance.RegisteredPlayers - 1
        If instance.Players(i).User.ArrayIndex = DisconnectedUserIndex And IsValidUserRef(instance.Players(i).User) Then
            instance.Players(i).Connected = False
            If Not instance.Scenario Is Nothing Then
                instance.Scenario.OnUserDisconnected (DisconnectedUserIndex)
            End If
            If instance.Players(i).IsSummoned Then
                instance.Players(i).ReturnOnReconnect = True
                Call ReturnPlayer(instance, i)
            End If
            Exit Sub
        End If
    Next i
    Exit Sub
RegisterDisconnectedUser_Err:
    Call TraceError(Err.Number, Err.Description, "ModLobby.RegisterDisconnectedUser", Erl)
End Sub

Public Sub RegisterReconnectedUser(ByVal DisconnectedUserIndex As Integer)
    Dim i As Integer
    ' Plan 27.001 (05.002 wave 4/7, row 4.07): it iterated LobbyList(i) instead of
    ' LobbyList(ActiveLobby.IndexInfo(i)), i.e. the first N pool slots and not the N active lobbies
    ' (same bug wave 2 fixed in the disconnect path). A reconnected player was never relinked, so
    ' the refund of his bet reached nobody.
    For i = 0 To ActiveLobby.currentIndex
        Call RegisterReconnectedUserOnLobby(LobbyList(ActiveLobby.IndexInfo(i)), DisconnectedUserIndex)
    Next i
End Sub

Public Sub RegisterReconnectedUserOnLobby(ByRef instance As t_Lobby, ByVal UserIndex As Integer)
    On Error GoTo RegisterReconnectedUser_Err
    If instance.State < AcceptingPlayers Or instance.State >= Closed Then
        Exit Sub
    End If
    Dim i      As Integer
    Dim UserId As Long
    UserId = UserList(UserIndex).Id
    For i = 0 To instance.RegisteredPlayers - 1
        If instance.Players(i).UserId = UserId Then
            instance.Players(i).Connected = True
            Call SetUserRef(instance.Players(i).User, UserIndex)
            UserList(instance.Players(i).User.ArrayIndex).flags.CurrentTeam = instance.Players(i).team
            If instance.Players(i).ReturnOnReconnect Then
                Call SummonPlayer(instance, i)
            End If
            If Not instance.Scenario Is Nothing Then
                instance.Scenario.OnUserReconnect (UserIndex)
            End If
            Exit Sub
        End If
    Next i
    Exit Sub
RegisterReconnectedUser_Err:
    Call TraceError(Err.Number, Err.Description, "ModLobby.RegisterReconnectedUser", Erl)
End Sub

Public Function SetTeamSize(ByRef instance As t_Lobby, ByVal TeamSize As Integer, ByVal TeamType As e_TeamTypes) As t_response
    On Error GoTo SetTeamSize_Err
    Dim response As t_response
    If instance.MaxPlayers Mod TeamSize <> 0 Then
        response.Success = False
        response.Message = MsgInvalidGroupCount
        SetTeamSize = response
        Exit Function
    End If
    If instance.State <> Initialized Then
        response.Success = False
        response.Message = MsgCantChangeGroupSizeNow
        SetTeamSize = response
        Exit Function
    End If
    response.Message = MsgTeamConfigSuccess
    instance.TeamSize = TeamSize
    instance.TeamType = TeamType
    instance.SortType = eFixedTeamSize
    response.Success = True
    SetTeamSize = response
    Exit Function
SetTeamSize_Err:
    Call TraceError(Err.Number, Err.Description, "ModLobby.SetTeamSize", Erl)
End Function

Public Function SetTeamCount(ByRef instance As t_Lobby, ByVal TeamCount As Integer, ByVal TeamType As e_TeamTypes) As t_response
    On Error GoTo SetTeamSize_Err
    Dim response As t_response
    If instance.MaxPlayers Mod TeamCount <> 0 Then
        response.Success = False
        response.Message = MsgInvalidGroupCount
        SetTeamCount = response
        Exit Function
    End If
    If instance.State <> Initialized Then
        response.Success = False
        response.Message = MsgCantChangeGroupSizeNow
        SetTeamCount = response
        Exit Function
    End If
    response.Message = MsgTeamConfigSuccess
    instance.TeamSize = instance.MaxPlayers / TeamCount
    instance.TeamType = TeamType
    instance.SortType = eFixedTeamCount
    response.Success = True
    SetTeamCount = response
    Exit Function
SetTeamSize_Err:
    Call TraceError(Err.Number, Err.Description, "ModLobby.SetTeamSize", Erl)
End Function

Public Sub StartLobby(ByRef instance As t_Lobby, ByVal UserIndex As Integer)
    ' Plan 05.002 wave 3: the guard checked the wrong state. "Already started" was rejected
    ' with State = Initialized (BEFORE accepting players) while an event really in progress
    ' could be started again, and SortTeams reassigned teams in the middle of the match.
    If instance.State >= e_LobbyState.InProgress Then
        If UserIndex >= 0 Then Call WriteLocaleMsg(UserIndex, MSG_EVENT_ALREADY_STARTED, e_TextChannel.TEXTCHANNEL_EVENT, e_FontTypeNames.FONTTYPE_New_Eventos) 'Msg1605= El evento ya fue iniciado.
        Exit Sub
    End If
    If instance.State < e_LobbyState.AcceptingPlayers Then
        If UserIndex >= 0 Then Call WriteConsoleMsg(UserIndex, "The event is not open for registration yet.", e_TextChannel.TEXTCHANNEL_EVENT, e_FontTypeNames.FONTTYPE_New_Eventos)
        Exit Sub
    End If
    ' Plan 27.001 (port of 05.002 wave 5): minimum players for a MANUAL start. /lobby startevent
    ' went straight to InProgress with 0 or 1 registered. Without a clock (CTF) or with the mode
    ' clock burning, that leaves a lobby nobody ends and ActiveEventType() blocks every later
    ' public event. The floor of 2 is the same ValidateLobbySettings enforces on creation.
    ' Only the GM path (UserIndex >= 0) is gated: the automatic one (UserIndex < 0) already
    ' decides by its own rules (UpdateWaitingForPlayers checks MinPlayers or a full lobby), and
    ' blocking it here silently would leave the lobby retrying every tick without ever cancelling.
    If UserIndex >= 0 Then
        Dim RequiredPlayers As Integer
        RequiredPlayers = instance.MinPlayers
        If RequiredPlayers < 2 Then RequiredPlayers = 2
        If instance.RegisteredPlayers < RequiredPlayers Then
            Call WriteConsoleMsg(UserIndex, "Cannot start: " & instance.RegisteredPlayers & " registered and " & RequiredPlayers & " needed.", e_TextChannel.TEXTCHANNEL_EVENT, e_FontTypeNames.FONTTYPE_New_Eventos)
            Exit Sub
        End If
    End If
    If (instance.TeamSize > 1 Or instance.TeamType = eFixedTeamCount) And instance.TeamType = eRandom Then
        Call SortTeams(instance)
    End If
    Call ModLobby.UpdateLobbyState(instance, e_LobbyState.InProgress)
    If UserIndex >= 0 Then Call WriteLocaleMsg(UserIndex, MSG_EVENT_STARTED, e_TextChannel.TEXTCHANNEL_EVENT, e_FontTypeNames.FONTTYPE_New_Eventos) 'Msg1606= Evento iniciado
End Sub

Public Function HandleRemoteLobbyCommand(ByVal Command, ByVal Params As String, ByVal UserIndex As Integer, ByVal LobbyIndex As Integer) As Boolean
    On Error GoTo HandleRemoteLobbyCommand_Err
    Dim Arguments() As String
    Dim RetValue    As t_response
    Dim tUser       As t_UserReference
    Arguments = Split(Params, " ")
    ' Plan 05.002 wave 5: HandleLobbyCommand always routes to GlobalLobbyIndex, which is -1
    ' when there is no public event. With -1 every Case below does LobbyList(-1) and raises
    ' error 9; the handler swallowed it and the function returned the True already assigned,
    ' so the GM read "command processed" and nothing happened at all.
    If LobbyIndex < 0 Or LobbyIndex > UBound(LobbyList) Then
        Call WriteConsoleMsg(UserIndex, "There is no active event to operate on.", e_TextChannel.TEXTCHANNEL_EVENT, e_FontTypeNames.FONTTYPE_New_Eventos)
        HandleRemoteLobbyCommand = True
        Exit Function
    End If
    HandleRemoteLobbyCommand = True
    With UserList(UserIndex)
        Select Case Command
            Case e_LobbyCommandId.eSetSpawnPos
                Call SetSummonCoordinates(LobbyList(LobbyIndex), .pos.Map, .pos.x, .pos.y)
            Case e_LobbyCommandId.eEndEvent
                Call CancelLobby(LobbyList(LobbyIndex))
                ' Plan 05.002 wave 5: CancelLobby leaves the lobby Closed but does NOT give the
                ' slot back. With a scenario CloseScenario returns it on the next tick (the
                ' Closed branch of its Update), so release HERE only when there is none.
                ' Releasing in both cases would be worse than the leak: the pool may reassign
                ' the index before that tick, and the scenario's ReleaseLobby would then pull
                ' a slot that already belongs to ANOTHER event out of ActiveLobby. Same
                ' condition HandleCancelarEvento uses.
                If LobbyList(LobbyIndex).Scenario Is Nothing Then Call ReleaseLobby(LobbyIndex)
            Case e_LobbyCommandId.eReturnAllSummoned
                Call ModLobby.ReturnAllPlayers(LobbyList(LobbyIndex))
            Case e_LobbyCommandId.eReturnSinglePlayer
                Call ModLobby.ReturnPlayer(LobbyList(LobbyIndex), Arguments(0))
            Case e_LobbyCommandId.eSetClassLimit
                Call ModLobby.SetClassFilter(LobbyList(LobbyIndex), Arguments(0))
            Case e_LobbyCommandId.eSetMaxLevel
                Call ModLobby.SetMaxLevel(LobbyList(LobbyIndex), Arguments(0))
            Case e_LobbyCommandId.eSetMinLevel
                Call ModLobby.SetMinLevel(LobbyList(LobbyIndex), Arguments(0))
            Case e_LobbyCommandId.eOpenLobby
                RetValue = ModLobby.OpenLobby(LobbyList(LobbyIndex), Arguments(0))
            Case e_LobbyCommandId.eStartEvent
                Call StartLobby(LobbyList(LobbyIndex), UserIndex)
            Case e_LobbyCommandId.eSummonAll
                Call ModLobby.SummonAll(LobbyList(LobbyIndex))
            Case e_LobbyCommandId.eSummonSinglePlayer
                Call ModLobby.SummonPlayer(LobbyList(LobbyIndex), Arguments(0))
            Case e_LobbyCommandId.eListPlayers
                Call ModLobby.ListPlayers(LobbyList(LobbyIndex), UserIndex)
            Case e_LobbyCommandId.eForceReset
                ' Wave 5: ForceReset also returns the slot to the pool, so it needs the INDEX
                ' as well as the structure.
                Call ModLobby.ForceReset(LobbyList(LobbyIndex), LobbyIndex)
                Call WriteConsoleMsg(UserIndex, "Reset done.", e_TextChannel.TEXTCHANNEL_EVENT, e_FontTypeNames.FONTTYPE_New_Eventos)
            Case e_LobbyCommandId.eSetTeamSize
                Call ModLobby.SetTeamSize(LobbyList(LobbyIndex), Arguments(0), Arguments(1))
                Call WriteConsoleMsg(UserIndex, "Team size set.", e_TextChannel.TEXTCHANNEL_EVENT, e_FontTypeNames.FONTTYPE_New_Eventos)
            Case e_LobbyCommandId.eAddPlayer
                tUser = NameIndex(Params)
                If Not IsValidUserRef(tUser) Then
                    Call WriteConsoleMsg(UserIndex, "User " & Params & " not found.", e_TextChannel.TEXTCHANNEL_EVENT, e_FontTypeNames.FONTTYPE_New_Eventos)
                    HandleRemoteLobbyCommand = False
                    Exit Function
                End If
                RetValue = ModLobby.AddPlayerOrGroup(LobbyList(LobbyIndex), tUser.ArrayIndex, "")
                If Not RetValue.Success Then
                    Call WriteConsoleMsg(UserIndex, "Failed to add player with message:", e_TextChannel.TEXTCHANNEL_EVENT, e_FontTypeNames.FONTTYPE_New_Eventos)
                    Call WriteLocaleMsg(UserIndex, RetValue.Message, e_TextChannel.TEXTCHANNEL_EVENT, e_FontTypeNames.FONTTYPE_New_Eventos)
                Else
                    Call WriteConsoleMsg(UserIndex, "Player has been registered", e_TextChannel.TEXTCHANNEL_EVENT, e_FontTypeNames.FONTTYPE_New_Eventos)
                End If
                Call WriteLocaleMsg(tUser.ArrayIndex, RetValue.Message, e_TextChannel.TEXTCHANNEL_EVENT, e_FontTypeNames.FONTTYPE_New_Eventos)
            Case e_LobbyCommandId.eSetInscriptionPrice
                If SetIncriptionPrice(LobbyList(LobbyIndex), Arguments(0)) Then
                    Call WriteConsoleMsg(UserIndex, "Inscription Price updated", e_TextChannel.TEXTCHANNEL_EVENT, e_FontTypeNames.FONTTYPE_New_Eventos)
                Else
                    Call WriteConsoleMsg(UserIndex, "Failed to update insription price", e_TextChannel.TEXTCHANNEL_EVENT, e_FontTypeNames.FONTTYPE_New_Eventos)
                End If
            Case e_LobbyCommandId.eKickPlayer
                ' Decision A7 (27.001): the client already sends it; KickPlayer refunds the inscription.
                If UBound(Arguments) < 0 Then
                    HandleRemoteLobbyCommand = False
                    Call WriteConsoleMsg(UserIndex, "Usage: KICK <player index>.", e_TextChannel.TEXTCHANNEL_EVENT, e_FontTypeNames.FONTTYPE_New_Eventos)
                    Exit Function
                End If
                If Not IsNumeric(Arguments(0)) Then
                    HandleRemoteLobbyCommand = False
                    Call WriteConsoleMsg(UserIndex, "Invalid player index: " & Arguments(0), e_TextChannel.TEXTCHANNEL_EVENT, e_FontTypeNames.FONTTYPE_New_Eventos)
                    Exit Function
                End If
                If Val(Arguments(0)) < 0 Or Val(Arguments(0)) > LobbyList(LobbyIndex).RegisteredPlayers - 1 Then
                    HandleRemoteLobbyCommand = False
                    Call WriteConsoleMsg(UserIndex, "Player index out of range (0.." & LobbyList(LobbyIndex).RegisteredPlayers - 1 & ").", e_TextChannel.TEXTCHANNEL_EVENT, e_FontTypeNames.FONTTYPE_New_Eventos)
                    Exit Function
                End If
                Call ModLobby.KickPlayer(LobbyList(LobbyIndex), CInt(Val(Arguments(0))))
                Call WriteConsoleMsg(UserIndex, "Player kicked.", e_TextChannel.TEXTCHANNEL_EVENT, e_FontTypeNames.FONTTYPE_New_Eventos)
            Case Else
                HandleRemoteLobbyCommand = False
                Exit Function
        End Select
    End With
    Exit Function
HandleRemoteLobbyCommand_Err:
    Call TraceError(Err.Number, Err.Description, "ModLobby.HandleRemoteLobbyCommand", Erl)
End Function

Function SetIncriptionPrice(ByRef instance As t_Lobby, ByVal price As Long) As Boolean
    If instance.State <> Initialized Then
        Exit Function
    End If
    instance.InscriptionPrice = price
    SetIncriptionPrice = True
End Function

Private Function GetHigherLvlWithoutTeam(ByRef instance As t_Lobby) As Integer
    Dim i               As Integer
    Dim currentMaxLevel As Integer
    Dim currentIndex    As Integer
    currentMaxLevel = 0
    currentIndex = -1
    For i = 0 To instance.RegisteredPlayers - 1
        If instance.Players(i).team <= 0 Then
            If IsValidUserRef(instance.Players(i).User) Then
                If UserList(instance.Players(i).User.ArrayIndex).Stats.ELV > currentMaxLevel Then
                    currentMaxLevel = UserList(instance.Players(i).User.ArrayIndex).Stats.ELV
                    currentIndex = i
                End If
            End If
        End If
    Next i
    GetHigherLvlWithoutTeam = currentIndex
End Function

Public Sub SortTeams(ByRef instance As t_Lobby)
    On Error GoTo SortTeams_Err
    ' Plan 05.002 wave 5: VB6 does NOT short-circuit Or, so the division was evaluated EVEN
    ' with TeamSize = 0 and raised error 11 (swallowed by the handler: SortTeams did nothing
    ' and left a spurious error in the log every time). Split in two so the division never
    ' sees a 0 divisor.
    If instance.TeamSize < 1 Then Exit Sub
    If (instance.MaxPlayers \ instance.TeamSize) < 1 Then Exit Sub
    Dim currentIndex       As Integer
    Dim TeamCount          As Integer
    Dim MaxPossiblePlayers As Integer
    ' These sums want to truncate down to the lower multiple, but `/` is floating point and
    ' VB6 rounds to EVEN when storing it in an Integer: 7/2 = 3.5 -> 4, so MaxPossiblePlayers
    ' ended up GREATER than the registered players, the kick loop expelled nobody and the
    ' teams were uneven. `\` is integer division.
    TeamCount = instance.MaxPlayers \ instance.TeamSize
    If instance.SortType = eFixedTeamSize Then
        MaxPossiblePlayers = (instance.RegisteredPlayers \ instance.TeamSize)
        MaxPossiblePlayers = MaxPossiblePlayers * instance.TeamSize
    Else
        MaxPossiblePlayers = instance.RegisteredPlayers \ TeamCount
        MaxPossiblePlayers = MaxPossiblePlayers * TeamCount
    End If
    Dim i As Integer
    For i = instance.RegisteredPlayers - 1 To MaxPossiblePlayers Step -1
        If IsValidUserRef(instance.Players(i).User) Then
            Call WriteLocaleMsg(instance.Players(i).User.ArrayIndex, MsgNotEnoughPlayerForTeam, e_TextChannel.TEXTCHANNEL_EVENT, e_FontTypeNames.FONTTYPE_New_Eventos)
        End If
        Call KickPlayer(instance, i)
    Next i
    ' Plan 05.002 wave 5: this formula only holds in eFixedTeamSize, where TeamSize IS the team
    ' size. In eFixedTeamCount -what Naval Boarding uses- TeamSize is MaxPlayers/N, so
    ' recomputing here collapsed everything into ONE team unless the lobby was full.
    If instance.SortType = e_SortType.eFixedTeamSize Then
        TeamCount = instance.RegisteredPlayers \ instance.TeamSize
    End If
    If TeamCount < 1 Then TeamCount = 1
    currentIndex = GetHigherLvlWithoutTeam(instance)
    Dim CurrentAssignTeam As Integer
    Dim Direction         As Integer
    Direction = 1
    CurrentAssignTeam = 1
    While currentIndex >= 0
        instance.Players(currentIndex).team = CurrentAssignTeam
        UserList(instance.Players(currentIndex).User.ArrayIndex).flags.CurrentTeam = CurrentAssignTeam
        CurrentAssignTeam = CurrentAssignTeam + Direction
        If CurrentAssignTeam > TeamCount Then 'we want to bound but repeat the team we add so we co 1 2 3 3 2 1 1 2 3....
            Direction = -1
            CurrentAssignTeam = TeamCount
        ElseIf CurrentAssignTeam < 1 Then
            Direction = 1
            CurrentAssignTeam = 1
        End If
        currentIndex = GetHigherLvlWithoutTeam(instance)
    Wend
    instance.TeamSortDone = True
    Exit Sub
SortTeams_Err:
    Call TraceError(Err.Number, Err.Description, "ModLobby.SortTeams", Erl)
End Sub

Public Function KickPlayer(ByRef instance As t_Lobby, ByVal Index As Integer) As t_response
    ' Plan 05.002 wave 2: kicking refunds the inscription. SortTeams kicks the leftovers so the
    ' team split is exact; without the refund the player was charged for an event never played.
    On Error GoTo KickPlayer_Err
    Call RemovePlayerFromEvent(instance, Index, True)
    Exit Function
KickPlayer_Err:
    Call TraceError(Err.Number, Err.Description, "ModLobby.KickPlayer", Erl)
End Function

Public Function AllPlayersReady(ByRef instance As t_Lobby) As t_response
    On Error GoTo AllPlayersReady_Err
    Dim Ret As t_response
    Dim i   As Integer
    Ret.Success = True
    For i = 0 To instance.RegisteredPlayers - 1
        If Not IsValidUserRef(instance.Players(i).User) Then
            Ret.Success = False
            Ret.Message = MsgDisconnectedPlayers
        End If
    Next i
    AllPlayersReady = Ret
    Exit Function
AllPlayersReady_Err:
    Call TraceError(Err.Number, Err.Description, "ModLobby.AllPlayersReady", Erl)
End Function

Public Function GetOpenLobbyList(ByRef IdList() As Integer) As Integer
    Dim i         As Integer
    Dim OpenCount As Integer
    If ActiveLobby.currentIndex < 0 Then
        GetOpenLobbyList = 0
        Exit Function
    End If
    ReDim IdList(ActiveLobby.currentIndex) As Integer
    For i = 0 To ActiveLobby.currentIndex
        If LobbyList(ActiveLobby.IndexInfo(i)).State = AcceptingPlayers And LobbyList(ActiveLobby.IndexInfo(i)).IsPublic Then
            IdList(OpenCount) = ActiveLobby.IndexInfo(i)
            OpenCount = OpenCount + 1
        End If
    Next i
    GetOpenLobbyList = OpenCount
End Function

' Merge oficial E5-9 (rescued from 3cdfc73a): a rejected event setup is told to the GM who asked for it, not
' broadcast to every player online. Automatic events (no requester) only leave a log line.
Public Sub NotifyEventSetupError(ByVal UserIndex As Integer, ByVal MessageId As Integer)
    On Error GoTo NotifyEventSetupError_Err
    If UserIndex = EVENT_NO_USER Then
        Call LogError("Event setup rejected (automatic event), message " & MessageId & ".")
        Exit Sub
    End If
    Call WriteLocaleMsg(UserIndex, MessageId, e_TextChannel.TEXTCHANNEL_EVENT, e_FontTypeNames.FONTTYPE_New_Eventos)
    Exit Sub
NotifyEventSetupError_Err:
    Call TraceError(Err.Number, Err.Description, "ModLobby.NotifyEventSetupError", Erl)
End Sub

Public Function ValidateLobbySettings(ByVal RequesterIndex As Integer, ByRef LobbySettings As t_NewScenearioSettings) As Boolean
    If LobbySettings.MinLevel < 1 Or LobbySettings.MaxLevel > MAX_EVENT_LEVEL Then
        Call NotifyEventSetupError(RequesterIndex, MSG_LOBBY_INVALID_LEVEL_RANGE)
        Exit Function
    End If
    If LobbySettings.MinLevel > LobbySettings.MaxLevel Then
        Call NotifyEventSetupError(RequesterIndex, MSG_LOBBY_MIN_LEVEL_GREATER_THAN_MAX)
        Exit Function
    End If
    ' Plan 05.002 ola 1: el cliente arma /CREAREVENTO LOBBY con MinPlayers=0 y el evento
    ' arrancaba vacio y no se cerraba nunca. Se valida server-side, donde no se puede evitar.
    ' Backstop: HandleStartEvent ya normaliza estos valores para el camino de staff. Esto
    ' cubre al scheduler de auto-eventos, que arma los settings desde Configuracion.ini.
    ' Avisa a los admins ademas de loguear: fallar en silencio hacia perder media
    ' hora buscando por que "el comando no hace nada".
    If LobbySettings.MinPlayers < 2 Then
        Call LogError("ValidateLobbySettings: MinPlayers invalido (" & LobbySettings.MinPlayers & "), minimo 2")
        Call SendData(SendTarget.ToAdmins, 0, PrepareMessageConsoleMsg("[Eventos] Evento rechazado: minimo de jugadores invalido (" & LobbySettings.MinPlayers & ").", e_TextChannel.TEXTCHANNEL_SERVER_STAFF, e_FontTypeNames.FONTTYPE_INFO))
        Exit Function
    End If
    If LobbySettings.MaxPlayers < LobbySettings.MinPlayers Then
        Call LogError("ValidateLobbySettings: MaxPlayers (" & LobbySettings.MaxPlayers & ") menor que MinPlayers (" & LobbySettings.MinPlayers & ")")
        Call SendData(SendTarget.ToAdmins, 0, PrepareMessageConsoleMsg("[Eventos] Evento rechazado: maximo de jugadores menor que el minimo.", e_TextChannel.TEXTCHANNEL_SERVER_STAFF, e_FontTypeNames.FONTTYPE_INFO))
        Exit Function
    End If
    ValidateLobbySettings = True
End Function

Public Function ActiveEventType() As Integer
    ' Plan 05.002 wave 3: single source of truth for the running public event type, derived
    ' from what is alive. Returns NO_ACTIVE_EVENT when there is none.
    ' Plan 27.001 (05.002 wave 4): the CTF is a scenario inside its lobby, so the lobby is the
    ' only source (the singleton branch is gone).
    On Error GoTo ActiveEventType_Err
    ActiveEventType = NO_ACTIVE_EVENT
    If GlobalLobbyIndex >= 0 And GlobalLobbyIndex <= UBound(LobbyList) Then
        If LobbyList(GlobalLobbyIndex).State > e_LobbyState.UnInitilized And LobbyList(GlobalLobbyIndex).State <= e_LobbyState.InProgress Then
            ActiveEventType = LobbyList(GlobalLobbyIndex).ScenearioType
        End If
    End If
    Exit Function
ActiveEventType_Err:
    Call TraceError(Err.Number, Err.Description, "ModLobby.ActiveEventType", Erl)
    ActiveEventType = NO_ACTIVE_EVENT
End Function

Public Function CreatePublicEvent(ByRef LobbySettings As t_NewScenearioSettings, Optional ByRef FailReason As String, Optional ByVal RequesterIndex As Integer = EVENT_NO_USER) As Boolean
    ' Plan 05.002 wave 8: this was a Sub returning NOTHING, with several early exits. The
    ' auto event scheduler marked the day as done on the next line no matter what, so a failed
    ' creation cost the whole day's auto event, silently. It now returns success and, through
    ' FailReason, the CONCRETE reason with the values that caused it (a generic "could not be
    ' created" diagnoses nothing).
    ' The other call site (initEventLobby -> GM /CREAREVENTO path) is NOT touched: it keeps
    ' 'Call CreatePublicEvent(LobbySettings)'. VB6 discards the return value of a Function
    ' called with Call, and the second parameter is Optional.
    ' Merge oficial E5-9 (rescued from 3cdfc73a): RequesterIndex is the GM who asked (EVENT_NO_USER for the automatic
    ' scheduler); setup errors go only to that GM instead of to every player online.
    ' R3: validar ANTES de reservar el lobby (GetAvailableLobby lo consume); si no, fuga de lobby
    If m_Cerrando Then
        FailReason = "the server is closing, no events are created."
        Exit Function
    End If
    If Not ValidateLobbySettings(RequesterIndex, LobbySettings) Then
        FailReason = "invalid settings for type " & LobbySettings.ScenearioType & " (levels " & LobbySettings.MinLevel & "-" & LobbySettings.MaxLevel & ", players " & LobbySettings.MinPlayers & "-" & LobbySettings.MaxPlayers & ")."
        Exit Function
    End If
    ' Plan 27.001 (05.002 wave 4): the CTF brings settings rules of its own (fee not negative,
    ' capacity <= 48, level range). They run BEFORE reserving the lobby, like ValidateLobbySettings,
    ' so invalid settings never leak a pool slot.
    If LobbySettings.ScenearioType = e_EventType.CaptureTheFlag Then
        If Not HandleIniciarCaptura(RequesterIndex, LobbySettings) Then
            FailReason = "Capture the Flag settings rejected (fee " & LobbySettings.InscriptionFee & ", capacity " & LobbySettings.MaxPlayers & ", levels " & LobbySettings.MinLevel & "-" & LobbySettings.MaxLevel & ")."
            Exit Function
        End If
    End If
    ' Plan 05.002 wave 3 (owner decision 2: ONE public event at a time, formalized).
    ' GlobalLobbyIndex used to be overwritten without checking, leaving the previous lobby
    ' orphaned and holding a pool slot nobody would ever release.
    If ActiveEventType() <> NO_ACTIVE_EVENT Then
        Call LogError("CreatePublicEvent: a public event is already active (type " & ActiveEventType() & "), not creating another.")
        Call SendData(SendTarget.ToAdmins, 0, PrepareMessageConsoleMsg("[Eventos] Ya hay un evento publico en curso: cancelalo antes de abrir otro.", e_TextChannel.TEXTCHANNEL_SERVER_STAFF, e_FontTypeNames.FONTTYPE_INFO))
        FailReason = "a public event is already active (type " & ActiveEventType() & ")."
        Exit Function
    End If
    ' Merge oficial E5-7: el torneo clasico tambien es un evento publico (/PARTICIPAR sin sala va a el).
    If Torneo.HayTorneoaActivo Then
        Call LogError("CreatePublicEvent: the classic tournament is active, not creating a public event.")
        Call SendData(SendTarget.ToAdmins, 0, PrepareMessageConsoleMsg("[Eventos] Hay un torneo clasico en curso: cancelalo antes de abrir un evento.", e_TextChannel.TEXTCHANNEL_SERVER_STAFF, e_FontTypeNames.FONTTYPE_INFO))
        FailReason = "the classic tournament is active."
        Exit Function
    End If
    GlobalLobbyIndex = GetAvailableLobby()
    ' Plan 05.002 wave 8: this exit was SILENT on both paths (scheduler and GM). The pool ran
    ' out and nobody knew. LogError (not LogInfoServidor) so it reaches the in-game buffer.
    If GlobalLobbyIndex < 0 Then
        Call LogError("CreatePublicEvent: lobby pool exhausted (" & LobbiesEnUso() & " in use), event not created.")
        FailReason = "no free lobbies in the pool (" & LobbiesEnUso() & " in use)."
        Exit Function
    End If
    Call InitializeLobby(LobbyList(GlobalLobbyIndex))
    Call ModLobby.SetupLobby(LobbyList(GlobalLobbyIndex), LobbySettings)
    ' Plan 05.002 wave 5: PrepareNewEvent now reports whether the lobby ended up with a LIVE
    ' scenario (built and hooked to the tick). If not, the slot must go back: a lobby nobody
    ' advances stays in AcceptingPlayers charging inscriptions and ActiveEventType() counts it
    ' as active, blocking every later event.
    If Not CustomScenarios.PrepareNewEvent(LobbySettings.ScenearioType, GlobalLobbyIndex) Then
        Call LogError("CreatePublicEvent: PrepareNewEvent failed for type " & LobbySettings.ScenearioType & ", releasing lobby " & GlobalLobbyIndex & ".")
        Call ReleaseLobby(GlobalLobbyIndex)
        FailReason = "the scenario of type " & LobbySettings.ScenearioType & " was not registered in the tick (details in the PrepareNewEvent log)."
        Exit Function
    End If
    Call OpenLobby(LobbyList(GlobalLobbyIndex), True)
    CreatePublicEvent = True
End Function

Public Sub initEventLobby(ByVal UserIndex As Integer, ByVal eventType As Integer, LobbySettings As t_NewScenearioSettings)
    ' Plan 05.002 ola 1. El gate de privilegios vive en HandleStartEvent, que es la UNICA
    ' puerta de entrada a esta Sub: si llegaste aca, sos staff.
    '
    ' Por eso desaparece el chequeo del NPC EventMaster que tenia la rama de eventType<>0:
    ' era la segunda puerta del mismo agujero (cualquier jugador que targeteara ese NPC
    ' creaba un evento publico con cupos y precio elegidos por el cliente). Cerrarla por
    ' privilegio upstream, y no por el NPC, es lo que mata el agujero sin sacarle la
    ' herramienta al staff: el eventType lo elige el CLIENTE (0 = comandos de chat,
    ' 1 = formulario "Crear Batalla"), asi que gatear por eventType habria bloqueado el
    ' formulario para los GMs.
    '
    ' Las dos ramas se unifican en el mismo ruteo por tipo de escenario. Efecto lateral
    ' deseado: el formulario mandaba TODO a CreatePublicEvent, incluido CaptureTheFlag, y
    ' abria un lobby sin logica de CTF; ahora rutea igual que el comando de chat.
    ' The event type is no longer stored in a scalar: it is derived (ActiveEventType).
    ' Plan 27.001 (05.002 wave 4): the CTF has no branch of its own any more. It is an engine
    ' scenario, so it enters through CreatePublicEvent and inherits the lobby (participants,
    ' charge, refund, state, disconnections).
    Call CreatePublicEvent(LobbySettings, , UserIndex)
End Sub

' B3 (plan 2026-11-24): called by every path that saves the users and then closes the process, BEFORE
' GuardarUsuarios, so refunded gold of online players is part of the save. The lobby only exists in RAM:
' without this, a restart with an open event lost every fee already charged.
' Walks ALL active lobbies (GM lobbies too), not only GlobalLobbyIndex. Same rule as ForceReset:
' the pool is refunded only if no prize was paid yet (PrizesAlreadyPaid); otherwise the players are just
' returned, so the leftover of a paid pool is never handed out twice. Iterates backwards because a
' scenario may release its slot (swap-remove in ActiveLobby) during the cancel.
Public Sub CancelarEventoActivoPorApagado()
    On Error GoTo CancelarEventoActivoPorApagado_Err
    Dim k   As Integer
    Dim idx As Integer
    m_Cerrando = True
    For k = ActiveLobby.currentIndex To 0 Step -1
        idx = ActiveLobby.IndexInfo(k)
        If LobbyList(idx).State >= e_LobbyState.AcceptingPlayers Then
            If LobbyList(idx).State <= e_LobbyState.InProgress And Not PrizesAlreadyPaid(LobbyList(idx)) Then
                Call LogAudit("EVENTO_CIERRE_SERVER", "lobby=" & idx & " type=" & LobbyList(idx).ScenearioType & " players=" & LobbyList(idx).RegisteredPlayers & " pot=" & LobbyList(idx).AvailableInscriptionMoney & " accion=cancelado_con_reembolso")
                Call CancelLobby(LobbyList(idx))
            ElseIf LobbyList(idx).RegisteredPlayers > 0 Then
                Call LogAudit("EVENTO_CIERRE_SERVER", "lobby=" & idx & " type=" & LobbyList(idx).ScenearioType & " players=" & LobbyList(idx).RegisteredPlayers & " pot=" & LobbyList(idx).AvailableInscriptionMoney & " accion=devueltos_sin_reembolso_premios_pagados")
                Call ReturnAllPlayers(LobbyList(idx))
            End If
        End If
    Next k
    Exit Sub
CancelarEventoActivoPorApagado_Err:
    Call TraceError(Err.Number, Err.Description, "ModLobby.CancelarEventoActivoPorApagado", Erl)
End Sub

' If the close is aborted (ReinicioSeguro could not launch the relauncher) the server keeps running:
' events may be created again.
Public Sub ReabrirEventosTrasCierreFallido()
    m_Cerrando = False
End Sub

' True while the server is closing (see CancelarEventoActivoPorApagado): the calendar must not open events then.
Public Function ServidorCerrandoEventos() As Boolean
    ServidorCerrandoEventos = m_Cerrando
End Function

' "FORZAR CIERRE" saves nothing, so nothing can be refunded in memory. Leave in the audit log the data
' needed for a manual refund of every open lobby that still holds gold.
Public Sub LogEventosAbiertosAlCerrar()
    On Error GoTo LogEventosAbiertosAlCerrar_Err
    Dim k   As Integer
    Dim idx As Integer
    Dim p   As Integer
    Dim ids As String
    For k = ActiveLobby.currentIndex To 0 Step -1
        idx = ActiveLobby.IndexInfo(k)
        If LobbyList(idx).AvailableInscriptionMoney > 0 Then
            ids = vbNullString
            For p = 0 To LobbyList(idx).RegisteredPlayers - 1
                ids = ids & LobbyList(idx).Players(p).UserId & ","
            Next p
            Call LogAudit("EVENTO_CIERRE_FORZADO", "lobby=" & idx & " type=" & LobbyList(idx).ScenearioType & " fee=" & LobbyList(idx).InscriptionPrice & " pot=" & LobbyList(idx).AvailableInscriptionMoney & " userIds=" & ids)
        End If
    Next k
    Exit Sub
LogEventosAbiertosAlCerrar_Err:
    Call TraceError(Err.Number, Err.Description, "ModLobby.LogEventosAbiertosAlCerrar", Erl)
End Sub
