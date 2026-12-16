VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "ScenarioDeathMatch"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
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
Const configPath = "../dat/Scenarios/DeathMatch.ini"
' Merge oficial E5-9 (rescued from 3cdfc73a): the fight area grows with the players but never past the map edge.
Private Const ARENA_CENTER        As Integer = 50
Private Const ARENA_MAX_HALF_SIZE As Integer = 45
Implements IBaseScenario

Private Type t_SpawnItems
    ItemId As Integer
    ItemCount As Integer
    StackCount As Single
    InitialStacks As Single
    timer As t_Timer
End Type

Private Type t_RemoveItem
    ItemId As Integer
    ItemCount As Integer
End Type

Private Type t_UserItemInfo
    RemovedItems(10) As t_RemoveItem
    RemovedItemCount As Integer
    UserId As Long
End Type

Private Type t_UserList
    UserList(100) As t_UserItemInfo
    RegisteredUserCount As Integer
End Type

Dim SpawnedUserList            As t_UserList
Dim MapNumber                  As Integer
Dim TargetScore                As Integer
Dim MaxTime                    As Long
Dim PlayerRespawnTime          As Long
Dim CountdownTimer             As t_Timer
Dim BroadCastTimer             As t_Timer
Dim ScoreBroadcastTimer        As t_Timer
Dim ForbbidenItemId()          As Integer
Dim UpdateIndex                As Integer
Dim Board                      As New ScoreBoard
Dim LastFrameTime              As Long
Dim ElapsedTime                As Long
Dim PlayerRespawn              As New Dictionary
Dim ItemsToSpawn()             As t_SpawnItems
Dim MapDropItems               As Boolean
Dim PrevMapState               As Integer
Dim SafeFigthState             As Boolean
Dim FriendlyFireState          As Boolean
Dim FightAreaTopLeft           As t_Position
Dim FightAreaBottomRight       As t_Position
Dim PlayerAreaIncreaseModifier As Single
Dim RingLimiterHItemID         As Long
Dim RingLimiterVItemID         As Long
Dim RingLimiterTRItemID        As Long
Dim RingLimiterTLItemID        As Long
Dim RingLimiterBRItemID        As Long
Dim RingLimiterBLItemID        As Long
Dim MinArenaSize               As Integer
Dim LobbyIndex                 As Integer
Dim m_Closed                   As Boolean

Private Sub Class_Initialize()
    On Error GoTo DeathMatch_Initialize_Err:
    m_Closed = False
    ' Plan 27.001: prime the frame clock; Update runs before StartGame and 0 would overflow.
    LastFrameTime = GetTickCountRaw()
    Debug.Assert FileExist(DatPath & configPath)
    Dim ScenarioIni As clsIniManager
    Dim OriginalMap As Integer
    Set ScenarioIni = New clsIniManager
    Call ScenarioIni.Initialize(DatPath & configPath)
    OriginalMap = val(ScenarioIni.GetValue("INIT", "MapNumber"))
    MapNumber = InstanceManager.GetNextAvailableInstance
    Call InstanceManager.CloneMap(OriginalMap, MapNumber)
    MaxTime = val(ScenarioIni.GetValue("INIT", "MaxTime"))
    PlayerRespawnTime = val(ScenarioIni.GetValue("INIT", "PlayerRespawnTime"))
    MaxTime = MaxTime * 1000
    PlayerRespawnTime = PlayerRespawnTime * 1000
    PlayerAreaIncreaseModifier = val(ScenarioIni.GetValue("INIT", "PlayerAreaIncreaseModifier")) / 10
    RingLimiterHItemID = val(ScenarioIni.GetValue("INIT", "RingLimiterHItemId"))
    RingLimiterVItemID = val(ScenarioIni.GetValue("INIT", "RingLimiterVItemID"))
    RingLimiterTRItemID = val(ScenarioIni.GetValue("INIT", "RingLimiterTRItemID"))
    RingLimiterTLItemID = val(ScenarioIni.GetValue("INIT", "RingLimiterTLItemID"))
    RingLimiterBRItemID = val(ScenarioIni.GetValue("INIT", "RingLimiterBRItemID"))
    RingLimiterBLItemID = val(ScenarioIni.GetValue("INIT", "RingLimiterBLItemID"))
    MinArenaSize = val(ScenarioIni.GetValue("INIT", "MinArenaSize"))
    TargetScore = val(ScenarioIni.GetValue("INIT", "TargetScore"))
    Call LoadForbidenItems(ScenarioIni)
    ' Plan 27.001: register the map FIRST and hook the tick only on success, so a failed
    ' SetCustomScenario leaves UpdateIndex = 0 and PrepareNewEvent's postcondition sees it.
    If CustomScenarios.SetCustomScenario(MapNumber, Me) Then
        UpdateIndex = AddUpdateScenario(Me)
    End If
    Call LoadItemsToSpawn(ScenarioIni)
    Exit Sub
DeathMatch_Initialize_Err:
    Call TraceError(Err.Number, Err.Description, "DeathMatch.Initialize ", Erl)
End Sub

Private Sub LoadItemsToSpawn(ScenearioIni As clsIniManager)
    Dim ItemCount    As Integer
    Dim i            As Integer
    Dim spawInterval As Long
    ItemCount = val(ScenearioIni.GetValue("INIT", "SpawnItems"))
    ReDim ItemsToSpawn(ItemCount) As t_SpawnItems
    For i = 0 To ItemCount - 1
        ItemsToSpawn(i).ItemId = val(ScenearioIni.GetValue("SpawnItem" & i + 1, "ItemId"))
        ItemsToSpawn(i).ItemCount = val(ScenearioIni.GetValue("SpawnItem" & i + 1, "ItemCount"))
        ItemsToSpawn(i).StackCount = val(ScenearioIni.GetValue("SpawnItem" & i + 1, "StackCount")) / 10
        ItemsToSpawn(i).InitialStacks = val(ScenearioIni.GetValue("SpawnItem" & i + 1, "InitialStacks")) / 10
        spawInterval = val(ScenearioIni.GetValue("SpawnItem" & i + 1, "SpawnInterval"))
        Call SetTimer(ItemsToSpawn(i).timer, spawInterval * 1000)
    Next i
End Sub

Private Sub LoadForbidenItems(ScenearioIni As clsIniManager)
    Dim forbiddenItemCount As Integer
    Dim i                  As Integer
    forbiddenItemCount = val(ScenearioIni.GetValue("FORBIDDEN", "Count"))
    ReDim ForbbidenItemId(forbiddenItemCount) As Integer
    For i = 0 To forbiddenItemCount - 1
        ForbbidenItemId(i) = val(ScenearioIni.GetValue("FORBIDDEN", "ItemId" & i + 1))
    Next i
End Sub

Private Sub UpdateFightAreaForPlayerCount()
    Dim Size As Integer
    Size = MinArenaSize + LobbyList(LobbyIndex).RegisteredPlayers * PlayerAreaIncreaseModifier
    If Size > ARENA_MAX_HALF_SIZE Then Size = ARENA_MAX_HALF_SIZE
    FightAreaTopLeft.x = ARENA_CENTER - Size
    FightAreaTopLeft.y = ARENA_CENTER - Size
    FightAreaBottomRight.x = ARENA_CENTER + Size
    FightAreaBottomRight.y = ARENA_CENTER + Size
End Sub

Private Sub AddItemToUser(ByVal UserIndex As Integer, ByVal ItemId As Integer, ByVal ItemCount As Integer)
    With UserList(UserIndex)
        Dim Slot As Integer
        For Slot = 1 To UBound(.invent.Object)
            If .invent.Object(Slot).ObjIndex = 0 Then
                .invent.Object(Slot).ObjIndex = ItemId
                .invent.Object(Slot).amount = ItemCount
                ' Merge oficial E5-9 (rescued from 3cdfc73a): filling an empty slot counts as one more item (the count drifted down).
                .invent.NroItems = .invent.NroItems + 1
                Exit Sub
            End If
        Next Slot
    End With
End Sub

Private Function TieneItemsRetenidos(ByVal UserId As Long) As Boolean
    On Error GoTo TieneItemsRetenidos_Err
    Dim i As Integer
    For i = 0 To SpawnedUserList.RegisteredUserCount - 1
        If SpawnedUserList.UserList(i).UserId = UserId Then
            TieneItemsRetenidos = True
            Exit Function
        End If
    Next i
    Exit Function
TieneItemsRetenidos_Err:
    Call TraceError(Err.Number, Err.Description, "DeathMatch.TieneItemsRetenidos", Erl)
End Function

Private Sub DevolverItemsRetenidos()
    ' Plan 05.002 wave 5. RemoveForbiddenItems ALSO takes the forbidden items out of the
    ' inventory of whoever carries them, so it cannot be swept over everybody: hence the
    ' SpawnedUserList filter before touching anyone. It only reaches players who are ONLINE;
    ' one who was offline at the time of the forcereset loses the items anyway (SpawnedUserList
    ' lives in memory). Closing that needs persisting the retention: out of scope here.
    On Error GoTo DevolverItemsRetenidos_Err
    Dim ui As Integer
    For ui = 1 To LastUser
        If SpawnedUserList.RegisteredUserCount = 0 Then Exit Sub
        If UserList(ui).flags.UserLogged Then
            If TieneItemsRetenidos(UserList(ui).Id) Then
                Call RemoveForbiddenItems(ui)
            End If
        End If
    Next ui
    Exit Sub
DevolverItemsRetenidos_Err:
    Call TraceError(Err.Number, Err.Description, "DeathMatch.DevolverItemsRetenidos", Erl)
End Sub

Private Sub RemoveForbiddenItems(ByVal UserIndex As Integer)
    Dim i As Integer
    Dim j As Integer
    With UserList(UserIndex)
        For i = 1 To UBound(.invent.Object)
            If IsForbidden(.invent.Object(i).ObjIndex) Then
                Call QuitarUserInvItem(UserIndex, i, .invent.Object(i).amount)
            End If
        Next i
        If .flags.ModificoInventario Then
            Call UpdateUserInv(True, UserIndex, 0)
        End If
        For i = 0 To SpawnedUserList.RegisteredUserCount - 1
            If SpawnedUserList.UserList(i).UserId = .Id Then
                Exit For
            End If
        Next i
        If i < SpawnedUserList.RegisteredUserCount Then
            For j = 0 To SpawnedUserList.UserList(i).RemovedItemCount - 1
                If SpawnedUserList.UserList(i).RemovedItems(j).ItemId > 0 Then
                    Call AddItemToUser(UserIndex, SpawnedUserList.UserList(i).RemovedItems(j).ItemId, SpawnedUserList.UserList(i).RemovedItems(j).ItemCount)
                End If
            Next j
            SpawnedUserList.UserList(i) = SpawnedUserList.UserList(SpawnedUserList.RegisteredUserCount - 1)
            SpawnedUserList.RegisteredUserCount = SpawnedUserList.RegisteredUserCount - 1
            Call UpdateUserInv(True, UserIndex, 0)
        End If
    End With
End Sub

Private Sub LimitFightArea()
    Dim x     As Integer
    Dim y     As Integer
    Dim MiObj As t_Obj
    MiObj.amount = 1
    MiObj.ObjIndex = RingLimiterHItemID
    Dim SpawnPos As t_WorldPos
    SpawnPos.Map = MapNumber
    Call UpdateFightAreaForPlayerCount
    For x = FightAreaTopLeft.x To FightAreaBottomRight.x
        SpawnPos.x = x
        SpawnPos.y = FightAreaTopLeft.y - 1
        Call TirarItemAlPiso(SpawnPos, MiObj, 0)
        SpawnPos.y = FightAreaBottomRight.y + 1
        Call TirarItemAlPiso(SpawnPos, MiObj, 0)
        Call BlockAndInform(MapNumber, x, FightAreaTopLeft.y - 1, 1)
        Call BlockAndInform(MapNumber, x, FightAreaBottomRight.y + 1, 1)
    Next x
    MiObj.ObjIndex = RingLimiterVItemID
    For y = FightAreaTopLeft.y To FightAreaBottomRight.y
        SpawnPos.x = FightAreaTopLeft.x - 1
        SpawnPos.y = y
        Call TirarItemAlPiso(SpawnPos, MiObj, 0)
        SpawnPos.x = FightAreaBottomRight.x + 1
        Call TirarItemAlPiso(SpawnPos, MiObj, 0)
        Call BlockAndInform(MapNumber, FightAreaTopLeft.x - 1, y, 1)
        Call BlockAndInform(MapNumber, FightAreaBottomRight.x + 1, y, 1)
    Next y
    MiObj.ObjIndex = RingLimiterTLItemID
    SpawnPos.x = FightAreaTopLeft.x - 1
    SpawnPos.y = FightAreaTopLeft.y - 1
    Call TirarItemAlPiso(SpawnPos, MiObj, 0)
    MiObj.ObjIndex = RingLimiterTRItemID
    SpawnPos.x = FightAreaBottomRight.x + 1
    SpawnPos.y = FightAreaTopLeft.y - 1
    Call TirarItemAlPiso(SpawnPos, MiObj, 0)
    MiObj.ObjIndex = RingLimiterBLItemID
    SpawnPos.x = FightAreaTopLeft.x - 1
    SpawnPos.y = FightAreaBottomRight.y + 1
    Call TirarItemAlPiso(SpawnPos, MiObj, 0)
    MiObj.ObjIndex = RingLimiterBRItemID
    SpawnPos.x = FightAreaBottomRight.x + 1
    SpawnPos.y = FightAreaBottomRight.y + 1
    Call TirarItemAlPiso(SpawnPos, MiObj, 0)
End Sub

Private Sub CloseScenario()
    On Error GoTo CloseScenario_Err:
    If m_Closed Then
        Call LogInfoServidor("Calling CloseScenario() but the Scenario was already closed")
        Exit Sub
    End If
    m_Closed = True
    Call ModLobby.ReturnAllPlayers(LobbyList(LobbyIndex))
    Set LobbyList(LobbyIndex).Scenario = Nothing
    Call ModLobby.UpdateLobbyState(LobbyList(LobbyIndex), e_LobbyState.UnInitilized)
    Call ClearMap
    If MapNumber > 0 Then
        Call ReleaseInstance(MapNumber)
        MapNumber = 0
        Call ReleaseLobby(LobbyIndex)
    End If
    Exit Sub
CloseScenario_Err:
    Call TraceError(Err.Number, Err.Description, "ScenarioHunt.CloseScenario ", Erl)
End Sub

Private Sub ClearMap()
    On Error GoTo ClearMap_Err:
    CustomScenarios.RemoveCustomScenario (MapNumber)
    CustomScenarios.RemoveUpdateScenario (UpdateIndex)
    MapInfo(MapNumber).DropItems = MapDropItems
    MapInfo(MapNumber).Seguro = PrevMapState
    MapInfo(MapNumber).SafeFightMap = SafeFigthState
    MapInfo(MapNumber).FriendlyFire = FriendlyFireState
    Dim i As Integer
    If FightAreaTopLeft.x < FightAreaBottomRight.x Then
        For i = FightAreaTopLeft.x - 1 To FightAreaBottomRight.x + 1
            Call BlockAndInform(MapNumber, i, FightAreaTopLeft.y - 1, 0)
            Call BlockAndInform(MapNumber, i, FightAreaBottomRight.y + 1, 0)
        Next i
        For i = FightAreaTopLeft.y To FightAreaBottomRight.y
            Call BlockAndInform(MapNumber, FightAreaTopLeft.x - 1, i, 0)
            Call BlockAndInform(MapNumber, FightAreaBottomRight.x + 1, i, 0)
        Next i
    End If
    Exit Sub
ClearMap_Err:
    Call TraceError(Err.Number, Err.Description, "ScenarioHunt.ClearMap", Erl)
End Sub

Private Function IsForbidden(ByVal ItemId As Integer) As Boolean
    Dim i As Integer
    If ItemId = 0 Then
        IsForbidden = False
        Exit Function
    End If
    For i = 0 To UBound(ForbbidenItemId) - 1
        If ForbbidenItemId(i) = ItemId Then
            IsForbidden = True
            Exit Function
        End If
    Next i
    IsForbidden = False
End Function

Public Sub IBaseScenario_SetLobbyIndex(ByVal value As Integer)
    LobbyIndex = value
    Call ConfigMapLobby
End Sub

Public Function IBaseScenario_GetScenarioName() As String
    IBaseScenario_GetScenarioName = "DeathMatch"
End Function

Public Sub IBaseScenario_BroadcastOpenScenario()
    'queda pendiente hacer un mensaje de broadcast de deathmatch
    Call SendData(SendTarget.ToAll, 0, PrepareMessageLocaleMsg(MsgDeathMatchInstructions, "", e_TextChannel.TEXTCHANNEL_EVENT, e_FontTypeNames.FONTTYPE_New_Eventos))
End Sub

Public Sub IBaseScenario_SendRules(ByVal UserIndex As Integer)
    Call SendData(SendTarget.ToIndex, UserIndex, PrepareMessageLocaleMsg(MsgDeathMathInstructions, "", e_TextChannel.TEXTCHANNEL_EVENT, e_FontTypeNames.FONTTYPE_New_Eventos))
End Sub

Public Function IBaseScenario_GetExtraInterfaces() As Long
    IBaseScenario_GetExtraInterfaces = 0
End Function

Public Sub IBaseScenario_Reset()
    ' Plan 05.002 wave 5 (Reset contract). It was EMPTY: /lobby forcereset left the scenario
    ' registered in CustomScenarioList and in the update list, with LobbyIndex pointing at a
    ' slot that now goes back to the pool. That object kept ticking and, once the pool reassigned
    ' the slot, wrote over somebody else's event.
    ' Unregistering from the tick ALWAYS goes, and apart from the map: with the instance heap
    ' exhausted MapNumber is -1 (InstanceManager.GetNextAvailableInstance), and ClearMap has no
    ' Resume Next, so if RemoveCustomScenario raised its RemoveUpdateScenario would not run.
    ' Staying in the tick is the one unacceptable failure here.
    ' Idempotent: RemoveUpdateScenario does nothing if the index is no longer active, and the
    ' slots start at 1, so UpdateIndex = 0 means "already released".
    On Error GoTo Reset_Err
    ' WillSummonPlayer EMPTIES the forbidden-item slots of the player and keeps them ONLY in
    ' memory (SpawnedUserList). RemoveForbiddenItems is the only thing that returns them, and
    ' with forcereset it did not run: the object died with the items inside. Definitive loss.
    Call DevolverItemsRetenidos
    If MapNumber > 0 Then
        Call ClearMap
        Call ReleaseInstance(MapNumber)
    End If
    If UpdateIndex > 0 Then
        Call CustomScenarios.RemoveUpdateScenario(UpdateIndex)
        UpdateIndex = 0
    End If
    MapNumber = 0
    Exit Sub
Reset_Err:
    Call TraceError(Err.Number, Err.Description, "DeathMatch.Reset", Erl)
End Sub

Public Function IBaseScenario_RequiresSpawn() As Boolean
    IBaseScenario_RequiresSpawn = False
End Function

Public Function IBaseScenario_ValidateUser(ByVal UserIndex As Integer) As Integer
End Function

Public Sub IBaseScenario_WillSummonPlayer(ByVal UserIndex As Integer)
    Dim SpawnPos As t_WorldPos
    SpawnPos.Map = MapNumber
    ' Plan 05.002 wave 5: the range was degenerate (min = max on both axes), so RandomNumber
    ' always returned 50 - MinArenaSize and EVERY summoned player landed on the same tile.
    ' FightArea cannot be used here: it is only computed in StartGame (LimitFightArea).
    SpawnPos.x = RandomNumber(50 - MinArenaSize, 50 + MinArenaSize)
    SpawnPos.y = RandomNumber(50 - MinArenaSize, 50 + MinArenaSize)
    LobbyList(LobbyIndex).SummonCoordinates = SpawnPos
    Call Board.AddPlayer(UserIndex)
    Dim UserItemInfo As t_UserItemInfo
    Dim i            As Integer
    With UserList(UserIndex)
        For i = 0 To SpawnedUserList.RegisteredUserCount - 1
            If SpawnedUserList.UserList(i).UserId = .Id Then
                Exit For
            End If
        Next i
        If i >= SpawnedUserList.RegisteredUserCount Then
            For i = 1 To UBound(.invent.Object)
                If IsForbidden(.invent.Object(i).ObjIndex) Then
                    UserItemInfo.RemovedItems(UserItemInfo.RemovedItemCount).ItemId = .invent.Object(i).ObjIndex
                    UserItemInfo.RemovedItems(UserItemInfo.RemovedItemCount).ItemCount = .invent.Object(i).amount
                    UserItemInfo.RemovedItemCount = UserItemInfo.RemovedItemCount + 1
                    .invent.Object(i).ObjIndex = 0
                    .invent.Object(i).amount = 0
                    .invent.Object(i).Equipped = 0
                End If
            Next i
            If UserItemInfo.RemovedItemCount > 0 Then
                SpawnedUserList.UserList(SpawnedUserList.RegisteredUserCount) = UserItemInfo
                SpawnedUserList.UserList(SpawnedUserList.RegisteredUserCount).UserId = .Id
                SpawnedUserList.RegisteredUserCount = SpawnedUserList.RegisteredUserCount + 1
                Call UpdateUserInv(True, UserIndex, 0)
            End If
        End If
    End With
End Sub

Public Sub IBaseScenario_UpdateLobbyState(ByVal oldState As e_LobbyState, ByRef NewState As e_LobbyState)
    If oldState = NewState Then
        Exit Sub
    End If
    If NewState = InProgress Then
        Call SetTimer(CountdownTimer, 1000)
    End If
    If NewState = Closed Then
        Call MatchCompleted
    End If
End Sub

Public Sub IBaseScenario_PlayerKillNpc(ByVal NpcIndex As Integer, ByVal UserIndex As Integer, ByVal SourceType As e_DamageSourceType, ByVal SourceIndex As Integer)
End Sub

Public Sub IBaseScenario_NPcKillPlayer(ByVal NpcIndex As Integer, ByVal UserIndex As Integer, ByVal SourceType As e_DamageSourceType, ByVal SourceIndex As Integer)
End Sub

Public Sub IBaseScenario_PlayerKillPlayer(ByVal killerIndex As Integer, ByVal deadIndex As Integer, ByVal SourceType As e_DamageSourceType, ByVal SourceIndex As Integer)
    Call Board.UpdatePlayerScore(deadIndex, -1)
    If killerIndex <> deadIndex Then
        If Board.UpdatePlayerScore(killerIndex, 3) >= TargetScore Then
            Call SendData(SendTarget.toMap, MapNumber, PrepareMessageLocaleMsg(MSG_TENEMOS_GANADOR_1889, vbNullString, e_TextChannel.TEXTCHANNEL_EVENT, e_FontTypeNames.FONTTYPE_New_Eventos)) 'Msg1889=¡Tenemos un ganador!
            Call MatchCompleted
            ' Plan 05.002 wave 5: without this cut, if the assist also crossed TargetScore with
            ' the same kill, MatchCompleted (and GiveRewards) ran a second time.
            Exit Sub
        End If
        If TicksElapsed(UserList(deadIndex).flags.LastAttackedByUserTime, GlobalFrameTime) < AssistDamageValidTime Then
            If IsValidUserRef(UserList(deadIndex).flags.LastAttacker) And UserList(deadIndex).flags.LastAttacker.ArrayIndex <> killerIndex Then
                If Board.UpdatePlayerScore(UserList(deadIndex).flags.LastAttacker.ArrayIndex, 1) >= TargetScore Then
                    Call SendData(SendTarget.toMap, MapNumber, PrepareMessageLocaleMsg(MSG_TENEMOS_GANADOR_1889, vbNullString, e_TextChannel.TEXTCHANNEL_EVENT, e_FontTypeNames.FONTTYPE_New_Eventos)) 'Msg1889=¡Tenemos un ganador!
                    Call MatchCompleted
                End If
            End If
        End If
    End If
End Sub

Public Sub IBaseScenario_Update()
    Dim nowRaw    As Long
    Dim frametime As Long
    nowRaw = GetTickCountRaw()
    frametime = TicksElapsedLong(LastFrameTime, nowRaw)
    LastFrameTime = nowRaw
    If LobbyList(LobbyIndex).State = e_LobbyState.InProgress Then
        If CountdownTimer.Occurrences < 10 Then
            If UpdateTime(CountdownTimer, frametime) Then
                If CountdownTimer.Occurrences >= 10 Then
                    Call StartGame
                Else
                    Call SendData(SendTarget.toMap, MapNumber, PrepareMessageLocaleMsg(MSG_MATANZA_INICIARA_MINUTOS, (10 - CountdownTimer.Occurrences), e_TextChannel.TEXTCHANNEL_EVENT, e_FontTypeNames.FONTTYPE_New_Eventos)) 'Msg1890=La matanza iniciará en ¬1 minutos.
                End If
            End If
            Exit Sub
        End If
        Call RespawnPlayers
        Call RespawnItems(frametime)
        ElapsedTime = ElapsedTime + frametime
        If ElapsedTime > MaxTime Then
            Call SendData(SendTarget.toMap, MapNumber, PrepareMessageLocaleMsg(MSG_ACABO_TIEMPO, vbNullString, e_TextChannel.TEXTCHANNEL_EVENT, e_FontTypeNames.FONTTYPE_New_Eventos)) 'Msg1881=¡Se acabó el tiempo!
            Call MatchCompleted
        Else
            If UpdateTime(BroadCastTimer, frametime) Then
                Call BroadcastPendingTime(frametime)
            End If
            If UpdateTime(ScoreBroadcastTimer, frametime) Then
                Call Board.PublishScoreboard(SendTarget.toMap, MapNumber, LobbyList(LobbyIndex), False)
            End If
        End If
    ElseIf LobbyList(LobbyIndex).State = e_LobbyState.Completed Then
        If CountdownTimer.Occurrences < 10 Then
            If UpdateTime(CountdownTimer, frametime) Then
                If CountdownTimer.Occurrences >= 10 Then
                    Call CloseScenario
                Else
                    Call SendData(SendTarget.toMap, MapNumber, PrepareMessageLocaleMsg(MSG_MAPA_CERRARA, 10 - CountdownTimer.Occurrences, e_TextChannel.TEXTCHANNEL_EVENT, e_FontTypeNames.FONTTYPE_New_Eventos)) 'Msg1882=El mapa se cerrará en ¬1
                End If
            End If
            Exit Sub
        End If
    ElseIf LobbyList(LobbyIndex).State = e_LobbyState.AcceptingPlayers Then
        Call UpdateWaitingForPlayers(frametime, LobbyList(LobbyIndex))
    ElseIf LobbyList(LobbyIndex).State = e_LobbyState.Closed Then
        Call CloseScenario
    End If
End Sub

Public Sub IBaseScenario_OnUserDisconnected(ByVal UserIndex As Integer)
    Call Board.DisconnectUser(UserIndex, UserList(UserIndex).Id)
    Call RemoveForbiddenItems(UserIndex)
End Sub

Public Sub IBaseScenario_OnUserReconnect(ByVal UserIndex As Integer)
    Call Board.RestoreDisconnectUser(UserIndex, UserList(UserIndex).Id)
End Sub

Private Sub StartGame()
    Call SetTimer(BroadCastTimer, 60000)
    Call SetTimer(ScoreBroadcastTimer, 20000)
    LastFrameTime = GetTickCountRaw()
    Call SendData(SendTarget.toMap, MapNumber, PrepareMessageLocaleMsg(MSG_INICIE_MASACRE, vbNullString, e_TextChannel.TEXTCHANNEL_EVENT, e_FontTypeNames.FONTTYPE_New_Eventos)) 'Msg1893=¡Que inicie la masacre!
    ElapsedTime = 0
    Call LimitFightArea
    Dim i As Integer
    For i = 0 To LobbyList(LobbyIndex).RegisteredPlayers - 1
        Dim SpawnPos As t_WorldPos
        SpawnPos.Map = MapNumber
        SpawnPos.x = RandomNumber(FightAreaTopLeft.x, FightAreaBottomRight.x)
        SpawnPos.y = RandomNumber(FightAreaTopLeft.y, FightAreaBottomRight.y)
        If LobbyList(LobbyIndex).Players(i).IsSummoned Then
            If IsValidUserRef(LobbyList(LobbyIndex).Players(i).User) Then
                Call WarpToLegalPos(LobbyList(LobbyIndex).Players(i).User.ArrayIndex, MapNumber, SpawnPos.x, SpawnPos.y, True, True)
            End If
        End If
    Next i
    Dim j             As Integer
    Dim InitialStacks As Integer
    For i = 0 To UBound(ItemsToSpawn) - 1
        InitialStacks = ItemsToSpawn(i).InitialStacks * LobbyList(LobbyIndex).RegisteredPlayers
        ' Plan 05.002 wave 5: it iterated 0 To InitialStacks, one stack too many per item. The
        ' .ini documents the semantics ("if Initial stack is 15 ... it will create 15 stacks")
        ' and RespawnItems does honor it by subtracting 1.
        For j = 1 To InitialStacks
            Call SpawnItem(ItemsToSpawn(i).ItemId, ItemsToSpawn(i).ItemCount)
        Next j
    Next i
    Call ConfigMapEvent
End Sub

Private Sub Respawn(ByVal player As Integer)
    Dim SpawnPos As t_WorldPos
    SpawnPos.Map = MapNumber
    SpawnPos.x = RandomNumber(FightAreaTopLeft.x, FightAreaBottomRight.x)
    SpawnPos.y = RandomNumber(FightAreaTopLeft.y, FightAreaBottomRight.y)
    Call WarpToLegalPos(player, MapNumber, SpawnPos.x, SpawnPos.y, True, True)
    Call RevivirUsuario(player)
    UserList(player).Counters.timeFx = 3
    Call SendData(SendTarget.ToPCAliveArea, player, PrepareMessageParticleFX(UserList(player).Char.charindex, e_ParticleEffects.Corazones, 100, False, , UserList(player).pos.x, _
            UserList(player).pos.y))
    Call SendData(SendTarget.ToPCAliveArea, player, PrepareMessagePlayWave("104", UserList(player).pos.x, UserList(player).pos.y))
End Sub

Private Sub MatchCompleted()
    ' Plan 05.002 wave 5: idempotent. Three paths call this (the score in PlayerKillPlayer, the
    ' timeout in Update and UpdateLobbyState(Closed) from CancelLobby) and none knows about
    ' the others. Running it twice paid out again over the remaining pool, repeated the global
    ' broadcast and restarted the close counter (SetTimer resets Occurrences = 0).
    ' The mark is the lobby state itself: the 'State = Completed' below runs BEFORE paying,
    ' so this also cuts a re-entry in the middle of GiveRewards.
    If LobbyList(LobbyIndex).State >= e_LobbyState.Completed Then
        Exit Sub
    End If
    MapInfo(MapNumber).Seguro = 1
    Call SetTimer(CountdownTimer, 1000)
    Dim i As Integer
    For i = 0 To LobbyList(LobbyIndex).RegisteredPlayers - 1
        If IsValidUserRef(LobbyList(LobbyIndex).Players(i).User) Then
            Call RemoveForbiddenItems(LobbyList(LobbyIndex).Players(i).User.ArrayIndex)
        End If
    Next i
    LobbyList(LobbyIndex).State = Completed
    ElapsedTime = MaxTime
    If Not LobbyList(LobbyIndex).Canceled Then
        Call Board.PublishScoreboard(SendTarget.toMap, MapNumber, LobbyList(LobbyIndex), True)
        Call GiveRewards
    End If
    Call CustomScenarios.ClearMap(MapNumber)
    MapInfo(MapNumber).Seguro = 1
    MapInfo(MapNumber).SafeFightMap = False
End Sub

Private Sub BroadcastPendingTime(ByVal frametime As Long)
    Dim pendingTime As Long
    'we add frame time here again so we round up
    pendingTime = (MaxTime - ElapsedTime + frametime) / 1000
    If pendingTime > MaxTime / 2000 Then
        Exit Sub
    ElseIf pendingTime >= 60 Then
        pendingTime = pendingTime / 60
        Call SendData(SendTarget.toMap, MapNumber, PrepareMessageLocaleMsg(MSG_QUEDAN_MINUTOS_1894, CStr(pendingTime), e_TextChannel.TEXTCHANNEL_EVENT, e_FontTypeNames.FONTTYPE_New_Eventos)) 'Msg1894=Quedan ¬1 minutos.
    ElseIf pendingTime <= 10 Then
        Call SendData(SendTarget.toMap, MapNumber, PrepareMessageConsoleMsg(pendingTime, e_TextChannel.TEXTCHANNEL_EVENT, e_FontTypeNames.FONTTYPE_New_Eventos))
    End If
    If pendingTime <= 1 Then
        Call SetTimer(BroadCastTimer, 1000)
    End If
End Sub

Private Sub RespawnPlayers()
    Dim key         As Variant
    Dim Keys        As Variant
    Dim currentTime As Long
    Dim RespawnInfo As clsRespawnInfo
    Dim i           As Integer
    currentTime = GetTickCountRaw()
    Keys = PlayerRespawn.Keys
    For Each key In Keys
        Set RespawnInfo = PlayerRespawn.Item(key)
        ' Plan 05.002 wave 2 (class B): if the slot is no longer the same player, the entry is
        ' orphaned (died and disconnected). Drop it without touching whoever inherits the slot.
        If UserList(key).VersionId <> RespawnInfo.UserSlotIteration Then
            Call PlayerRespawn.Remove(key)
        ElseIf TicksElapsed(RespawnInfo.RespawnTime, currentTime) > PlayerRespawnTime Then
            Call Respawn(key)
            For i = 0 To RespawnInfo.EquipedElementCount - 1
                Call EquiparInvItem(key, RespawnInfo.GetActiveSlot(i))
            Next i
            If RespawnInfo.HasPowerUp Then
                With UserList(key)
                    .Stats.UserAtributos(1) = RespawnInfo.Strength
                    .Stats.UserAtributos(2) = RespawnInfo.Agility
                    .flags.DuracionEfecto = RespawnInfo.PowerUpTime
                    Call WriteFYA(key)
                End With
            End If
            Call PlayerRespawn.Remove(key)
        End If
    Next key
End Sub

Private Sub RespawnItems(ByVal frametime As Long)
    Dim i             As Integer
    Dim j             As Integer
    Dim SpawnCount    As Integer
    Dim StackToCreate As Integer
    For i = 0 To UBound(ItemsToSpawn) - 1
        If UpdateTime(ItemsToSpawn(i).timer, frametime) Then
            ' Plan 05.002 wave 5: this was ABOVE the For with i uninitialized, so EVERY item
            ' respawned with the StackCount of item 0.
            StackToCreate = (ItemsToSpawn(i).StackCount * LobbyList(LobbyIndex).RegisteredPlayers) - 1
            For j = 0 To StackToCreate
                SpawnCount = ItemsToSpawn(i).ItemCount
                Call SpawnItem(ItemsToSpawn(i).ItemId, SpawnCount)
            Next j
        End If
    Next i
End Sub

Private Sub SpawnItem(ByVal ItemId As Integer, ByVal StackSize As Integer)
    Dim MiObj As t_Obj
    MiObj.amount = StackSize
    MiObj.ObjIndex = ItemId
    Dim SpawnPos As t_WorldPos
    SpawnPos.Map = MapNumber
    SpawnPos.x = RandomNumber(FightAreaTopLeft.x, FightAreaBottomRight.x)
    SpawnPos.y = RandomNumber(FightAreaTopLeft.y, FightAreaBottomRight.y)
    Call TirarItemAlPiso(SpawnPos, MiObj, 0)
End Sub

Private Sub ConfigMapEvent()
    MapInfo(MapNumber).Seguro = 0
    MapInfo(MapNumber).SinInviOcul = True
    MapInfo(MapNumber).SafeFightMap = True
    MapInfo(MapNumber).FriendlyFire = False
End Sub

Private Sub ConfigMapLobby()
    PrevMapState = MapInfo(MapNumber).Seguro
    MapDropItems = MapInfo(MapNumber).DropItems
    SafeFigthState = MapInfo(MapNumber).SafeFightMap
    FriendlyFireState = MapInfo(MapNumber).FriendlyFire
    MapInfo(MapNumber).Seguro = 1
    MapInfo(MapNumber).SinInviOcul = True
    MapInfo(MapNumber).DropItems = False
End Sub

Public Sub IBaseScenario_GetNextWaypointForNpc(ByVal NpcIndex As Integer, ByRef PosX As Integer, ByRef PosY As Integer)
End Sub

Public Sub IBaseScenario_NpcDie(ByVal NpcIndex)
End Sub

Public Sub IBaseScenario_UserDie(ByVal UserIndex)
    Dim RespawnInfo As clsRespawnInfo
    Set RespawnInfo = New clsRespawnInfo
    RespawnInfo.RespawnTime = GetTickCountRaw()
    With UserList(UserIndex)
        Dim i As Integer
        For i = LBound(.invent.Object) To UBound(.invent.Object)
            If .invent.Object(i).Equipped Then
                Call RespawnInfo.AddEquipedElement(i)
            End If
        Next i
        If .flags.TomoPocion Then
            RespawnInfo.HasPowerUp = True
            RespawnInfo.PowerUpTime = .flags.DuracionEfecto
            RespawnInfo.Strength = .Stats.UserAtributos(1)
            RespawnInfo.Agility = .Stats.UserAtributos(2)
        End If
    End With
    ' Plan 05.002 wave 2 (class B): store the slot IDENTITY, not just its number. The UserList
    ' slot is recycled between players: without this, if the dead player disconnects before
    ' reviving, the next one to inherit the slot was teleported to the arena, revived and had
    ' Strength/Agility overwritten. The field already existed and nobody used it.
    RespawnInfo.UserSlotIteration = UserList(UserIndex).VersionId
    Call PlayerRespawn.Add(UserIndex, RespawnInfo)
End Sub

Sub GiveRewards()
    On Error GoTo GiveRewards_Err:
    Dim Teams()         As String
    Dim Rewards(1 To 3) As Long
    Dim Reward          As Long
    Dim Ranking()       As e_Rank
    Dim RewardStr       As String
    Dim i               As Integer
    Dim j               As Integer
    If (LobbyList(LobbyIndex).TeamSize = 0) Then
        LobbyList(LobbyIndex).TeamSize = 1 'cero division check
    End If
    If (LobbyList(LobbyIndex).RegisteredPlayers / LobbyList(LobbyIndex).TeamSize) = 2 Then
        Rewards(1) = LobbyList(LobbyIndex).AvailableInscriptionMoney * 0.55
        Rewards(2) = LobbyList(LobbyIndex).AvailableInscriptionMoney * 0.35
    Else
        Rewards(1) = LobbyList(LobbyIndex).AvailableInscriptionMoney * 0.4
        Rewards(2) = LobbyList(LobbyIndex).AvailableInscriptionMoney * 0.3
        Rewards(3) = LobbyList(LobbyIndex).AvailableInscriptionMoney * 0.2
    End If
    Call SendData(SendTarget.ToAll, 0, PrepareMessageLocaleMsg(MsgMatchComplete, Me.IBaseScenario_GetScenarioName(), e_TextChannel.TEXTCHANNEL_EVENT, e_FontTypeNames.FONTTYPE_New_Eventos))
    If LobbyList(LobbyIndex).TeamSize > 1 Then
        ReDim Teams(0 To LobbyList(LobbyIndex).RegisteredPlayers / LobbyList(LobbyIndex).TeamSize) As String
        Ranking = Board.GetTeamRanking(LobbyList(LobbyIndex))
        For i = 0 To LobbyList(LobbyIndex).RegisteredPlayers - 1
            If IsValidUserRef(LobbyList(LobbyIndex).Players(i).User) Then
                Teams(LobbyList(LobbyIndex).Players(i).team) = Teams(LobbyList(LobbyIndex).Players(i).team) & UserList(LobbyList(LobbyIndex).Players(i).User.ArrayIndex).name & " "
            End If
        Next i
        For i = 1 To 3
            ' Plan 05.002 wave 5: GetTeamRanking returns rank(0 To TeamCount) -- 0 is a ghost
            ' team and SortRank orders from 1 up. With 2 teams (the normal case) UBound is 2 and
            ' Ranking(3) was subscript out of range: the handler silently aborted GiveRewards
            ' AFTER paying part. The cap of 3 stays because Rewards() only goes up to 3.
            If i > UBound(Ranking) Then Exit For
            If LobbyList(LobbyIndex).AvailableInscriptionMoney > 0 Then
                Reward = Rewards(i) / LobbyList(LobbyIndex).TeamSize
                For j = 0 To LobbyList(LobbyIndex).RegisteredPlayers - 1
                    If IsValidUserRef(LobbyList(LobbyIndex).Players(j).User) Then
                        If LobbyList(LobbyIndex).Players(j).team = Ranking(i).PlayerIndex Then
                            Call GiveGoldToPlayer(LobbyList(LobbyIndex), j, Reward)
                        End If
                    End If
                Next j
                RewardStr = ", ganaron " & PonerPuntos(Reward) & " Modenas de oro cada uno."
            End If
            Call SendData(SendTarget.ToAll, 0, PrepareMessageLocaleMsg(MSG_PUNTOS, i & "¬" & Teams(Ranking(i).PlayerIndex) & "¬" & Ranking(i).Score & "¬" & RewardStr, e_TextChannel.TEXTCHANNEL_EVENT, e_FontTypeNames.FONTTYPE_New_Eventos)) 'Msg1744=¬1) ¬2: ¬3 puntos¬4
        Next i
    Else
        Ranking = Board.GetRanking(3)
        For i = 0 To UBound(Ranking) - 1
            If LobbyList(LobbyIndex).AvailableInscriptionMoney > 0 Then
                For j = 0 To LobbyList(LobbyIndex).RegisteredPlayers - 1
                    If IsValidUserRef(LobbyList(LobbyIndex).Players(j).User) Then
                        If LobbyList(LobbyIndex).Players(j).User.ArrayIndex = Ranking(i).PlayerIndex Then
                            Call GiveGoldToPlayer(LobbyList(LobbyIndex), j, Rewards(i + 1))
                            Exit For
                        End If
                    End If
                Next j
                RewardStr = ", gano " & PonerPuntos(Rewards(i + 1)) & " Modenas de oro."
            End If
            If Ranking(i).PlayerIndex > 0 Then
                Call SendData(SendTarget.ToAll, 0, PrepareMessageLocaleMsg(MSG_PUNTOS_1824, (i + 1) & "¬" & UserList(Ranking(i).PlayerIndex).name & "¬" & Ranking(i).Score & "¬" & _
                        RewardStr, e_TextChannel.TEXTCHANNEL_EVENT, e_FontTypeNames.FONTTYPE_New_Eventos)) ' Msg1824=¬1) ¬2: ¬3 puntos¬4
            End If
        Next i
    End If
    Exit Sub
GiveRewards_Err:
    Call TraceError(Err.Number, Err.Description, "DeathMatch.GiveRewards ", Erl)
End Sub
