Attribute VB_Name = "ModPhoenix"
' Argentum 20 Game Server
'
'    Copyright (C) 2026 Noland Studios LTD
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
Option Explicit

Public PhoenixMapPool() As Integer
Public Const PHOENIX_NPC_INDEX = 1373

Private Const PHOENIX_BROADCAST_MSG_ID      As Long = 2159
Private Const PHOENIX_SPAWN_X               As Byte = 50
Private Const PHOENIX_SPAWN_Y               As Byte = 50
Private Const PHOENIX_SPAWN_RETRY_MS        As Long = 60000
Private Const PHOENIX_SPAWN_TRIES           As Integer = 10
Private Const PHOENIX_MIN_SPAWN_DELAY_MS    As Long = 60000

Private PhoenixSpawnPosition                As t_WorldPos
Private m_PhoenixPoolLoaded                 As Boolean
Private m_PhoenixNpcIndex                   As Integer
Private m_PhoenixDelayStartTick             As Long
Private m_PhoenixNextSpawnDelayMs           As Long
Private m_PhoenixSpawnFailLogged            As Boolean

Public Sub MaybeSpawnFenix()
    On Error GoTo MaybeSpawnFenix_Err
    If Not m_PhoenixPoolLoaded Then Exit Sub
    If m_PhoenixNpcIndex <> 0 Then Exit Sub
    Dim nowRaw As Long
    nowRaw = GetTickCountRaw()
    If TicksElapsed(m_PhoenixDelayStartTick, nowRaw) < m_PhoenixNextSpawnDelayMs Then Exit Sub
    Dim PerformanceTimer As Long
    Call PerformanceTestStart(PerformanceTimer)
    Dim spawnedNpcIndex As Integer
    Dim attempt         As Integer
    ' Plan 28.002: mapa al azar de PhoenixMapPool.dat (generado por tools/fenix_pool.py). Si un mapa no da tile legal
    ' (ClosestLegalPos devuelve 0), se prueba otro en la misma pasada.
    For attempt = 1 To PHOENIX_SPAWN_TRIES
        PhoenixSpawnPosition.Map = PhoenixMapPool(RandomNumber(LBound(PhoenixMapPool), UBound(PhoenixMapPool)))
        If PhoenixSpawnPosition.Map >= 1 And PhoenixSpawnPosition.Map <= NumMaps Then
            spawnedNpcIndex = SpawnNpc(PHOENIX_NPC_INDEX, PhoenixSpawnPosition, True, False, False, 0, SND_WARP)
            If spawnedNpcIndex <> 0 Then Exit For
        End If
    Next attempt
    If spawnedNpcIndex <> 0 Then
        NpcList(spawnedNpcIndex).flags.Respawn = 1
        NpcList(spawnedNpcIndex).Contadores.IntervaloRespawn = 0
        m_PhoenixNpcIndex = spawnedNpcIndex
        m_PhoenixSpawnFailLogged = False
        Call modSendData.SendData(ToAll, 0, PrepareMessageLocaleMsg(PHOENIX_BROADCAST_MSG_ID, vbNullString, e_TextChannel.TEXTCHANNEL_FACTION, e_FontTypeNames.FONTTYPE_CITIZEN))
        Call modSendData.SendData(ToAll, 0, PrepareMessagePlayWave(e_SoundEffects.PhoenixRebirth, NO_3D_SOUND, NO_3D_SOUND, False, 0))
    Else
        ' Un solo log por ciclo de reintentos (se reintenta cada minuto hasta que haya lugar)
        If Not m_PhoenixSpawnFailLogged Then
            Call LogError("ModPhoenix: no se pudo spawnear el fenix en el mapa " & PhoenixSpawnPosition.Map)
            m_PhoenixSpawnFailLogged = True
        End If
        m_PhoenixDelayStartTick = nowRaw
        m_PhoenixNextSpawnDelayMs = PHOENIX_SPAWN_RETRY_MS
    End If
    Call PerformTimeLimitCheck(PerformanceTimer, "ModPhoenix.MaybeSpawnFenix", 100)
    Exit Sub
MaybeSpawnFenix_Err:
    Call TraceError(Err.Number, Err.Description, "ModPhoenix.MaybeSpawnFenix", Erl)
End Sub

Public Sub LoadPhoenixModule()
    On Error GoTo LoadPhoenixModule_Err
    m_PhoenixPoolLoaded = False
    m_PhoenixNpcIndex = 0
    m_PhoenixSpawnFailLogged = False
    Call ScheduleNextPhoenixSpawn
    If Not FileExist(DatPath & "PhoenixMapPool.dat", vbArchive) Then
        Debug.Assert False
        Call LogError("Missing file PhoenixMapPool.Dat")
        Exit Sub
    End If
    Dim IniFile         As clsIniManager
    Dim maxPhoenixMaps  As Integer
    Dim mapSlot         As Integer
    Set IniFile = New clsIniManager
    Call IniFile.Initialize(DatPath & "PhoenixMapPool.dat")
    MaxPhoenixMaps = val(IniFile.GetValue("INIT", "MaxPhoenixMaps"))
    If maxPhoenixMaps < 1 Then
        Call LogError("PhoenixMapPool.dat: MaxPhoenixMaps invalido, el fenix queda deshabilitado")
        Set IniFile = Nothing
        Exit Sub
    End If
    ReDim PhoenixMapPool(1 To maxPhoenixMaps)
    For mapSlot = 1 To maxPhoenixMaps
        PhoenixMapPool(mapSlot) = CInt(val(IniFile.GetValue("Maps", "Map" & mapSlot)))
    Next mapSlot
    Set IniFile = Nothing
    PhoenixSpawnPosition.x = PHOENIX_SPAWN_X
    PhoenixSpawnPosition.y = PHOENIX_SPAWN_Y
    m_PhoenixPoolLoaded = True
    Exit Sub
LoadPhoenixModule_Err:
    Call TraceError(Err.Number, Err.Description, "ModPhoenix.LoadPhoenixModule", Erl)
End Sub

Public Sub OnPhoenixRemoved(ByVal NpcIndex As Integer)
    On Error GoTo OnPhoenixRemoved_Err
    If m_PhoenixNpcIndex = 0 Then Exit Sub
    If NpcIndex <> m_PhoenixNpcIndex Then Exit Sub
    m_PhoenixNpcIndex = 0
    Call ScheduleNextPhoenixSpawn
    Exit Sub
OnPhoenixRemoved_Err:
    Call TraceError(Err.Number, Err.Description, "ModPhoenix.OnPhoenixRemoved", Erl)
End Sub

Private Sub ScheduleNextPhoenixSpawn()
    On Error GoTo ScheduleNextPhoenixSpawn_Err
    Dim jitterMs As Long
    Dim delayMs  As Long
    jitterMs = IntervalPhoenixSpawnJitter
    If jitterMs < 0 Then jitterMs = 0
    If jitterMs > IntervalPhoenixSpawn Then jitterMs = IntervalPhoenixSpawn
    delayMs = IntervalPhoenixSpawn + RandomNumber(-jitterMs, jitterMs)
    If delayMs < PHOENIX_MIN_SPAWN_DELAY_MS Then delayMs = PHOENIX_MIN_SPAWN_DELAY_MS
    m_PhoenixDelayStartTick = GetTickCountRaw()
    m_PhoenixNextSpawnDelayMs = delayMs
    Exit Sub
ScheduleNextPhoenixSpawn_Err:
    Call TraceError(Err.Number, Err.Description, "ModPhoenix.ScheduleNextPhoenixSpawn", Erl)
End Sub
