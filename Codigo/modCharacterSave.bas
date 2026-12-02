Attribute VB_Name = "modCharacterSave"
Option Explicit

' Character save: one save is ONE transaction on the main connection.
' While a save is being built (BeginCharacterSave), modDatabase.Execute and ExecutePreparedBankSave record their
' statements here instead of running them. CommitCharacterSave puts the batch in the queue and writes it right away.
' The queue keeps at most ONE pending batch per character: a newer batch for the same character is appended to the end
' of the pending one, in generation order. Every statement of a character save is an absolute value or a
' delete-and-reinsert of the character's own rows, so replaying a whole batch leaves the same result.
' Any error inside a transaction closes and reopens the main connection (that undoes the open transaction).
' Busy database: the batch stays queued and is retried. Any other error: the batch is written to a text file under
' Logs\GuardadosFallidos\, removed from the queue, and the online character is marked as fully changed.
' A character with a pending batch cannot be loaded (CharacterSaveFinished).

' Retry interval after a failed round: 2 s, doubled on every consecutive failed round, capped
Private Const RETRY_INTERVAL_MS       As Long = 2000
Private Const RETRY_MAX_INTERVAL_MS   As Long = 30000
Private Const RETRY_BACKOFF_FACTOR    As Long = 2
' While the saves keep failing, the CRITICO line is repeated this often
Private Const CRITICAL_LOG_INTERVAL_MS As Long = 300000
' A batch that keeps failing (busy or unavailable) for longer than this is written to a file and removed from the queue
Private Const ESCALATE_AFTER_MS       As Long = 900000
Private Const SHUTDOWN_LIMIT_MS       As Long = 10000
Private Const SHUTDOWN_SLEEP_MS       As Long = 250
' Pending entry that holds the server's own writes (not a character): never blocks a login
Private Const SERVER_WRITES_ID        As Long = 0
Private Const INITIAL_PARAM_CAPACITY  As Long = 32
Private Const LOGS_FOLDER             As String = "\Logs"
Private Const FAILED_SAVES_FOLDER     As String = "\Logs\GuardadosFallidos\"
Private Const BLOCKED_FILE_NAME       As String = "bloqueados.txt"
Private Const ERR_NOT_FOUND_FILE      As Long = 53
Private Const ERR_NOT_FOUND_PATH      As Long = 76

Private Enum e_SaveResult
    eSaveWritten = 0
    eSaveBusy = 1
    eSaveBadBatch = 2
    eSaveDatabaseUnavailable = 3
End Enum

Private Type t_SaveStatement
    Sql As String
    Params() As Variant
    ParamCount As Long
End Type

Private Type t_SaveBatch
    UserId As Long
    Statements() As t_SaveStatement
    StatementCount As Long
    Attempts As Long
    LastError As String
    FailedStatement As Long
    HasFailed As Boolean
    FirstFailTick As Long
    DoneCount As Long
    HeadIndex As Long
    HeadFirstFail As Long
End Type

Private m_Recording       As Boolean
Private m_Current         As t_SaveBatch
Private m_Pending()       As t_SaveBatch
Private m_PendingCount    As Long
Private m_Flushing        As Boolean
Private m_LastRetry       As Long
Private m_RetryIntervalMs As Long
Private m_FailedRounds    As Long
Private m_LastCriticalLog As Long
Private m_LastReconnect   As Long
Private m_ConnectionDown  As Boolean
Private m_LastFailureText As String
Private m_DiscardedUserId As Long
Private m_FileSequence    As Long
Private m_Blocked         As Collection

Public Sub BeginCharacterSave(ByVal UserId As Long)
    Dim emptyBatch As t_SaveBatch
    If m_Recording Then
        Call LogDatabaseError("BeginCharacterSave: a save was left open and was discarded. char_id=" & m_Current.UserId)
    End If
    m_Current = emptyBatch
    m_Current.UserId = UserId
    m_Recording = True
End Sub

Public Function IsRecordingCharacterSave() As Boolean
    IsRecordingCharacterSave = m_Recording
End Function

' Arguments: the same values Execute receives (single values or arrays of values). Everything is copied.
Public Sub RecordSaveStatement(ByVal Text As String, ByVal Arguments As Variant)
    Dim statement As t_SaveStatement
    statement = BuildStatement(Text, Arguments)
    Call AddStatement(m_Current, statement)
End Sub

Private Function BuildStatement(ByVal Text As String, ByVal Arguments As Variant) As t_SaveStatement
    Dim Argument  As Variant
    Dim Inner     As Variant
    Dim statement As t_SaveStatement
    statement.Sql = Text
    For Each Argument In Arguments
        If IsArray(Argument) Then
            For Each Inner In Argument
                Call AppendParam(statement, Inner)
            Next Inner
        Else
            Call AppendParam(statement, Argument)
        End If
    Next Argument
    BuildStatement = statement
End Function

Private Sub AppendParam(ByRef statement As t_SaveStatement, ByVal value As Variant)
    If statement.ParamCount = 0 Then
        ReDim statement.Params(0 To INITIAL_PARAM_CAPACITY - 1)
    ElseIf statement.ParamCount > UBound(statement.Params) Then
        ReDim Preserve statement.Params(0 To UBound(statement.Params) * 2 + 1)
    End If
    statement.Params(statement.ParamCount) = value
    statement.ParamCount = statement.ParamCount + 1
End Sub

Private Sub AddStatement(ByRef batch As t_SaveBatch, ByRef statement As t_SaveStatement)
    If batch.StatementCount = 0 Then
        ReDim batch.Statements(1 To 1)
    Else
        ReDim Preserve batch.Statements(1 To batch.StatementCount + 1)
    End If
    batch.StatementCount = batch.StatementCount + 1
    batch.Statements(batch.StatementCount) = statement
End Sub

' Appends every statement of source to the end of target, keeping the order.
Private Sub AppendBatch(ByRef target As t_SaveBatch, ByRef source As t_SaveBatch)
    Dim i As Long
    For i = 1 To source.StatementCount
        Call AddStatement(target, source.Statements(i))
    Next i
End Sub

' Closes the batch, queues it and tries to write the queue. False only when the batch of this character was discarded
' as bad (the character snapshot is already marked as changed, so the caller must not refresh it).
Public Function CommitCharacterSave() As Boolean
    Dim UserId     As Long
    Dim index      As Long
    Dim emptyBatch As t_SaveBatch
    CommitCharacterSave = True
    If Not m_Recording Then Exit Function
    m_Recording = False
    UserId = m_Current.UserId
    m_DiscardedUserId = 0
    If m_Current.StatementCount > 0 Then
        index = FindPending(UserId)
        If index = 0 Then
            Call AddPending(m_Current)
        Else
            Call AppendBatch(m_Pending(index), m_Current)
        End If
        m_Current = emptyBatch
        Call FlushPendingSavesIfDue
    End If
    m_Current = emptyBatch
    CommitCharacterSave = (m_DiscardedUserId <> UserId)
End Function

' The batch could not be built: no part is saved.
Public Sub AbortCharacterSave()
    Dim emptyBatch As t_SaveBatch
    If m_Recording Then
        Call LogDatabaseError("AbortCharacterSave: no part was saved. char_id=" & m_Current.UserId)
    End If
    m_Recording = False
    m_Current = emptyBatch
End Sub

Private Sub AddPending(ByRef batch As t_SaveBatch)
    If m_PendingCount = 0 Then
        ReDim m_Pending(1 To 1)
    Else
        ReDim Preserve m_Pending(1 To m_PendingCount + 1)
    End If
    m_Pending(m_PendingCount + 1) = batch
    m_PendingCount = m_PendingCount + 1
End Sub

Private Function FindPending(ByVal UserId As Long) As Long
    Dim i As Long
    For i = 1 To m_PendingCount
        If m_Pending(i).UserId = UserId Then
            FindPending = i
            Exit Function
        End If
    Next i
End Function

Public Function HasPendingSave(ByVal UserId As Long) As Boolean
    HasPendingSave = (FindPending(UserId) > 0)
End Function

Public Function HasAnyPendingSave() As Boolean
    HasAnyPendingSave = (m_PendingCount > 0)
End Function

' Before loading a character: if it has something pending, try it now. False = it cannot be loaded yet.
' Also False while the server's own writes (entry 0) are waiting: one of them may be a relative write for this character.
Public Function CharacterSaveFinished(ByVal UserId As Long) As Boolean
    If HasPendingSave(UserId) Or HasPendingSave(SERVER_WRITES_ID) Then Call FlushPendingSavesIfDue
    CharacterSaveFinished = Not (HasPendingSave(UserId) Or HasPendingSave(SERVER_WRITES_ID))
End Function

' A write that must run after the pending batch of the same character (relative values, rows the batch rewrites).
' Tries to flush first. True = the statement was appended to the pending batch and runs with it.
' False = nothing pending anymore: the caller runs the statement normally.
Public Function AppendToPendingSave(ByVal UserId As Long, ByVal Text As String, ByVal Arguments As Variant) As Boolean
    On Error GoTo AppendToPendingSave_Err
    Dim index     As Long
    Dim statement As t_SaveStatement
    If m_PendingCount = 0 Then Exit Function
    If FindPending(UserId) = 0 Then Exit Function
    Call FlushPendingSavesIfDue
    index = FindPending(UserId)
    If index = 0 Then Exit Function
    statement = BuildStatement(Text, Arguments)
    Call AddStatement(m_Pending(index), statement)
    AppendToPendingSave = True
    Exit Function
AppendToPendingSave_Err:
    Call LogDatabaseError("AppendToPendingSave: " & Err.Number & " - " & Err.Description & " char_id=" & UserId)
    AppendToPendingSave = False
End Function

' Called every tick: keeps the main connection alive and retries the queue when the retry interval has elapsed.
Public Sub MaybeFlushPendingSaves()
    Dim nowRaw As Long
    nowRaw = GetTickCountRaw()
    Call EnsureConnection(nowRaw)
    If m_PendingCount = 0 Then
        If m_FailedRounds > 0 Then Call RegisterRecovery
        Exit Sub
    End If
    If TicksElapsed(m_LastRetry, nowRaw) < CurrentRetryInterval() Then Exit Sub
    Call FlushPendingSaves
End Sub

Private Function CurrentRetryInterval() As Long
    If m_FailedRounds = 0 Then
        CurrentRetryInterval = RETRY_INTERVAL_MS
    Else
        CurrentRetryInterval = m_RetryIntervalMs
    End If
End Function

Private Function IsConnectionUsable() As Boolean
    If Connection Is Nothing Then Exit Function
    IsConnectionUsable = (Connection.State <> adStateClosed)
End Function

' Reopens a missing or closed main connection, at most once per retry interval. A reopen that works right away is silent;
' one CRITICO line per outage and one line on recovery.
Private Sub EnsureConnection(ByVal nowRaw As Long)
    If IsConnectionUsable() Then
        If m_ConnectionDown Then
            m_ConnectionDown = False
            Call LogDatabaseError("Main database connection recovered. queued=" & m_PendingCount)
        End If
        Exit Sub
    End If
    If TicksElapsed(m_LastReconnect, nowRaw) < CurrentRetryInterval() Then Exit Sub
    m_LastReconnect = nowRaw
    If Database_Reopen(Not m_ConnectionDown) Then
        If m_ConnectionDown Then
            m_ConnectionDown = False
            Call LogDatabaseError("Main database connection recovered. queued=" & m_PendingCount)
        End If
        Exit Sub
    End If
    If Not m_ConnectionDown Then
        m_ConnectionDown = True
        Call LogDatabaseError("CRITICO: the main database connection is not available. queued=" & m_PendingCount)
    End If
End Sub

' For Query and Execute: True when the main connection can be used. If it is missing or closed, one throttled reopen
' attempt is made (so callers do not log an error per call during an outage).
Public Function EnsureDatabaseConnection() As Boolean
    If Not IsConnectionUsable() Then Call EnsureConnection(GetTickCountRaw())
    EnsureDatabaseConnection = IsConnectionUsable()
End Function

' Writes the queue unless the saves are failing and the backoff interval has not elapsed yet (the caller then sees the
' batch still pending). Without a failure in progress it always tries, so a normal save is written right away.
Private Sub FlushPendingSavesIfDue()
    If m_FailedRounds > 0 Then
        If TicksElapsed(m_LastRetry, GetTickCountRaw()) < m_RetryIntervalMs Then Exit Sub
    End If
    Call FlushPendingSaves
End Sub

' Server shutdown: empty the queue for at most SHUTDOWN_LIMIT_MS. What is left is written to a file and its character is
' blocked (the id goes to bloqueados.txt) until the batch is applied by hand.
Public Sub FinishPendingSavesOnShutdown()
    Dim startTick As Long
    startTick = GetTickCountRaw()
    Do While m_PendingCount > 0
        Call FlushPendingSaves
        If m_PendingCount = 0 Then Exit Do
        If TicksElapsed(startTick, GetTickCountRaw()) > SHUTDOWN_LIMIT_MS Then Exit Do
        Call Sleep(SHUTDOWN_SLEEP_MS)
    Loop
    Do While m_PendingCount > 0
        Call DiscardBatch(1, True)
    Loop
End Sub

' Writes the queue in order. A bad batch is discarded and the next ones go on. If the database is busy or unavailable the
' round stops (the rest would fail too, and each attempt can wait for the connection timeout) and the retry interval grows.
Private Sub FlushPendingSaves()
    On Error GoTo FlushPendingSaves_Err
    Dim i          As Long
    Dim Result     As e_SaveResult
    Dim stopResult As e_SaveResult
    Dim stopped    As Boolean
    If m_Flushing Then Exit Sub
    m_Flushing = True
    i = 1
    Do While i <= m_PendingCount
        If m_Pending(i).UserId = SERVER_WRITES_ID Then
            Result = WriteServerWrites(m_Pending(i))
        Else
            Result = WriteBatch(m_Pending(i))
        End If
        If Result = eSaveWritten Then
            Call RemovePending(i)
        ElseIf Result = eSaveBadBatch Then
            Call DiscardBatch(i, False)
        Else
            stopped = True
            stopResult = Result
            If m_Pending(i).UserId = SERVER_WRITES_ID Then
                ' Entry 0 escalates one statement at a time inside WriteServerWrites
            ElseIf Not m_Pending(i).HasFailed Then
                m_Pending(i).HasFailed = True
                m_Pending(i).FirstFailTick = GetTickCountRaw()
            ElseIf TicksElapsed(m_Pending(i).FirstFailTick, GetTickCountRaw()) > ESCALATE_AFTER_MS Then
                Call EscalateBatch(i)
            End If
            Exit Do
        End If
    Loop
    ' At the end: if the database is slow to answer, the next attempt waits the full interval
    m_LastRetry = GetTickCountRaw()
    If stopped Then
        Call RegisterFailedRound(stopResult)
    ElseIf m_FailedRounds > 0 Then
        Call RegisterRecovery
    End If
    m_Flushing = False
    Exit Sub
FlushPendingSaves_Err:
    m_Flushing = False
    m_LastRetry = GetTickCountRaw()
    m_LastFailureText = "unexpected error in FlushPendingSaves: " & Err.Number & " - " & Err.Description
    Call RegisterFailedRound(eSaveDatabaseUnavailable)
End Sub

' A batch that has been failing for too long: offline character = file plus blocked list, online character = file plus
' the next save writes every part again.
Private Sub EscalateBatch(ByVal index As Long)
    Dim UserId As Long
    UserId = m_Pending(index).UserId
    m_Pending(index).LastError = "escalated: failing for more than " & (ESCALATE_AFTER_MS \ 60000) & " minutes. " & m_LastFailureText
    Call DiscardBatch(index, Not IsCharacterOnline(UserId))
End Sub

Private Function IsCharacterOnline(ByVal UserId As Long) As Boolean
    Dim i As Long
    For i = 1 To LastUser
        If UserList(i).flags.UserLogged Then
            If UserList(i).Id = UserId Then
                IsCharacterOnline = True
                Exit Function
            End If
        End If
    Next i
End Function

Private Sub RegisterFailedRound(ByVal Result As e_SaveResult)
    Dim nowRaw As Long
    Dim reason As String
    nowRaw = GetTickCountRaw()
    m_FailedRounds = m_FailedRounds + 1
    If m_FailedRounds = 1 Then
        m_RetryIntervalMs = RETRY_INTERVAL_MS
    ElseIf m_RetryIntervalMs < RETRY_MAX_INTERVAL_MS Then
        m_RetryIntervalMs = m_RetryIntervalMs * RETRY_BACKOFF_FACTOR
        If m_RetryIntervalMs > RETRY_MAX_INTERVAL_MS Then m_RetryIntervalMs = RETRY_MAX_INTERVAL_MS
    End If
    If Result = eSaveDatabaseUnavailable Then
        reason = "database unavailable"
    Else
        reason = "database busy"
    End If
    If m_FailedRounds = 1 Or TicksElapsed(m_LastCriticalLog, nowRaw) >= CRITICAL_LOG_INTERVAL_MS Then
        m_LastCriticalLog = nowRaw
        Call LogDatabaseError("CRITICO: character saves are not being written (" & reason & "). queued=" & m_PendingCount & _
                              " failed_rounds=" & m_FailedRounds & " next_retry_ms=" & m_RetryIntervalMs & ". " & m_LastFailureText)
    End If
End Sub

Private Sub RegisterRecovery()
    Call LogDatabaseError("Character saves recovered after " & m_FailedRounds & " failed rounds. queued=" & m_PendingCount)
    m_FailedRounds = 0
    m_RetryIntervalMs = RETRY_INTERVAL_MS
    m_LastFailureText = vbNullString
End Sub

Private Sub RemovePending(ByVal index As Long)
    Dim i As Long
    For i = index To m_PendingCount - 1
        m_Pending(i) = m_Pending(i + 1)
    Next i
    m_PendingCount = m_PendingCount - 1
    If m_PendingCount = 0 Then
        Erase m_Pending
    Else
        ReDim Preserve m_Pending(1 To m_PendingCount)
    End If
End Sub

Private Function WriteBatch(ByRef batch As t_SaveBatch) As e_SaveResult
    On Error GoTo WriteBatch_Err
    Dim i    As Long
    Dim kind As e_DbErrorKind
    i = 0
    ' No usable connection: the batch is not touched, the round stops
    If Not IsConnectionUsable() Then
        If Not Database_Reopen(False) Then
            m_LastFailureText = "main connection is not available"
            WriteBatch = eSaveDatabaseUnavailable
            Exit Function
        End If
    End If
    Call ExecuteControl("BEGIN IMMEDIATE")
    For i = 1 To batch.StatementCount
        Call ExecuteRecorded(batch.Statements(i).Sql, batch.Statements(i).Params, batch.Statements(i).ParamCount)
    Next i
    Call ExecuteControl("COMMIT")
    If batch.Attempts > 0 Then
        Call LogDatabaseError("Save written after " & batch.Attempts & " failed attempts. char_id=" & batch.UserId)
    End If
    WriteBatch = eSaveWritten
    Exit Function

WriteBatch_Err:
    ' The driver errors are read BEFORE the reopen (reopening clears them)
    batch.LastError = CaptureDatabaseError(kind)
    batch.FailedStatement = i
    m_LastFailureText = "char_id=" & batch.UserId & " statement=" & i & " of " & batch.StatementCount & ". " & batch.LastError
    ' Never rely on ROLLBACK: closing the connection undoes whatever is open
    If Not Database_Reopen(False) Then
        WriteBatch = eSaveDatabaseUnavailable
        Exit Function
    End If
    If kind = eDbErrUnavailable Then
        WriteBatch = eSaveDatabaseUnavailable
    ElseIf kind = eDbErrBusy Then
        batch.Attempts = batch.Attempts + 1
        WriteBatch = eSaveBusy
    Else
        batch.Attempts = batch.Attempts + 1
        WriteBatch = eSaveBadBatch
    End If
End Function

' The server's own writes (tokens, last ip, ...) are independent of each other: they run one by one, without a transaction.
' A busy or unavailable database stops the round and keeps the position (DoneCount); a clear data error drops only that
' statement, into a file.
Private Function WriteServerWrites(ByRef batch As t_SaveBatch) As e_SaveResult
    On Error GoTo WriteServerWrites_Err
    Dim i          As Long
    Dim kind       As e_DbErrorKind
    Dim errorText  As String
    If Not IsConnectionUsable() Then
        If Not Database_Reopen(False) Then
            m_LastFailureText = "main connection is not available"
            WriteServerWrites = eSaveDatabaseUnavailable
            Exit Function
        End If
    End If
    i = batch.DoneCount + 1
    Do While i <= batch.StatementCount
        On Error Resume Next
        Call ExecuteRecorded(batch.Statements(i).Sql, batch.Statements(i).Params, batch.Statements(i).ParamCount)
        If Err.Number <> 0 Then
            errorText = CaptureDatabaseError(kind)
            On Error GoTo WriteServerWrites_Err
            m_LastFailureText = "server write " & i & " of " & batch.StatementCount & ". " & errorText
            If kind = eDbErrBad Then
                Call DiscardServerStatement(batch, i, errorText)
                batch.DoneCount = i
                i = i + 1
            ElseIf HeadFailureExpired(batch, i) Then
                ' This statement keeps failing: only it is dropped (file + CRITICO), the rest of the entry goes on
                Call DiscardServerStatement(batch, i, "escalated: failing for more than " & (ESCALATE_AFTER_MS \ 60000) & " minutes. " & errorText)
                batch.DoneCount = i
                i = i + 1
            ElseIf kind = eDbErrUnavailable Then
                Call Database_Reopen(False)
                WriteServerWrites = eSaveDatabaseUnavailable
                Exit Function
            Else
                WriteServerWrites = eSaveBusy
                Exit Function
            End If
        Else
            On Error GoTo WriteServerWrites_Err
            batch.DoneCount = i
            i = i + 1
        End If
    Loop
    WriteServerWrites = eSaveWritten
    Exit Function
WriteServerWrites_Err:
    errorText = CaptureDatabaseError(kind)
    m_LastFailureText = "unexpected error in WriteServerWrites: " & errorText
    ' A pure VB or data error on the head statement: that statement is dropped, the rest stays queued
    If kind = eDbErrBad And batch.DoneCount < batch.StatementCount Then
        Call DiscardServerStatement(batch, batch.DoneCount + 1, errorText)
        batch.DoneCount = batch.DoneCount + 1
    End If
    WriteServerWrites = eSaveBusy
End Function

' True when statement index of entry 0 has been failing (busy or unavailable) for more than ESCALATE_AFTER_MS.
' A new head statement restarts the clock.
Private Function HeadFailureExpired(ByRef batch As t_SaveBatch, ByVal index As Long) As Boolean
    If batch.HeadIndex <> index Then
        batch.HeadIndex = index
        batch.HeadFirstFail = GetTickCountRaw()
        Exit Function
    End If
    HeadFailureExpired = (TicksElapsed(batch.HeadFirstFail, GetTickCountRaw()) > ESCALATE_AFTER_MS)
End Function

Private Sub DiscardServerStatement(ByRef batch As t_SaveBatch, ByVal index As Long, ByVal errorText As String)
    Dim oneStatement As t_SaveBatch
    Dim saved        As Boolean
    oneStatement.UserId = SERVER_WRITES_ID
    Call AddStatement(oneStatement, batch.Statements(index))
    oneStatement.LastError = errorText
    saved = WriteFailedBatchFile(oneStatement)
    Call LogDatabaseError("CRITICO: a server write was discarded (data error). file_written=" & saved & ". " & errorText & " | " & batch.Statements(index).Sql)
End Sub

' True when a server write must be queued instead of run now: the saves are failing, server writes are already waiting
' (to keep their order), or there is no usable connection.
Public Function ShouldQueueServerWrite() As Boolean
    If m_FailedRounds > 0 Or HasPendingSave(SERVER_WRITES_ID) Then
        ShouldQueueServerWrite = True
    Else
        ShouldQueueServerWrite = Not EnsureDatabaseConnection()
    End If
End Function

Public Function QueueServerWrite(ByVal Text As String, ByVal Arguments As Variant) As Boolean
    On Error GoTo QueueServerWrite_Err
    Dim index      As Long
    Dim statement  As t_SaveStatement
    Dim newBatch   As t_SaveBatch
    statement = BuildStatement(Text, Arguments)
    index = FindPending(SERVER_WRITES_ID)
    If index = 0 Then
        newBatch.UserId = SERVER_WRITES_ID
        Call AddPending(newBatch)
        index = m_PendingCount
    End If
    Call AddStatement(m_Pending(index), statement)
    QueueServerWrite = True
    Exit Function
QueueServerWrite_Err:
    Call LogDatabaseError("QueueServerWrite: " & Err.Number & " - " & Err.Description & " | " & Text)
    QueueServerWrite = False
End Function

' Removes a batch that cannot be written from the queue, leaving it in a text file.
Private Sub DiscardBatch(ByVal index As Long, ByVal blockCharacter As Boolean)
    Dim UserId As Long
    Dim saved  As Boolean
    UserId = m_Pending(index).UserId
    saved = WriteFailedBatchFile(m_Pending(index))
    Call LogDatabaseError("CRITICO: save discarded. char_id=" & UserId & " statements=" & m_Pending(index).StatementCount & _
                          " attempts=" & m_Pending(index).Attempts & " file_written=" & saved & " blocked=" & blockCharacter & ". " & m_Pending(index).LastError)
    If blockCharacter And UserId > SERVER_WRITES_ID Then Call AddBlockedCharacter(UserId)
    m_DiscardedUserId = UserId
    Call RemovePending(index)
    If Not blockCharacter And UserId > SERVER_WRITES_ID Then Call InvalidateOnlineCharacter(UserId)
End Sub

' The next save of an online character writes every part again.
Private Sub InvalidateOnlineCharacter(ByVal UserId As Long)
    Dim i As Long
    For i = 1 To LastUser
        If UserList(i).flags.UserLogged Then
            If UserList(i).Id = UserId Then Call InvalidateUserPersistSnapshot(i)
        End If
    Next i
End Sub

Private Sub EnsureFailedSavesFolder()
    On Error Resume Next
    Call MkDir(App.Path & LOGS_FOLDER)
    Call MkDir(Left$(App.Path & FAILED_SAVES_FOLDER, Len(App.Path & FAILED_SAVES_FOLDER) - 1))
End Sub

Private Function WriteFailedBatchFile(ByRef batch As t_SaveBatch) As Boolean
    On Error GoTo WriteFailedBatchFile_Err
    Dim filePath   As String
    Dim fileNumber As Integer
    Dim i          As Long
    Dim j          As Long
    Call EnsureFailedSavesFolder
    m_FileSequence = m_FileSequence + 1
    filePath = App.Path & FAILED_SAVES_FOLDER & "guardado_" & Format$(Now, "yyyymmdd") & "-" & Format$(Now, "hhnnss") & "_char" & batch.UserId & "_" & m_FileSequence & ".txt"
    fileNumber = FreeFile
    Open filePath For Output As #fileNumber
    Print #fileNumber, "char_id=" & batch.UserId
    Print #fileNumber, "statements=" & batch.StatementCount & " attempts=" & batch.Attempts & " failed_statement=" & batch.FailedStatement
    Print #fileNumber, "error=" & Replace(Replace(batch.LastError, vbCr, " "), vbLf, " ")
    For i = batch.DoneCount + 1 To batch.StatementCount
        Print #fileNumber, "SQL " & i & ": " & Replace(Replace(batch.Statements(i).Sql, vbCr, " "), vbLf, " ")
        For j = 0 To batch.Statements(i).ParamCount - 1
            Print #fileNumber, "  param " & j & " [VarType=" & VarType(batch.Statements(i).Params(j)) & "]: " & DescribeParam(batch.Statements(i).Params(j))
        Next j
    Next i
    Close #fileNumber
    WriteFailedBatchFile = True
    Exit Function
WriteFailedBatchFile_Err:
    Call LogDatabaseError("CRITICO: could not write the failed save file. char_id=" & batch.UserId & ". " & Err.Number & " - " & Err.Description)
    On Error Resume Next
    Close #fileNumber
End Function

Private Function DescribeParam(ByVal value As Variant) As String
    On Error GoTo DescribeParam_Err
    If IsNull(value) Then
        DescribeParam = "NULL"
    ElseIf IsEmpty(value) Then
        DescribeParam = "EMPTY"
    Else
        DescribeParam = Replace(Replace(CStr(value), vbCr, "\r"), vbLf, "\n")
    End If
    Exit Function
DescribeParam_Err:
    DescribeParam = "<unreadable>"
End Function

' Characters whose last save could not be completed when the server closed. They cannot log in until the batch file is
' applied by hand and the id is removed from bloqueados.txt.
Public Sub LoadBlockedCharacterSaves()
    On Error GoTo LoadBlockedCharacterSaves_Err
    Dim fileNumber As Integer
    Dim textLine   As String
    Dim UserId     As Long
    Set m_Blocked = New Collection
    fileNumber = FreeFile
    Open App.Path & FAILED_SAVES_FOLDER & BLOCKED_FILE_NAME For Input As #fileNumber
    Do While Not EOF(fileNumber)
        Line Input #fileNumber, textLine
        UserId = CLng(val(Trim$(textLine)))
        If UserId > 0 Then Call AddBlockedToSet(UserId)
    Loop
    Close #fileNumber
    If m_Blocked.Count > 0 Then
        Call LogDatabaseError("CRITICO: " & m_Blocked.Count & " characters are blocked because their last save was not completed (see Logs\GuardadosFallidos).")
    End If
    Exit Sub
LoadBlockedCharacterSaves_Err:
    If Err.Number <> ERR_NOT_FOUND_FILE And Err.Number <> ERR_NOT_FOUND_PATH Then
        Call LogDatabaseError("LoadBlockedCharacterSaves: " & Err.Number & " - " & Err.Description)
    End If
    On Error Resume Next
    Close #fileNumber
End Sub

Public Function IsCharacterSaveBlocked(ByVal UserId As Long) As Boolean
    Dim marker As Boolean
    If m_Blocked Is Nothing Then Exit Function
    On Error Resume Next
    Err.Clear
    marker = m_Blocked.Item(CStr(UserId))
    IsCharacterSaveBlocked = (Err.Number = 0)
End Function

Private Sub AddBlockedToSet(ByVal UserId As Long)
    If m_Blocked Is Nothing Then Set m_Blocked = New Collection
    On Error Resume Next
    Call m_Blocked.Add(True, CStr(UserId))
End Sub

Private Sub AddBlockedCharacter(ByVal UserId As Long)
    On Error GoTo AddBlockedCharacter_Err
    Dim fileNumber As Integer
    If IsCharacterSaveBlocked(UserId) Then Exit Sub
    Call AddBlockedToSet(UserId)
    Call EnsureFailedSavesFolder
    fileNumber = FreeFile
    Open App.Path & FAILED_SAVES_FOLDER & BLOCKED_FILE_NAME For Append As #fileNumber
    Print #fileNumber, CStr(UserId)
    Close #fileNumber
    Exit Sub
AddBlockedCharacter_Err:
    Call LogDatabaseError("CRITICO: could not record the blocked character. char_id=" & UserId & ". " & Err.Number & " - " & Err.Description)
    On Error Resume Next
    Close #fileNumber
End Sub
