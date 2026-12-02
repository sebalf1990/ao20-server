Attribute VB_Name = "Database"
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
Public Const DatabaseFileName = "Database.db"

' Bank save prepared command cache (one per async connection)
Private BankSaveCmdInit As Boolean

' While True, Execute and Query raise their errors instead of swallowing them (explicit transactions that must be all or nothing)
Private DatabaseStrict As Boolean

' Wait this long for a locked database before failing (the busy_timeout pragma is ignored by this ODBC driver)
Private Const DATABASE_BUSY_TIMEOUT_MS As Long = 250
Private Const ERR_STRICT_EXECUTE As Long = vbObjectError + 2

' How a database error is handled (see CaptureDatabaseError)
Public Enum e_DbErrorKind
    eDbErrBad = 0
    eDbErrBusy = 1
    eDbErrUnavailable = 2
End Enum

Private Const ERR_OBJECT_NOT_SET     As Long = 91
Private Const ERR_OBJECT_CLOSED      As Long = 3704
Private Const ERR_CONNECTION_CLOSED  As Long = 3709
' ADO reports a failed provider call (including a busy SQLite database) with this generic number and text
Private Const ERR_GENERIC_PROVIDER   As Long = -2147467259
Private Const SQLITE_BUSY            As Long = 5
' A Query that fails busy is retried in place for up to this long (the connection timeout is short)
Private Const QUERY_BUSY_RETRY_MS    As Long = 2000
Private Const QUERY_RETRY_SLEEP_MS   As Long = 25
Private Const SQLITE_LOCKED          As Long = 6
Private BankSaveCmd()   As ADODB.Command

' Opens the async ADO connection pool used by non-blocking Execute operations.
' These are real ADODB connections (Connection_async), not VB6-managed worker threads/queues.
' Execute dispatches work to this pool with adAsyncExecute so the caller can avoid blocking.
Public Sub Database_Connect_Async()
    On Error GoTo Database_Connect_AsyncErr
    Dim ConnectionID As String
    If Len(Database_Source) <> 0 Then
        ConnectionID = "DATA SOURCE=" & Database_Source & ";"
    Else
        ConnectionID = "DRIVER={SQLite3 ODBC Driver};DATABASE=" & App.Path & "\Database.db"
    End If
    Dim i As Byte
    For i = 1 To MAX_ASYNC
        Set Connection_async(i) = New ADODB.Connection
        Connection_async(i).CursorLocation = adUseClient
        Connection_async(i).ConnectionString = ConnectionID
        Call Connection_async(i).Open
        ' SQLite enforces foreign keys per connection, so enable cascades immediately after opening each ADO connection.
        Call Connection_async(i).Execute("PRAGMA foreign_keys = ON")
    Next i
    Current_async = 1
    Set Builder = New cStringBuilder
    Exit Sub
Database_Connect_AsyncErr:
    Call LogDatabaseError("Database Error: " & Err.Number & " - " & Err.Description & " - Database_Connect_Async")
End Sub

' Opens the main synchronous ADO connection used by blocking query helpers.
' Query/Invoke run on this single Connection and the caller waits for provider completion.
Public Sub Database_Connect()
    On Error GoTo Database_Connect_Err
    Dim ConnectionID As String
    ConnectionID = BuildMainConnectionString()
    Set Connection = New ADODB.Connection
    Connection.CursorLocation = adUseClient
    Connection.ConnectionString = ConnectionID
    Set Builder = New cStringBuilder
    On Error GoTo Database_Connect_Err
    Call Connection.Open
    ' SQLite enforces foreign keys per connection, so enable cascades immediately after opening the ADO connection.
    Call Connection.Execute("PRAGMA foreign_keys = ON")
    Exit Sub
Database_Connect_Err:
    Call LogDatabaseError("Database Error: " & Err.Number & " - " & Err.Description & " - Database_Connect")
End Sub

' Connection string of the main connection. Only the DRIVER= form gets the busy timeout.
Private Function BuildMainConnectionString() As String
    If Len(Database_Source) <> 0 Then
        BuildMainConnectionString = "DATA SOURCE=" & Database_Source & ";"
    Else
        BuildMainConnectionString = "DRIVER={SQLite3 ODBC Driver};DATABASE=" & App.Path & "\" & DatabaseFileName & ";Timeout=" & DATABASE_BUSY_TIMEOUT_MS
    End If
End Function

' Closes and opens the main connection again. Closing it undoes any transaction that was left open.
Public Function Database_Reopen(Optional ByVal LogFailure As Boolean = True) As Boolean
    On Error Resume Next
    If Not Connection Is Nothing Then
        If Connection.State <> adStateClosed Then Call Connection.Close
    End If
    Set Connection = Nothing
    Err.Clear
    On Error GoTo Database_Reopen_Err
    Set Connection = New ADODB.Connection
    Connection.CursorLocation = adUseClient
    Connection.ConnectionString = BuildMainConnectionString()
    Call Connection.Open
    Call Connection.Execute("PRAGMA foreign_keys = ON")
    Database_Reopen = True
    Exit Function
Database_Reopen_Err:
    If LogFailure Then Call LogDatabaseError("Database Error: " & Err.Number & " - " & Err.Description & " - Database_Reopen")
    Database_Reopen = False
End Function

' See DatabaseStrict.
Public Sub SetDatabaseStrict(ByVal Enabled As Boolean)
    DatabaseStrict = Enabled
End Sub

' Call it FIRST in an error handler of a database call, before any reopen (reopening clears Connection.Errors).
' Returns the ADO error plus every driver error (native code, SQL state, text) for the logs, and classifies it:
'   unavailable: no usable connection, or ADO error 91 / 3704 / 3709.
'   bad: a clear data error (constraint, syntax, datatype mismatch, missing table or column, foreign key), or a pure VB
'        error (no driver error at all, e.g. a type mismatch building a parameter).
'   busy: SQLite code 5 or 6, the texts "database is locked" / "database table is locked" / "database is busy", a
'         transaction left open, the generic provider failure with no readable driver error, or a driver error that is
'         not recognised (never discard on what cannot be read).
' Connection.Errors is cleared before every command, so only the errors of the failed command are read.
Public Function CaptureDatabaseError(ByRef Kind As e_DbErrorKind) As String
    Dim errNumber      As Long
    Dim errText        As String
    Dim driverText     As String
    Dim fullText       As String
    Dim lowerText      As String
    Dim sawDriverError As Boolean
    Dim sawBusy        As Boolean
    Dim unavailable    As Boolean
    Dim j              As Long
    Dim driverItem     As ADODB.Error
    errNumber = Err.Number
    errText = errNumber & " - " & Err.Description
    On Error Resume Next
    unavailable = (errNumber = ERR_OBJECT_NOT_SET) Or (errNumber = ERR_OBJECT_CLOSED) Or (errNumber = ERR_CONNECTION_CLOSED)
    If Connection Is Nothing Then
        unavailable = True
    ElseIf Connection.State = adStateClosed Then
        unavailable = True
    Else
        For j = 0 To Connection.Errors.Count - 1
            Err.Clear
            Set driverItem = Connection.Errors(j)
            If Err.Number = 0 Then
                sawDriverError = True
                driverText = driverText & " | native=" & driverItem.NativeError & " state=" & driverItem.SQLState & " " & driverItem.Description
                If driverItem.NativeError = SQLITE_BUSY Or driverItem.NativeError = SQLITE_LOCKED Then sawBusy = True
            End If
        Next j
    End If
    Err.Clear
    fullText = errText & driverText
    lowerText = LCase$(fullText)
    If InStr(1, lowerText, "database is locked", vbBinaryCompare) > 0 Then sawBusy = True
    If InStr(1, lowerText, "database table is locked", vbBinaryCompare) > 0 Then sawBusy = True
    If InStr(1, lowerText, "database is busy", vbBinaryCompare) > 0 Then sawBusy = True
    If InStr(1, lowerText, "within a transaction", vbBinaryCompare) > 0 Then sawBusy = True
    If unavailable Then
        Kind = eDbErrUnavailable
    ElseIf IsClearDataError(lowerText) Then
        Kind = eDbErrBad
    ElseIf sawBusy Then
        Kind = eDbErrBusy
    ElseIf errNumber = ERR_GENERIC_PROVIDER And Not sawDriverError Then
        Kind = eDbErrBusy
    ElseIf Not sawDriverError Then
        Kind = eDbErrBad
    Else
        Kind = eDbErrBusy
    End If
    CaptureDatabaseError = fullText
End Function

Private Function IsClearDataError(ByVal lowerText As String) As Boolean
    IsClearDataError = (InStr(1, lowerText, "constraint", vbBinaryCompare) > 0) _
                       Or (InStr(1, lowerText, "syntax error", vbBinaryCompare) > 0) _
                       Or (InStr(1, lowerText, "datatype mismatch", vbBinaryCompare) > 0) _
                       Or (InStr(1, lowerText, "no such table", vbBinaryCompare) > 0) _
                       Or (InStr(1, lowerText, "no such column", vbBinaryCompare) > 0) _
                       Or (InStr(1, lowerText, "has no column", vbBinaryCompare) > 0) _
                       Or (InStr(1, lowerText, "foreign key", vbBinaryCompare) > 0) _
                       Or (InStr(1, lowerText, "too many sql variables", vbBinaryCompare) > 0)
End Function

Public Sub Database_Close()
    On Error GoTo Database_Close_Err
    If Connection.State <> adStateClosed Then
        Call Connection.Close
    End If
    Set Connection = Nothing
    Exit Sub
Database_Close_Err:
    Call LogDatabaseError("Unable to close Mysql Database: " & Err.Number & " - " & Err.Description)
End Sub

' Blocking SQL text interface.
' Runs on the main synchronous Connection (Set Command.ActiveConnection: it is the same connection an open
' transaction lives on) and does not return until ADO/provider finishes the call.
' The recordset is client-side (the connection uses adUseClient): it is fully fetched when Query returns, so another
' Query can run while the caller still iterates it.
' Use for immediate-result flows (reads/lookups/load-time validations) where completion is required now.
Public Function Query(ByVal Text As String, ParamArray Arguments() As Variant) As ADODB.Recordset
    On Error GoTo Query_Err
    Dim Command        As New ADODB.Command
    Dim Argument       As Variant
    Dim queryStartTick As Long
    ' Missing or closed connection: one throttled reopen attempt, no error log per call (strict mode lets it fail)
    If Not EnsureDatabaseConnection() Then
        DBError = "database unavailable"
        If Not DatabaseStrict Then Exit Function
    End If
    Set Command.ActiveConnection = Connection
    Command.CommandText = Text
    Command.CommandType = adCmdText
    Command.Prepared = True
    For Each Argument In Arguments
        If (IsArray(Argument)) Then
            Dim Inner As Variant
            For Each Inner In Argument
                Command.Parameters.Append CreateParameter(Inner, adParamInput)
            Next Inner
        Else
            Command.Parameters.Append CreateParameter(Argument, adParamInput)
        End If
    Next Argument
    ' Statistics
    If frmMain.chkLogDbPerfomance.value = 1 Then
        Call GetElapsedTime
    End If
    queryStartTick = GetTickCountRaw()
QueryRetry:
    Connection.Errors.Clear
    Set Query = Command.Execute()
    ' Statistics
    If frmMain.chkLogDbPerfomance.value = 1 Then
        Call LogPerformance("Query: " & Text & vbNewLine & " - Tiempo transcurrido: " & Round(GetElapsedTime(), 1) & " ms" & vbNewLine)
    End If
    Exit Function
Query_Err:
    Debug.Assert False
    Dim queryErrNumber      As Long
    Dim queryErrDescription As String
    Dim queryErrText        As String
    Dim queryErrKind        As e_DbErrorKind
    queryErrNumber = Err.Number
    queryErrDescription = Err.Description
    queryErrText = CaptureDatabaseError(queryErrKind)
    ' Busy: run the same command again in place until QUERY_BUSY_RETRY_MS has passed, then fail as before
    If queryErrKind = eDbErrBusy And Not DatabaseStrict Then
        If TicksElapsed(queryStartTick, GetTickCountRaw()) < QUERY_BUSY_RETRY_MS Then
            Call Sleep(QUERY_RETRY_SLEEP_MS)
            Resume QueryRetry
        End If
    End If
    DBError = queryErrText
    Call LogDatabaseError("Database Error: " & queryErrText & " - " & vbCrLf & Text)
    If DatabaseStrict Then Err.Raise queryErrNumber, "modDatabase.Query", queryErrDescription
End Function

' SQL text interface for write-style persistence paths.
' Runs synchronously on the main Connection: when it returns, the statement is complete (or failed).
' During a character save (modCharacterSave) the statement is recorded in the batch instead of being run.
' Errors are logged and swallowed (returns False), except while recording or in strict mode, where they are raised.
Public Function Execute(ByVal Text As String, ParamArray Arguments() As Variant) As Boolean
    On Error GoTo Execute_Err
    Dim recorded As Variant
    Dim Command  As New ADODB.Command
    Dim Argument As Variant
    ' Durante el guardado de un personaje la sentencia se anota y va en la transaccion (modCharacterSave)
    If IsRecordingCharacterSave() Then
        recorded = Arguments
        Call RecordSaveStatement(Text, recorded)
        Execute = True
        Exit Function
    End If
    ' Database busy, failing or without connection: the write is queued with the saves (modCharacterSave) and runs there
    ' in order. Strict mode (explicit transaction) runs it now and lets it fail.
    If Not DatabaseStrict Then
        If ShouldQueueServerWrite() Then
            recorded = Arguments
            Execute = QueueServerWrite(Text, recorded)
            Exit Function
        End If
    End If
    Set Command.ActiveConnection = Connection
    Command.CommandText = Text
    Command.CommandType = adCmdText
    Command.Prepared = True
    For Each Argument In Arguments
        If (IsArray(Argument)) Then
            Dim Inner As Variant
            For Each Inner In Argument
                Command.Parameters.Append CreateParameter(Inner, adParamInput)
            Next Inner
        Else
            Command.Parameters.Append CreateParameter(Argument, adParamInput)
        End If
    Next Argument
    If frmMain.chkLogDbPerfomance.value = 1 Then
        Call GetElapsedTime
    End If
    Connection.Errors.Clear
    Call Command.Execute(, , adExecuteNoRecords)
    If frmMain.chkLogDbPerfomance.value = 1 Then
        Call LogPerformance("Execute: " & Text & vbNewLine & " - Tiempo transcurrido: " & Round(GetElapsedTime(), 1) & " ms" & vbNewLine)
    End If
    Execute = True
    Exit Function
Execute_Err:
    Debug.Assert False
    Dim executeErrNumber      As Long
    Dim executeErrDescription As String
    Dim executeErrText        As String
    Dim executeErrKind        As e_DbErrorKind
    Dim queuedArguments       As Variant
    executeErrNumber = Err.Number
    executeErrDescription = Err.Description
    executeErrText = CaptureDatabaseError(executeErrKind)
    If (executeErrNumber <> 0) Then
        Call LogDatabaseError("Database Error: " & executeErrText & " - " & vbCrLf & Text)
    End If
    ' A save with a missing part cannot be written: the error reaches whoever is building it.
    ' Execute never opens a transaction itself, so a failure here leaves nothing open.
    If IsRecordingCharacterSave() Or DatabaseStrict Then
        If executeErrNumber = 0 Then executeErrNumber = ERR_STRICT_EXECUTE
        Err.Raise executeErrNumber, "modDatabase.Execute", executeErrDescription
    ElseIf executeErrKind <> eDbErrBad Then
        ' Busy or unavailable: the write is not lost, it is queued and retried
        queuedArguments = Arguments
        Execute = QueueServerWrite(Text, queuedArguments)
    End If
End Function

' Para modCharacterSave: sin manejo de errores a proposito, los recibe quien maneja la transaccion.
Public Sub ExecuteControl(ByVal Text As String)
    Connection.Errors.Clear
    Call Connection.Execute(Text, , adCmdText + adExecuteNoRecords)
End Sub

Public Sub ExecuteRecorded(ByVal Text As String, ByRef Params() As Variant, ByVal ParamCount As Long)
    Dim Command As New ADODB.Command
    Dim i       As Long
    Set Command.ActiveConnection = Connection
    Command.CommandText = Text
    Command.CommandType = adCmdText
    Command.Prepared = True
    For i = 0 To ParamCount - 1
        Command.Parameters.Append CreateParameter(Params(i), adParamInput)
    Next i
    Connection.Errors.Clear
    Call Command.Execute(, , adExecuteNoRecords)
End Sub

' Write on the rows of one character (relative values, or rows its save batch rewrites).
' If the character has a pending save batch, the statement is appended to it so it runs AFTER the batch.
' Otherwise it runs now, like Execute.
Public Function ExecuteForCharacter(ByVal CharId As Long, ByVal Text As String, ParamArray Arguments() As Variant) As Boolean
    On Error GoTo ExecuteForCharacter_Err
    Dim argumentList As Variant
    argumentList = Arguments
    If CharId > 0 And Not IsRecordingCharacterSave() Then
        If AppendToPendingSave(CharId, Text, argumentList) Then
            ExecuteForCharacter = True
            Exit Function
        End If
    End If
    ExecuteForCharacter = Execute(Text, argumentList)
    Exit Function
ExecuteForCharacter_Err:
    Call LogDatabaseError("Error in ExecuteForCharacter. char_id=" & CharId & ". " & Err.Number & " - " & Err.Description)
End Function

' Same as ExecuteForCharacter for callers that only know the character name. The id is looked up only when
' some save is pending, so the normal case costs nothing extra.
Public Function ExecuteForCharacterName(ByVal CharName As String, ByVal Text As String, ParamArray Arguments() As Variant) As Boolean
    On Error GoTo ExecuteForCharacterName_Err
    Dim argumentList As Variant
    Dim CharId       As Long
    Dim RS           As ADODB.Recordset
    argumentList = Arguments
    If HasAnyPendingSave() And Not IsRecordingCharacterSave() Then
        Set RS = Query("SELECT id FROM user WHERE UPPER(name) = ? AND deleted = 0;", UCase$(CharName))
        If RS Is Nothing Then
            Call LogDatabaseError("ExecuteForCharacterName: the character id lookup failed, the write is not ordered after the character's pending save. UserName: " & CharName)
        ElseIf Not RS.EOF Then
            CharId = CLng(RS!Id)
        End If
        If CharId > 0 Then
            If AppendToPendingSave(CharId, Text, argumentList) Then
                ExecuteForCharacterName = True
                Exit Function
            End If
        End If
    End If
    ExecuteForCharacterName = Execute(Text, argumentList)
    Exit Function
ExecuteForCharacterName_Err:
    Call LogDatabaseError("Error in ExecuteForCharacterName. UserName: " & CharName & ". " & Err.Number & " - " & Err.Description)
End Function


Public Sub PreparePreparedCommands()
    On Error GoTo PreparePreparedCommandsErr

    If BankSaveCmdInit Then Exit Sub

    Dim connIdx As Byte
    Dim slot    As Long
    ReDim BankSaveCmd(1 To MAX_ASYNC)

    For connIdx = 1 To MAX_ASYNC
        Set BankSaveCmd(connIdx) = New ADODB.Command
        Set BankSaveCmd(connIdx).ActiveConnection = Connection_async(connIdx)
        BankSaveCmd(connIdx).CommandType = adCmdText
        BankSaveCmd(connIdx).CommandText = QUERY_SAVE_BANCOINV
        BankSaveCmd(connIdx).Prepared = True

        For slot = 1 To MAX_BANCOINVENTORY_SLOTS
            BankSaveCmd(connIdx).Parameters.Append BankSaveCmd(connIdx).CreateParameter(, adInteger, adParamInput)
            BankSaveCmd(connIdx).Parameters.Append BankSaveCmd(connIdx).CreateParameter(, adInteger, adParamInput)
            BankSaveCmd(connIdx).Parameters.Append BankSaveCmd(connIdx).CreateParameter(, adInteger, adParamInput)
            BankSaveCmd(connIdx).Parameters.Append BankSaveCmd(connIdx).CreateParameter(, adInteger, adParamInput)
            BankSaveCmd(connIdx).Parameters.Append BankSaveCmd(connIdx).CreateParameter(, adLongVarChar, adParamInput, 2048)
        Next slot
    Next connIdx

    BankSaveCmdInit = True
    Exit Sub

PreparePreparedCommandsErr:
    BankSaveCmdInit = False
    Call LogDatabaseError("Database Error: " & Err.Number & " - " & Err.Description & " - PreparePreparedCommands")
End Sub

Public Function ExecutePreparedBankSave(ByRef Params() As Variant) As Boolean
    ExecutePreparedBankSave = Execute(QUERY_SAVE_BANCOINV, Params)
End Function

' Blocking stored-procedure interface.
' Like Query, this uses the main synchronous Connection and waits for DB/provider completion.
' Use when the caller needs returned data or immediate completion guarantees before continuing.
Public Function Invoke(ByVal Procedure As String, ParamArray Arguments() As Variant) As ADODB.Recordset
    Dim Command  As New ADODB.Command
    Dim Argument As Variant
    Dim Affected As Long
    Set Command.ActiveConnection = Connection
    Command.CommandText = Procedure
    Command.CommandType = adCmdStoredProc
    Command.Prepared = True
    For Each Argument In Arguments
        If (IsArray(Argument)) Then
            Dim Inner As Variant
            For Each Inner In Argument
                Command.Parameters.Append CreateParameter(Inner, adParamInput)
            Next Inner
        Else
            Command.Parameters.Append CreateParameter(Argument, adParamInput)
        End If
    Next Argument
    On Error GoTo Execute_Err
    ' Statistics
    If frmMain.chkLogDbPerfomance.value = 1 Then
        Call GetElapsedTime
    End If
    Set Invoke = Command.Execute()
    If (Not Invoke Is Nothing And Invoke.EOF) Then
        Set Invoke = Nothing
    End If
    ' Statistics
    If frmMain.chkLogDbPerfomance.value = 1 Then
        Call LogPerformance("Invoke: " & Procedure & vbNewLine & " - Tiempo transcurrido: " & Round(GetElapsedTime(), 1) & " ms" & vbNewLine)
    End If
Execute_Err:
    If (Err.Number <> 0) Then
        Call LogDatabaseError("Database Error: " & Err.Number & " - " & Err.Description)
    End If
End Function

Private Function CreateParameter(ByVal value As Variant, ByVal Direction As ADODB.ParameterDirectionEnum) As ADODB.Parameter
    Set CreateParameter = New ADODB.Parameter
    CreateParameter.Direction = Direction
    Select Case VarType(value)
        Case VbVarType.vbString
            CreateParameter.Type = adBSTR
            CreateParameter.Size = Len(value)
            CreateParameter.value = CStr(value)
        Case VbVarType.vbDecimal
            CreateParameter.Type = adInteger
            CreateParameter.value = CLng(value)
        Case VbVarType.vbByte:
            CreateParameter.Type = adTinyInt
            CreateParameter.value = CByte(value)
        Case VbVarType.vbInteger
            CreateParameter.Type = adSmallInt
            CreateParameter.value = CInt(value)
        Case VbVarType.vbLong
            CreateParameter.Type = adInteger
            CreateParameter.value = CLng(value)
        Case VbVarType.vbBoolean
            CreateParameter.Type = adBoolean
            CreateParameter.value = CBool(value)
        Case VbVarType.vbSingle
            CreateParameter.Type = adSingle
            CreateParameter.value = CSng(value)
        Case VbVarType.vbDouble
            CreateParameter.Type = adDouble
            CreateParameter.value = CDbl(value)
    End Select
End Function

Public Function GetDBValue(Tabla As String, ColumnaGet As String, ColumnaTest As String, ValueTest As Variant) As Variant
    On Error GoTo ErrorHandler
    Dim RS As ADODB.Recordset
    Set RS = Query("SELECT " & ColumnaGet & " FROM " & Tabla & " WHERE LOWER(" & ColumnaTest & ") = ?;", ValueTest)
    'Revisamos si recibio un resultado
    If RS Is Nothing Then Exit Function
    If RS.BOF Or RS.EOF Then Exit Function
    'Obtenemos la variable
    GetDBValue = RS.Fields(ColumnaGet).value
    Exit Function
ErrorHandler:
    Call LogDatabaseError("Error en GetDBValue: SELECT " & ColumnaGet & " FROM " & Tabla & " WHERE " & ColumnaTest & " = '" & ValueTest & "';" & ". " & Err.Number & " - " & _
            Err.Description)
End Function

Public Function GetUserValue(CharName As String, Columna As String) As Variant
    On Error GoTo GetUserValue_Err
    ' Plan borrar-personaje: por nombre solo se ve el personaje vivo (deleted = 0), asi un nombre
    ' reusado nunca cae en la fila borrada.
    Dim RS As ADODB.Recordset
    Set RS = Query("SELECT " & Columna & " FROM user WHERE LOWER(name) = ? AND deleted = 0;", CharName)
    If RS Is Nothing Then Exit Function
    If RS.BOF Or RS.EOF Then Exit Function
    GetUserValue = RS.Fields(Columna).value
    Exit Function
GetUserValue_Err:
    Call TraceError(Err.Number, Err.Description, "modDatabase.GetUserValue", Erl)
End Function

Public Function GetUserValueById(CharId As Long, Columna As String) As Variant
    On Error GoTo GetUserValue_Err
    Dim RS As ADODB.Recordset
    Set RS = Query("SELECT " & Columna & " FROM user WHERE id = ?;", CharId)
    'Revisamos si recibio un resultado
    If RS Is Nothing Then Exit Function
    If RS.BOF Or RS.EOF Then Exit Function
    GetUserValueById = RS.Fields(Columna).value
    Exit Function
GetUserValue_Err:
    Call TraceError(Err.Number, Err.Description, "modDatabase.GetUserValue", Erl)
End Function

Public Sub SetDBValue(Tabla As String, ColumnaSet As String, ByVal ValueSet As Variant, ColumnaTest As String, ByVal ValueTest As Variant)
    On Error GoTo ErrorHandler
    If LCase$(Tabla) = "user" And LCase$(ColumnaTest) = "id" Then
        Call ExecuteForCharacter(CLng(ValueTest), "UPDATE " & Tabla & " SET " & ColumnaSet & " = ? WHERE " & ColumnaTest & " = ?;", ValueSet, ValueTest)
    Else
        Call Execute("UPDATE " & Tabla & " SET " & ColumnaSet & " = ? WHERE " & ColumnaTest & " = ?;", ValueSet, ValueTest)
    End If
    Exit Sub
ErrorHandler:
    Call LogDatabaseError("Error en SetDBValue: UPDATE " & Tabla & " SET " & ColumnaSet & " = " & ValueSet & " WHERE " & ColumnaTest & " = " & ValueTest & ";" & ". " & _
            Err.Number & " - " & Err.Description)
End Sub

Private Sub SetUserValue(CharName As String, Columna As String, value As Variant)
    On Error GoTo SetUserValue_Err
    Call ExecuteForCharacterName(CharName, "UPDATE user SET " & Columna & " = ? WHERE UPPER(name) = ? AND deleted = 0;", value, UCase$(CharName))
    Exit Sub
SetUserValue_Err:
    Call TraceError(Err.Number, Err.Description, "modDatabase.SetUserValue", Erl)
End Sub

Private Sub SetUserValueByID(ByVal Id As Long, Columna As String, value As Variant)
    On Error GoTo SetUserValueByID_Err
    Call SetDBValue("user", Columna, value, "id", Id)
    Exit Sub
SetUserValueByID_Err:
    Call TraceError(Err.Number, Err.Description, "modDatabase.SetUserValueByID", Erl)
End Sub

Public Function BANCheckDatabase(name As String) As Boolean
    On Error GoTo BANCheckDatabase_Err
    BANCheckDatabase = CBool(GetUserValue(LCase$(name), "is_banned"))
    Exit Function
BANCheckDatabase_Err:
    Call TraceError(Err.Number, Err.Description, "modDatabase.BANCheckDatabase", Erl)
End Function

Public Function GetUserStatusDatabase(name As String) As Integer
    On Error GoTo GetUserStatusDatabase_Err
    GetUserStatusDatabase = GetUserValue(LCase$(name), "status")
    Exit Function
GetUserStatusDatabase_Err:
    Call TraceError(Err.Number, Err.Description, "modDatabase.GetUserStatusDatabase", Erl)
End Function

Public Function GetAccountIDDatabase(name As String) As Long
    On Error GoTo GetAccountIDDatabase_Err
    Dim Temp As Variant
    Temp = GetUserValue(LCase$(name), "account_id")
    If VBA.IsEmpty(Temp) Then
        GetAccountIDDatabase = -1
    Else
        GetAccountIDDatabase = val(Temp)
    End If
    Exit Function
GetAccountIDDatabase_Err:
    Call TraceError(Err.Number, Err.Description, "modDatabase.GetAccountIDDatabase", Erl)
End Function

Public Function GetPersonajesCountByIDDatabase(ByVal AccountID As Long) As Byte
    On Error GoTo ErrorHandler
    Dim RS As ADODB.Recordset
    Set RS = Query("SELECT COUNT(*) FROM user WHERE account_id = ? AND deleted = 0", AccountID)
    If RS Is Nothing Then Exit Function
    GetPersonajesCountByIDDatabase = RS.Fields(0).value
    Exit Function
ErrorHandler:
    Call LogDatabaseError("Error in GetPersonajesCountByIDDatabase. AccountID: " & AccountID & ". " & Err.Number & " - " & Err.Description)
End Function

Public Function GetPersonajesCuentaDatabase(ByVal AccountID As Long, Personaje() As t_PersonajeCuenta) As Byte
    On Error GoTo GetPersonajesCuentaDatabase_Err
    Dim RS As ADODB.Recordset
    Set RS = Query( _
            "SELECT id,name, head_id, class_id, body_id, pos_map, pos_x, pos_y, level, status, helmet_id, shield_id, weapon_id, guild_index,backpack_id, is_dead, is_sailing FROM user WHERE account_id = ? AND deleted = 0;", _
            AccountID)
    If RS Is Nothing Then Exit Function
    GetPersonajesCuentaDatabase = RS.RecordCount
    Dim i As Integer
    If GetPersonajesCuentaDatabase = 0 Then Exit Function
    For i = 1 To GetPersonajesCuentaDatabase
        Personaje(i).id = RS!id
        Personaje(i).nombre = RS!name
        Personaje(i).Cabeza = RS!head_id
        Personaje(i).clase = RS!class_id
        Personaje(i).cuerpo = RS!body_id
        Personaje(i).Mapa = RS!pos_map
        Personaje(i).PosX = RS!pos_X
        Personaje(i).PosY = RS!pos_Y
        Personaje(i).nivel = RS!level
        Personaje(i).Status = RS!Status
        Personaje(i).Casco = RS!helmet_id
        Personaje(i).Escudo = RS!shield_id
        Personaje(i).Arma = RS!weapon_id
        Personaje(i).ClanIndex = RS!Guild_Index
        Personaje(i).BackPack = RS!backpack_id
        If EsRolesMaster(Personaje(i).nombre) Then
            Personaje(i).Status = 3
        ElseIf EsConsejero(Personaje(i).nombre) Then
            Personaje(i).Status = 4
        ElseIf EsSemiDios(Personaje(i).nombre) Then
            Personaje(i).Status = 5
        ElseIf EsDios(Personaje(i).nombre) Then
            Personaje(i).Status = 6
        ElseIf EsAdmin(Personaje(i).nombre) Then
            Personaje(i).Status = 7
        End If
        If val(RS!is_dead) = 1 Or val(RS!is_sailing) = 1 Then
            Personaje(i).Cabeza = 0
        End If
        RS.MoveNext
    Next
    Exit Function
GetPersonajesCuentaDatabase_Err:
    Call TraceError(Err.Number, Err.Description, "modDatabase.GetPersonajesCuentaDatabase", Erl)
End Function

Public Sub SaveUserBodyDatabase(username As String, ByVal body As Integer)
    On Error GoTo SaveUserBodyDatabase_Err
    Call SetUserValue(username, "body_id", body)
    Exit Sub
SaveUserBodyDatabase_Err:
    Call TraceError(Err.Number, Err.Description, "modDatabase.SaveUserBodyDatabase", Erl)
End Sub

Public Sub SaveUserHeadDatabase(username As String, ByVal head As Integer)
    On Error GoTo SaveUserHeadDatabase_Err
    Call SetUserValue(username, "head_id", head)
    Exit Sub
SaveUserHeadDatabase_Err:
    Call TraceError(Err.Number, Err.Description, "modDatabase.SaveUserHeadDatabase", Erl)
End Sub

Public Sub SaveUserSkillDatabase(username As String, ByVal Skill As Integer, ByVal value As Integer)
    On Error GoTo SaveUserSkillDatabase_Err
    Call ExecuteForCharacterName(username, "UPDATE skillpoints SET value = ? WHERE number = ? AND user_id = (SELECT id FROM user WHERE UPPER(name) = ? AND deleted = 0)", value, Skill, UCase$(username))
    Exit Sub
SaveUserSkillDatabase_Err:
    Call TraceError(Err.Number, Err.Description, "modDatabase.SaveUserSkillDatabase", Erl)
End Sub

Public Sub SaveUserSkillsLibres(username As String, ByVal SkillsLibres As Integer)
    On Error GoTo SaveUserHeadDatabase_Err
    Call SetUserValue(username, "free_skillpoints", SkillsLibres)
    Exit Sub
SaveUserHeadDatabase_Err:
    Call TraceError(Err.Number, Err.Description, "modDatabase.SaveUserHeadDatabase", Erl)
End Sub

Public Sub SaveBanDatabase(username As String, Reason As String, BannedBy As String)
    On Error GoTo ErrorHandler
    Call Execute("UPDATE user SET is_banned = TRUE, banned_by = ?, ban_reason = ? WHERE UPPER(name) = ? AND deleted = 0;", BannedBy, Reason, UCase$(username))
    Call SavePenaDatabase(username, "Baneado por: " & BannedBy & " debido a " & Reason)
    Exit Sub
ErrorHandler:
    Call LogDatabaseError("Error in SaveBanDatabase: " & username & ". " & Err.Number & " - " & Err.Description)
End Sub

Public Sub SaveWarnDatabase(username As String, Reason As String, WarnedBy As String)
    On Error GoTo ErrorHandler
    Call ExecuteForCharacterName(username, "UPDATE user SET warnings = warnings + 1 WHERE UPPER(name) = ? AND deleted = 0;", UCase$(username))
    Call SavePenaDatabase(username, "Advertencia de: " & WarnedBy & " debido a " & Reason)
    Exit Sub
ErrorHandler:
    Call LogDatabaseError("Error in SaveWarnDatabase: " & username & ". " & Err.Number & " - " & Err.Description)
End Sub

Public Sub SavePenaDatabase(username As String, Reason As String)
    On Error GoTo ErrorHandler
    Dim Query As String
    Query = "INSERT INTO punishment(user_id, NUMBER, reason)"
    Query = Query & " SELECT u.id, COUNT(p.number) + 1, ? FROM user u LEFT JOIN punishment p ON p.user_id = u.id WHERE UPPER(u.name) = ? AND u.deleted = 0;"
    Call Execute(Query, Reason, UCase$(username))
    Exit Sub
ErrorHandler:
    Call LogDatabaseError("Error in SavePenaDatabase: " & username & ". " & Err.Number & " - " & Err.Description)
End Sub

Public Sub SilenciarUserDatabase(username As String, ByVal Tiempo As Integer)
    On Error GoTo ErrorHandler
    Call ExecuteForCharacterName(username, "UPDATE user SET is_silenced = 1, silence_minutes_left = ?, silence_elapsed_seconds = 0 WHERE UPPER(name) = ? AND deleted = 0;", Tiempo, UCase$(username))
    Exit Sub
ErrorHandler:
    Call LogDatabaseError("Error in SilenciarUserDatabase: " & username & ". " & Err.Number & " - " & Err.Description)
End Sub

Public Sub DesilenciarUserDatabase(username As String)
    On Error GoTo ErrorHandler
    Call SetUserValue(username, "is_silenced", 0)
    Exit Sub
ErrorHandler:
    Call LogDatabaseError("Error in DesilenciarUserDatabase: " & username & ". " & Err.Number & " - " & Err.Description)
End Sub

Public Sub UnBanDatabase(username As String)
    On Error GoTo ErrorHandler
    Call Execute("UPDATE user SET is_banned = FALSE, banned_by = '', ban_reason = '' WHERE UPPER(name) = ? AND deleted = 0;", UCase$(username))
    Exit Sub
ErrorHandler:
    Call LogDatabaseError("Error in UnBanDatabase: " & username & ". " & Err.Number & " - " & Err.Description)
End Sub

Public Sub SaveBanCuentaDatabase(ByVal AccountID As Long, Reason As String, BannedBy As String)
    On Error GoTo ErrorHandler
    Call Execute("UPDATE account SET is_banned = TRUE, banned_by = ?, ban_reason = ? WHERE id = ?;", BannedBy, Reason, AccountID)
    Exit Sub
ErrorHandler:
    Call LogDatabaseError("Error in SaveBanCuentaDatabase: AccountId=" & AccountID & ". " & Err.Number & " - " & Err.Description)
End Sub

Public Sub EcharConsejoDatabase(username As String, ByVal newStatus As Integer)
    On Error GoTo EcharConsejoDatabase_Err
    Call ExecuteForCharacterName(username, "UPDATE user SET status = ? WHERE UPPER(name) = ? AND deleted = 0;", _
        newStatus, UCase$(username))
    Exit Sub
EcharConsejoDatabase_Err:
    Call TraceError(Err.Number, Err.Description, "modDatabase.EcharConsejoDatabase", Erl)
End Sub

Public Sub EcharLegionDatabase(username As String)
    On Error GoTo EcharLegionDatabase_Err
    Call ExecuteForCharacterName(username, "UPDATE user SET status = ?, reenlistadas = ?,faction_score = ? WHERE UPPER(name) = ? AND deleted = 0;", e_Facciones.Criminal, MAX_FACTION_ENLISTMENTS + 1, 0, UCase$(username))
    Exit Sub
EcharLegionDatabase_Err:
    Call TraceError(Err.Number, Err.Description, "modDatabase.EcharLegionDatabase", Erl)
End Sub

Public Sub EcharArmadaDatabase(username As String)
    On Error GoTo EcharArmadaDatabase_Err
    Call ExecuteForCharacterName(username, "UPDATE user SET status = ?, reenlistadas = ?,faction_score = ? WHERE UPPER(name) = ? AND deleted = 0;", e_Facciones.Ciudadano, MAX_FACTION_ENLISTMENTS + 1, 0, UCase$(username))
    Exit Sub
EcharArmadaDatabase_Err:
    Call TraceError(Err.Number, Err.Description, "modDatabase.EcharArmadaDatabase", Erl)
End Sub

Public Sub CambiarPenaDatabase(username As String, ByVal Numero As Integer, Pena As String)
    On Error GoTo CambiarPenaDatabase_Err
    Call Execute("UPDATE punishment SET reason = ? WHERE number = ? AND user_id = (SELECT id from user WHERE UPPER(name) = ? AND deleted = 0);", Pena, Numero, UCase$(username))
    Exit Sub
CambiarPenaDatabase_Err:
    Call TraceError(Err.Number, Err.Description, "modDatabase.CambiarPenaDatabase", Erl)
End Sub

Public Function GetUserAmountOfPunishmentsDatabase(ByVal username As String) As Integer
    On Error GoTo ErrorHandler
    Dim RS As ADODB.Recordset
    Set RS = Query("SELECT COUNT(*) as punishments FROM `punishment` INNER JOIN `user` ON punishment.user_id = user.id WHERE UPPER(user.name) = ? AND user.deleted = 0;", UCase$(username))
    If RS Is Nothing Then Exit Function
    GetUserAmountOfPunishmentsDatabase = RS!punishments
    Exit Function
ErrorHandler:
    Call LogDatabaseError("Error in GetUserAmountOfPunishmentsDatabase: " & username & ". " & Err.Number & " - " & Err.Description)
End Function

Public Sub SendUserPunishmentsDatabase(ByVal UserIndex As Integer, ByVal username As String)
    On Error GoTo ErrorHandler
    Dim RS As ADODB.Recordset
    Set RS = Query("SELECT user_id, number, reason FROM `punishment` INNER JOIN `user` ON punishment.user_id = user.id WHERE UPPER(user.name) = ? AND user.deleted = 0;", UCase$(username))
    If RS Is Nothing Then Exit Sub
    If Not RS.RecordCount = 0 Then
        While Not RS.EOF
            Call WriteConsoleMsg(UserIndex, RS!Number & " - " & RS!Reason, e_TextChannel.TEXTCHANNEL_SYSTEM, e_FontTypeNames.FONTTYPE_INFO)
            RS.MoveNext
        Wend
    End If
    Exit Sub
ErrorHandler:
    Call LogDatabaseError("Error in SendUserPunishmentsDatabase: " & username & ". " & Err.Number & " - " & Err.Description)
End Sub

Public Function GetUserGuildIndexDatabase(ByVal CharId As Long) As Integer
    On Error GoTo ErrorHandler
    GetUserGuildIndexDatabase = SanitizeNullValue(GetUserValueById(CharId, "guild_index"), 0)
    Exit Function
ErrorHandler:
    Call LogDatabaseError("Error in GetUserGuildIndexDatabase: " & username & ". " & Err.Number & " - " & Err.Description)
End Function

Public Function GetUserGuildMemberDatabase(username As String) As String
    On Error GoTo ErrorHandler
    Dim user_id As Long
    user_id = GetCharacterIdWithName(username)
    Dim RS      As ADODB.Recordset
    Dim History As String
    Set RS = Query("SELECT DISTINCT guild_name FROM guild_member_history where user_id = ? order by request_time DESC", user_id)
    If RS Is Nothing Then Exit Function
    If Not RS.RecordCount = 0 Then
        Dim i As Integer
        i = 0
        While Not RS.EOF
            History = History & SanitizeNullValue(RS!guild_name, "")
            i = i + 1
            If i < RS.RecordCount Then
                History = History & ", "
            End If
            RS.MoveNext
        Wend
    End If
    GetUserGuildMemberDatabase = History
    Exit Function
ErrorHandler:
    Call LogDatabaseError("Error in GetUserGuildMemberDatabase: " & username & ". " & Err.Number & " - " & Err.Description)
End Function

Public Function GetUserGuildAspirantDatabase(username As String) As Integer
    On Error GoTo ErrorHandler
    GetUserGuildAspirantDatabase = SanitizeNullValue(GetUserValue(LCase$(username), "guild_aspirant_index"), 0)
    Exit Function
ErrorHandler:
    Call LogDatabaseError("Error in GetUserGuildAspirantDatabase: " & username & ". " & Err.Number & " - " & Err.Description)
End Function

Public Function GetUserGuildPedidosDatabase(username As String) As String
    On Error GoTo ErrorHandler
    Dim user_id As Long
    user_id = GetCharacterIdWithName(username)
    Dim RS      As ADODB.Recordset
    Dim History As String
    Set RS = Query("SELECT DISTINCT guild_name FROM guild_request_history where user_id = ? order by request_time DESC", user_id)
    If RS Is Nothing Then Exit Function
    If Not RS.RecordCount = 0 Then
        Dim i As Integer
        i = 0
        While Not RS.EOF
            History = History & SanitizeNullValue(RS!guild_name, "")
            i = i + 1
            If i < RS.RecordCount Then
                History = History & ", "
            End If
            RS.MoveNext
        Wend
    End If
    GetUserGuildPedidosDatabase = History
    Exit Function
ErrorHandler:
    Call LogDatabaseError("Error in GetUserGuildPedidosDatabase: " & username & ". " & Err.Number & " - " & Err.Description)
End Function

Public Sub SaveUserGuildRejectionReasonDatabase(username As String, Reason As String)
    On Error GoTo ErrorHandler
    Call SetUserValue(username, "guild_rejected_because", Reason)
    Exit Sub
ErrorHandler:
    Call LogDatabaseError("Error in SaveUserGuildRejectionReasonDatabase: " & username & ". " & Err.Number & " - " & Err.Description)
End Sub

Public Sub SaveUserGuildIndexDatabase(ByVal UserId As Long, ByVal GuildIndex As Integer)
    On Error GoTo ErrorHandler
    Call SetUserValueByID(UserId, "guild_index", GuildIndex)
    Exit Sub
ErrorHandler:
    Call LogDatabaseError("Error in SaveUserGuildIndexDatabase: " & username & ". " & Err.Number & " - " & Err.Description)
End Sub

Public Sub SaveUserGuildAspirantDatabase(ByVal UserId As Long, ByVal AspirantIndex As Integer)
    On Error GoTo ErrorHandler
    Call SetUserValueByID(UserId, "guild_aspirant_index", AspirantIndex)
    Exit Sub
ErrorHandler:
    Call LogDatabaseError("Error in SaveUserGuildAspirantDatabase: " & username & ". " & Err.Number & " - " & Err.Description)
End Sub

Public Sub SaveUserGuildMemberDatabase(ByVal user_id As Long, ByVal guilds As String)
    Call Execute("INSERT INTO guild_member_history (user_id, guild_name) VALUES (?, ?)", user_id, guilds)
    Exit Sub
ErrorHandler:
    Call LogDatabaseError("Error in SaveUserGuildMemberDatabase: " & username & ". " & Err.Number & " - " & Err.Description)
End Sub

Public Sub SaveUserGuildPedidosDatabase(ByVal username As String, ByVal Pedidos As String)
    On Error GoTo ErrorHandler
    Dim user_id As Long
    user_id = GetCharacterIdWithName(username)
    Call Execute("INSERT INTO guild_request_history (user_id, guild_name) VALUES (?, ?)", user_id, Pedidos)
    Exit Sub
ErrorHandler:
    Call LogDatabaseError("Error in SaveUserGuildPedidosDatabase: " & username & ". " & Err.Number & " - " & Err.Description)
End Sub

Public Sub SendCharacterInfoDatabase(ByVal UserIndex As Integer, ByVal username As String)
    On Error GoTo ErrorHandler
    Dim gName       As String
    Dim Miembro     As String
    Dim GuildActual As Integer
    Dim RS          As ADODB.Recordset
    Set RS = Query("SELECT race_id, class_id, genre_id, level, gold, bank_gold, guild_index, status, ciudadanos_matados, criminales_matados FROM user WHERE UPPER(name) = ? AND deleted = 0;", _
            UCase$(username))
    Dim GuildRequestHistory As String
    Dim GuildHistory        As String
    If RS Is Nothing Then
        Call WriteConsoleMsg(UserIndex, "Pj Inexistente", e_TextChannel.TEXTCHANNEL_SYSTEM, e_FontTypeNames.FONTTYPE_INFO)
        Exit Sub
    End If
    GuildRequestHistory = GetUserGuildPedidosDatabase(username)
    GuilldHistory = GetUserGuildMemberDatabase(username)
    ' Get the character's current guild
    GuildActual = SanitizeNullValue(RS!Guild_Index, 0)
    If GuildActual > 0 And GuildActual <= CANTIDADDECLANES Then
        gName = "<" & GuildName(GuildActual) & ">"
    Else
        gName = "Ninguno"
    End If
    'Get previous guilds
    Miembro = SanitizeNullValue(GuilldHistory, vbNullString)
    If Len(Miembro) > 400 Then
        Miembro = ".." & Right$(Miembro, 400)
    End If
    Dim IsLegion As Boolean
    Dim IsArmy   As Boolean
    IsLegion = RS!Status = e_Facciones.concilio Or RS!Status = e_Facciones.Caos
    IsArmy = RS!Status = e_Facciones.consejo Or RS!Status = e_Facciones.Armada
    Call WriteCharacterInfo(UserIndex, username, RS!race_id, RS!class_id, RS!genre_id, RS!level, RS!gold, RS!bank_gold, GuildRequestHistory, gName, Miembro, IsArmy, IsLegion, _
            RS!ciudadanos_matados, RS!criminales_matados)
    Exit Sub
ErrorHandler:
    Call LogDatabaseError("Error in SendCharacterInfoDatabase: " & username & ". " & Err.Number & " - " & Err.Description)
End Sub

Public Function EnterAccountDatabase(ByVal UserIndex As Integer, ByVal CuentaEmail As String) As Boolean
    On Error GoTo ErrorHandler
    Dim RS As ADODB.Recordset
    Set RS = Query("SELECT id, deleted, is_banned from account WHERE email = ?", UCase$(CuentaEmail))
    If Connection.State = adStateClosed Then
        Call WriteShowMessageBox(UserIndex, MSG_HA_OCURRIDO_UN_ERROR_INTERNO_EN_EL_SERVIDOR_ESTAMOS_TRATANDO_DE_RESOLVERLO, vbNullString) 'Msg1784=Ha ocurrido un error interno en el servidor. ¡Estamos tratando de resolverlo!
        Exit Function
    End If
    If RS!deleted Then
        Call WriteErrorMsg(UserIndex, "Esta cuenta fue eliminada.")
        Exit Function
    End If
    If RS!is_banned Then
        Call WriteErrorMsg(UserIndex, "Esta cuenta se encuentra baneada.")
        Exit Function
    End If
    UserList(UserIndex).AccountID = RS!Id
    UserList(UserIndex).Cuenta = CuentaEmail
    UserList(UserIndex).Email = CuentaEmail
    EnterAccountDatabase = True
    Exit Function
ErrorHandler:
    Call LogDatabaseError("Error in EnterAccountDatabase. UserCuenta: " & CuentaEmail & ". " & Err.Number & " - " & Err.Description)
End Function

Public Function PersonajePerteneceID(ByVal username As String, ByVal AccountID As Long) As Boolean
    Dim RS As ADODB.Recordset
    Set RS = Query("SELECT id FROM user WHERE name = ? AND account_id = ? AND deleted = 0;", username, AccountID)
    If RS Is Nothing Then
        PersonajePerteneceID = False
        Exit Function
    End If
    ' Antes devolvia True aunque no hubiera fila (faltaba mirar EOF).
    PersonajePerteneceID = Not RS.EOF
End Function

Public Function GetCharacterIdWithName(ByVal username As String) As Long
    Dim tUser As t_UserReference
    tUser = NameIndex(username)
    If IsValidUserRef(tUser) Then
        GetCharacterIdWithName = UserList(tUser.ArrayIndex).Id
        Exit Function
    End If
    Dim RS As ADODB.Recordset
    Set RS = Query("SELECT id FROM user WHERE name = ? COLLATE NOCASE AND deleted = 0;", username)
    If Not RS Is Nothing Then
        If RS.EOF Then Exit Function
        GetCharacterIdWithName = RS!Id
        Exit Function
    End If
    GetCharacterIdWithName = 0
End Function

Public Function SetPositionDatabase(username As String, ByVal Map As Integer, ByVal x As Integer, ByVal y As Integer) As Boolean
    On Error GoTo ErrorHandler
    SetPositionDatabase = ExecuteForCharacterName(username, "UPDATE user SET pos_map = ?, pos_x = ?, pos_y = ? WHERE UPPER(name) = ? AND deleted = 0;", Map, x, y, UCase$(username))
    Exit Function
ErrorHandler:
    Call LogDatabaseError("Error in SetPositionDatabase. UserName: " & username & ". " & Err.Number & " - " & Err.Description)
End Function

Public Function GetMapDatabase(username As String) As Integer
    On Error GoTo ErrorHandler
    GetMapDatabase = val(GetUserValue(LCase$(username), "pos_map"))
    Exit Function
ErrorHandler:
    Call LogDatabaseError("Error in SetPositionDatabase. UserName: " & username & ". " & Err.Number & " - " & Err.Description)
End Function

Public Function AddOroBancoDatabase(username As String, ByVal OroGanado As Long) As Boolean
    On Error GoTo ErrorHandler
    AddOroBancoDatabase = ExecuteForCharacterName(username, "UPDATE user SET bank_gold = bank_gold + ? WHERE UPPER(name) = ? AND deleted = 0;", OroGanado, UCase$(username))
    Exit Function
ErrorHandler:
    Call LogDatabaseError("Error in AddOroBancoDatabase. UserName: " & username & ". " & Err.Number & " - " & Err.Description)
End Function

Public Function SanitizeNullValue(ByVal value As Variant, ByVal DefaultValue As Variant) As Variant
    On Error GoTo SanitizeNullValue_Err
    SanitizeNullValue = IIf(IsNull(value), DefaultValue, value)
    Exit Function
SanitizeNullValue_Err:
    Call TraceError(Err.Number, Err.Description, "modDatabase.SanitizeNullValue", Erl)
End Function

Public Sub SetMessageInfoDatabase(ByVal name As String, ByVal Message As String)
    Call ExecuteForCharacterName(name, "update user set message_info = concat(message_info, ?) where upper(name) = ? and deleted = 0;", Message, UCase$(name))
End Sub

Public Sub ChangeNameDatabase(ByVal CurName As String, ByVal NewName As String)
    Call SetUserValue(CurName, "name", NewName)
End Sub

Public Sub SaveEpicLogin(ByVal Id As String, ByVal UserIndex As Integer)
    Call Query("insert or replace into epic_id_mapping (epic_id, user_id, last_login) values ( ?, ?, strftime('%s','now'))", Id, UserList(UserIndex).Id)
End Sub


