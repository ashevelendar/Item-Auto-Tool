Attribute VB_Name = "modSharePointAXWriteback"
Option Compare Database
Option Explicit

' Background write-back of newly assigned AX Item Codes to the original
' SharePoint detail lists. The matching key is Sys 21 Item Code.
'
' The main Access instance creates a local queue, then launches a hidden
' second Access instance through Windows Script Host. The second instance
' processes the queue, so slow SharePoint writes do not hold up the main UI.
'
' Existing AX Item Code values in SharePoint are NEVER overwritten.
' Those rows are marked Skipped and processing continues.

Private Const SPAX_QUEUE_TABLE As String = "tblSharePointAXUpdateQueue"
Private Const SPAX_FG_TABLE As String = "Item Request - FG"
Private Const SPAX_RMPKG_TABLE As String = "Item Request - RMPKG"

Public SPAX_LastQueueMessage As String

' Called by Form_Main.ButtonUpAxId_Click after new AX codes have been assigned.
' Returns True only when the background worker was successfully launched.
Public Function SPAX_QueueAndLaunch() As Boolean
    On Error GoTo ErrorHandler

    Dim db As DAO.Database
    Dim rsSource As DAO.Recordset
    Dim rsQueue As DAO.Recordset
    Dim batchID As String
    Dim itemType As String
    Dim sourceType As String
    Dim sys21Code As String
    Dim axCode As String
    Dim statusText As String
    Dim errorText As String
    Dim queuedCount As Long
    Dim pendingCount As Long
    Dim failedCount As Long

    SPAX_QueueAndLaunch = False
    SPAX_LastQueueMessage = vbNullString

    Set db = CurrentDb
    SPAX_EnsureQueueTable db
    batchID = SPAX_NewBatchID()

    ' Read only newly assigned items. Existing release AX codes are excluded.
    Set rsSource = db.OpenRecordset( _
        "SELECT [ItemType], [Sys21ItemCode], [NewAXItemCode], [ExistingAXItemCode] " & _
        "FROM [SourceDocumentData] " & _
        "WHERE [NewAXItemCode] Is Not Null " & _
        "AND Nz([ExistingAXItemCode],'')=''", _
        dbOpenSnapshot)

    If rsSource.EOF Then
        SPAX_LastQueueMessage = "No newly assigned AX Item Codes were found in SourceDocumentData."
        GoTo CleanExit
    End If

    Set rsQueue = db.OpenRecordset(SPAX_QUEUE_TABLE, dbOpenDynaset, dbAppendOnly)

    Do While Not rsSource.EOF
        itemType = UCase$(Trim$(Nz(rsSource.Fields("ItemType").Value, vbNullString)))
        sys21Code = Trim$(Nz(rsSource.Fields("Sys21ItemCode").Value, vbNullString))
        axCode = SPAX_FormatAXCode(rsSource.Fields("NewAXItemCode").Value)

        sourceType = SPAX_SourceTypeFromItemType(itemType)
        statusText = "Pending"
        errorText = vbNullString

        If Len(sourceType) = 0 Then
            statusText = "Failed"
            errorText = "Unsupported ItemType '" & itemType & "'. No SharePoint list was selected."
        ElseIf Len(sys21Code) = 0 Then
            statusText = "Failed"
            errorText = "Sys 21 Item Code is blank. The SharePoint row cannot be matched."
        ElseIf Len(axCode) <> 6 Or Not (axCode Like "######") Then
            statusText = "Failed"
            errorText = "The assigned AX Item Code is not a six-digit numeric code."
        Else
            pendingCount = pendingCount + 1
        End If

        rsQueue.AddNew
        rsQueue.Fields("BatchID").Value = batchID
        rsQueue.Fields("SourceType").Value = sourceType
        rsQueue.Fields("Sys21ItemCode").Value = sys21Code
        rsQueue.Fields("AXItemCode").Value = axCode
        rsQueue.Fields("Status").Value = statusText
        If Len(errorText) > 0 Then
            rsQueue.Fields("ErrorMessage").Value = errorText
        Else
            rsQueue.Fields("ErrorMessage").Value = Null
        End If
        rsQueue.Fields("CreatedAt").Value = Now()
        If statusText = "Failed" Then
            rsQueue.Fields("CompletedAt").Value = Now()
        Else
            rsQueue.Fields("CompletedAt").Value = Null
        End If
        rsQueue.Update

        queuedCount = queuedCount + 1
        If statusText = "Failed" Then failedCount = failedCount + 1

        rsSource.MoveNext
    Loop

    rsQueue.Close
    Set rsQueue = Nothing
    rsSource.Close
    Set rsSource = Nothing

    If pendingCount = 0 Then
        SPAX_LastQueueMessage = CStr(queuedCount) & " item(s) were recorded, but none were suitable for background processing. " & _
                                CStr(failedCount) & " item(s) were marked Failed in " & SPAX_QUEUE_TABLE & "."
        GoTo CleanExit
    End If

    If SPAX_StartWorker(batchID) Then
        SPAX_QueueAndLaunch = True
        SPAX_LastQueueMessage = CStr(pendingCount) & " SharePoint update(s) were queued and the background worker was launched."
        If failedCount > 0 Then
            SPAX_LastQueueMessage = SPAX_LastQueueMessage & " " & CStr(failedCount) & " invalid queue row(s) were marked Failed."
        End If
    Else
        SPAX_LastQueueMessage = "The queue was created, but the background worker could not be launched. " & _
                                "Pending rows remain in " & SPAX_QUEUE_TABLE & " and can be started with SPAX_RetryPendingWritebacks."
    End If

CleanExit:
    On Error Resume Next
    If Not rsQueue Is Nothing Then rsQueue.Close
    If Not rsSource Is Nothing Then rsSource.Close
    Set rsQueue = Nothing
    Set rsSource = Nothing
    Set db = Nothing
    Exit Function

ErrorHandler:
    SPAX_LastQueueMessage = "Queue creation failed. Error " & Err.Number & ": " & Err.Description
    Resume CleanExit
End Function

' Public recovery entry point. Launches a worker for each batch that still
' contains Pending rows, for example after Windows Script Host was unavailable.
Public Sub SPAX_RetryPendingWritebacks()
    On Error GoTo ErrorHandler

    Dim db As DAO.Database
    Dim rs As DAO.Recordset
    Dim batchID As String
    Dim launchedCount As Long
    Dim failedCount As Long

    Set db = CurrentDb
    SPAX_EnsureQueueTable db

    Set rs = db.OpenRecordset( _
        "SELECT DISTINCT [BatchID] FROM [" & SPAX_QUEUE_TABLE & "] " & _
        "WHERE [Status]='Pending' ORDER BY [BatchID]", _
        dbOpenSnapshot)

    Do While Not rs.EOF
        batchID = Nz(rs.Fields("BatchID").Value, vbNullString)
        If Len(batchID) > 0 Then
            If SPAX_StartWorker(batchID) Then
                launchedCount = launchedCount + 1
            Else
                failedCount = failedCount + 1
            End If
        End If
        rs.MoveNext
    Loop

    rs.Close
    Set rs = Nothing
    Set db = Nothing

    MsgBox CStr(launchedCount) & " background worker(s) launched." & _
           IIf(failedCount > 0, vbCrLf & CStr(failedCount) & " worker(s) could not be launched.", vbNullString), _
           vbInformation, "SharePoint AX Write-back"
    Exit Sub

ErrorHandler:
    MsgBox "Could not restart pending SharePoint updates." & vbCrLf & _
           "Error " & Err.Number & ": " & Err.Description, _
           vbExclamation, "SharePoint AX Write-back"
End Sub

' Use only after confirming that no background worker is still running.
' This recovers queue entries left Processing by an interrupted Access instance.
Public Sub SPAX_ResetInterruptedWritebacks()
    On Error GoTo ErrorHandler

    Dim db As DAO.Database
    Dim processingCount As Long

    Set db = CurrentDb
    SPAX_EnsureQueueTable db
    processingCount = DCount("*", SPAX_QUEUE_TABLE, "[Status]='Processing'")

    If processingCount = 0 Then
        MsgBox "There are no interrupted Processing rows to reset.", vbInformation, "SharePoint AX Write-back"
        Set db = Nothing
        Exit Sub
    End If

    If MsgBox(CStr(processingCount) & " queue row(s) are currently marked Processing." & vbCrLf & vbCrLf & _
              "Only continue if you have confirmed that the background worker is no longer running." & vbCrLf & _
              "These rows will be returned to Pending and relaunched.", _
              vbYesNo + vbExclamation, "Recover Interrupted SharePoint Updates") <> vbYes Then
        Set db = Nothing
        Exit Sub
    End If

    db.Execute _
        "UPDATE [" & SPAX_QUEUE_TABLE & "] " & _
        "SET [Status]='Pending', [WorkerID]=Null, [CompletedAt]=Null " & _
        "WHERE [Status]='Processing'", _
        dbFailOnError

    Set db = Nothing
    SPAX_RetryPendingWritebacks()
    Exit Sub

ErrorHandler:
    MsgBox "Could not reset interrupted SharePoint updates." & vbCrLf & _
           "Error " & Err.Number & ": " & Err.Description, _
           vbExclamation, "SharePoint AX Write-back"
End Sub

' Displays a quick audit of the local write-back queue.
Public Sub SPAX_ShowQueueStatus()
    On Error GoTo ErrorHandler

    Dim db As DAO.Database
    Dim summary As String

    Set db = CurrentDb
    SPAX_EnsureQueueTable db

    summary = "Pending: " & DCount("*", SPAX_QUEUE_TABLE, "[Status]='Pending'") & vbCrLf & _
              "Processing: " & DCount("*", SPAX_QUEUE_TABLE, "[Status]='Processing'") & vbCrLf & _
              "Completed: " & DCount("*", SPAX_QUEUE_TABLE, "[Status]='Completed'") & vbCrLf & _
              "Skipped: " & DCount("*", SPAX_QUEUE_TABLE, "[Status]='Skipped'") & vbCrLf & _
              "Failed: " & DCount("*", SPAX_QUEUE_TABLE, "[Status]='Failed'")

    MsgBox summary, vbInformation, "SharePoint AX Write-back Status"
    Set db = Nothing
    Exit Sub

ErrorHandler:
    MsgBox "Could not read the SharePoint AX write-back queue." & vbCrLf & _
           "Error " & Err.Number & ": " & Err.Description, _
           vbExclamation, "SharePoint AX Write-back"
End Sub

' Entry point called by the hidden secondary Access instance.
Public Sub SPAX_RunBackgroundWorker(ByVal batchID As String)
    On Error GoTo WorkerError

    Dim db As DAO.Database
    Dim rs As DAO.Recordset
    Dim queueID As Long
    Dim sourceType As String
    Dim sys21Code As String
    Dim axCode As String
    Dim workerID As String

    Set db = CurrentDb
    SPAX_EnsureQueueTable db

    ' Claim this batch atomically. A second worker cannot claim rows already
    ' marked Processing, preventing duplicate workers from writing the same items.
    workerID = SPAX_NewBatchID()
    db.Execute _
        "UPDATE [" & SPAX_QUEUE_TABLE & "] " & _
        "SET [Status]='Processing', [WorkerID]=" & SPAX_SQLText(workerID) & ", [CompletedAt]=Null " & _
        "WHERE [BatchID]=" & SPAX_SQLText(batchID) & " AND [Status]='Pending'", _
        dbFailOnError

    Set rs = db.OpenRecordset( _
        "SELECT [QueueID], [SourceType], [Sys21ItemCode], [AXItemCode] " & _
        "FROM [" & SPAX_QUEUE_TABLE & "] " & _
        "WHERE [BatchID]=" & SPAX_SQLText(batchID) & " AND [Status]='Processing' " & _
        "AND [WorkerID]=" & SPAX_SQLText(workerID) & " " & _
        "ORDER BY [QueueID]", _
        dbOpenSnapshot)

    Do While Not rs.EOF
        queueID = CLng(rs.Fields("QueueID").Value)
        sourceType = Nz(rs.Fields("SourceType").Value, vbNullString)
        sys21Code = Nz(rs.Fields("Sys21ItemCode").Value, vbNullString)
        axCode = Nz(rs.Fields("AXItemCode").Value, vbNullString)

        SPAX_ProcessQueueEntry db, queueID, sourceType, sys21Code, axCode
        rs.MoveNext
    Loop

    rs.Close
    Set rs = Nothing
    Set db = Nothing
    Exit Sub

WorkerError:
    ' This error is written to the Debug window of the worker instance.
    Debug.Print "SPAX worker error " & Err.Number & ": " & Err.Description
    On Error Resume Next
    If Not rs Is Nothing Then rs.Close
    Set rs = Nothing
    Set db = Nothing
End Sub

Private Sub SPAX_ProcessQueueEntry( _
    ByVal db As DAO.Database, _
    ByVal queueID As Long, _
    ByVal sourceType As String, _
    ByVal sys21Code As String, _
    ByVal axCode As String)

    On Error GoTo EntryError

    Dim resultStatus As String
    Dim resultMessage As String

    SPAX_SetQueueStatus db, queueID, "Processing", vbNullString
    resultStatus = SPAX_UpdateSharePointRow(db, sourceType, sys21Code, axCode, resultMessage)
    SPAX_SetQueueStatus db, queueID, resultStatus, resultMessage
    Exit Sub

EntryError:
    resultMessage = "Error " & Err.Number & ": " & Err.Description
    On Error Resume Next
    SPAX_SetQueueStatus db, queueID, "Failed", resultMessage
End Sub

' Returns Completed, Skipped or Failed. A populated AX Item Code is always
' skipped, never overwritten. Duplicate Sys 21 matches are treated as errors.
Private Function SPAX_UpdateSharePointRow( _
    ByVal db As DAO.Database, _
    ByVal sourceType As String, _
    ByVal sys21Code As String, _
    ByVal axCode As String, _
    ByRef resultMessage As String) As String

    On Error GoTo UpdateError

    Dim tableName As String
    Dim rs As DAO.Recordset
    Dim existingAXCode As String
    Dim sql As String

    Select Case UCase$(Trim$(sourceType))
        Case "FG"
            tableName = SPAX_FG_TABLE
        Case "RMPKG"
            tableName = SPAX_RMPKG_TABLE
        Case Else
            resultMessage = "Unsupported source type '" & sourceType & "'."
            SPAX_UpdateSharePointRow = "Failed"
            Exit Function
    End Select

    If Len(Trim$(sys21Code)) = 0 Then
        resultMessage = "Sys 21 Item Code is blank."
        SPAX_UpdateSharePointRow = "Failed"
        Exit Function
    End If

    If Len(Trim$(axCode)) <> 6 Or Not (Trim$(axCode) Like "######") Then
        resultMessage = "AX Item Code is not a six-digit numeric code."
        SPAX_UpdateSharePointRow = "Failed"
        Exit Function
    End If

    sql = "SELECT * FROM [" & tableName & "] " & _
          "WHERE [Sys 21 Item Code]=" & SPAX_SQLText(Trim$(sys21Code))
    Set rs = db.OpenRecordset(sql, dbOpenDynaset)

    If rs.EOF Then
        resultMessage = "No SharePoint row matched Sys 21 Item Code '" & sys21Code & "'."
        SPAX_UpdateSharePointRow = "Failed"
        GoTo CleanExit
    End If

    ' Only the first two rows are needed to detect an unexpected duplicate.
    rs.MoveNext
    If Not rs.EOF Then
        resultMessage = "More than one SharePoint row matched Sys 21 Item Code '" & sys21Code & "'. No row was changed."
        SPAX_UpdateSharePointRow = "Failed"
        GoTo CleanExit
    End If

    rs.MoveFirst
    existingAXCode = Trim$(Nz(rs.Fields("AX Item Code").Value, vbNullString))

    If Len(existingAXCode) > 0 Then
        resultMessage = "Skipped because AX Item Code is already populated ('" & existingAXCode & "')."
        SPAX_UpdateSharePointRow = "Skipped"
        GoTo CleanExit
    End If

    rs.Edit
    rs.Fields("AX Item Code").Value = Trim$(axCode)
    rs.Update

    resultMessage = "AX Item Code '" & Trim$(axCode) & "' written successfully."
    SPAX_UpdateSharePointRow = "Completed"

CleanExit:
    On Error Resume Next
    If Not rs Is Nothing Then rs.Close
    Set rs = Nothing
    Exit Function

UpdateError:
    resultMessage = "Error " & Err.Number & ": " & Err.Description
    SPAX_UpdateSharePointRow = "Failed"
    Resume CleanExit
End Function

Private Sub SPAX_SetQueueStatus( _
    ByVal db As DAO.Database, _
    ByVal queueID As Long, _
    ByVal statusText As String, _
    ByVal errorText As String)

    Dim rs As DAO.Recordset

    Set rs = db.OpenRecordset( _
        "SELECT * FROM [" & SPAX_QUEUE_TABLE & "] WHERE [QueueID]=" & CStr(queueID), _
        dbOpenDynaset)

    If Not rs.EOF Then
        rs.Edit
        rs.Fields("Status").Value = statusText

        If Len(errorText) > 0 Then
            rs.Fields("ErrorMessage").Value = errorText
        Else
            rs.Fields("ErrorMessage").Value = Null
        End If

        If statusText = "Completed" Or statusText = "Skipped" Or statusText = "Failed" Then
            rs.Fields("CompletedAt").Value = Now()
        Else
            rs.Fields("CompletedAt").Value = Null
        End If

        rs.Update
    End If

    rs.Close
    Set rs = Nothing
End Sub

Private Sub SPAX_EnsureQueueTable(ByVal db As DAO.Database)
    On Error GoTo CreateError

    Dim tdf As DAO.TableDef
    Dim fld As DAO.Field
    Dim idx As DAO.Index

    On Error Resume Next
    Err.Clear
    Set tdf = db.TableDefs(SPAX_QUEUE_TABLE)
    If Err.Number = 0 Then
        On Error GoTo CreateError
        If Not SPAX_HasField(tdf, "WorkerID") Then
            tdf.Fields.Append tdf.CreateField("WorkerID", dbText, 50)
            tdf.Fields.Refresh
        End If
        Set tdf = Nothing
        Exit Sub
    End If
    Err.Clear
    On Error GoTo CreateError

    Set tdf = db.CreateTableDef(SPAX_QUEUE_TABLE)

    Set fld = tdf.CreateField("QueueID", dbLong)
    fld.Attributes = dbAutoIncrField
    tdf.Fields.Append fld

    tdf.Fields.Append tdf.CreateField("BatchID", dbText, 50)
    tdf.Fields.Append tdf.CreateField("SourceType", dbText, 20)
    tdf.Fields.Append tdf.CreateField("Sys21ItemCode", dbText, 255)
    tdf.Fields.Append tdf.CreateField("AXItemCode", dbText, 50)
    tdf.Fields.Append tdf.CreateField("Status", dbText, 20)
    tdf.Fields.Append tdf.CreateField("WorkerID", dbText, 50)
    tdf.Fields.Append tdf.CreateField("ErrorMessage", dbMemo)
    tdf.Fields.Append tdf.CreateField("CreatedAt", dbDate)
    tdf.Fields.Append tdf.CreateField("CompletedAt", dbDate)

    Set idx = tdf.CreateIndex("PrimaryKey")
    idx.Primary = True
    idx.Unique = True
    idx.Fields.Append idx.CreateField("QueueID")
    tdf.Indexes.Append idx

    db.TableDefs.Append tdf
    db.TableDefs.Refresh
    Set idx = Nothing
    Set fld = Nothing
    Set tdf = Nothing
    Exit Sub

CreateError:
    Err.Raise Err.Number, "SPAX_EnsureQueueTable", Err.Description
End Sub

Private Function SPAX_HasField(ByVal tdf As DAO.TableDef, ByVal fieldName As String) As Boolean
    Dim fld As DAO.Field

    For Each fld In tdf.Fields
        If StrComp(fld.Name, fieldName, vbTextCompare) = 0 Then
            SPAX_HasField = True
            Exit Function
        End If
    Next fld
End Function

Private Function SPAX_StartWorker(ByVal batchID As String) As Boolean
    On Error GoTo LaunchError

    Dim fso As Object
    Dim textFile As Object
    Dim shell As Object
    Dim scriptPath As String
    Dim logPath As String
    Dim scriptText As String
    Dim commandText As String

    scriptPath = Environ$("TEMP") & "\SPAX_Worker_" & Replace(batchID, "-", "_") & ".vbs"
    logPath = Environ$("TEMP") & "\SPAX_Worker_" & Replace(batchID, "-", "_") & ".log"

    ' Build the VBScript one line at a time to avoid VBA line-continuation limits.
    scriptText = vbNullString
    SPAX_AppendScriptLine scriptText, "Option Explicit"
    SPAX_AppendScriptLine scriptText, "Dim app, dbPath, batchId, fso, logFile, logPath"
    SPAX_AppendScriptLine scriptText, "Set fso = CreateObject(""Scripting.FileSystemObject"")"
    SPAX_AppendScriptLine scriptText, "logPath = WScript.Arguments(2)"
    SPAX_AppendScriptLine scriptText, "Set logFile = fso.CreateTextFile(logPath, True, True)"
    SPAX_AppendScriptLine scriptText, "Sub LogLine(msg)"
    SPAX_AppendScriptLine scriptText, "  logFile.WriteLine Now & "" | "" & msg"
    SPAX_AppendScriptLine scriptText, "End Sub"
    SPAX_AppendScriptLine scriptText, "On Error Resume Next"
    SPAX_AppendScriptLine scriptText, "dbPath = WScript.Arguments(0)"
    SPAX_AppendScriptLine scriptText, "batchId = WScript.Arguments(1)"
    SPAX_AppendScriptLine scriptText, "LogLine ""Worker script started."""
    SPAX_AppendScriptLine scriptText, "Set app = CreateObject(""Access.Application"")"
    SPAX_AppendScriptLine scriptText, "If Err.Number <> 0 Then"
    SPAX_AppendScriptLine scriptText, "  LogLine ""CreateObject failed: "" & Err.Number & "" - "" & Err.Description"
    SPAX_AppendScriptLine scriptText, "  WScript.Quit 10"
    SPAX_AppendScriptLine scriptText, "End If"
    SPAX_AppendScriptLine scriptText, "LogLine ""Access.Application created."""
    SPAX_AppendScriptLine scriptText, "app.Visible = False"
    SPAX_AppendScriptLine scriptText, "If Err.Number <> 0 Then LogLine ""Set Visible failed: "" & Err.Number & "" - "" & Err.Description : Err.Clear"
    SPAX_AppendScriptLine scriptText, "app.OpenCurrentDatabase dbPath, False"
    SPAX_AppendScriptLine scriptText, "If Err.Number <> 0 Then"
    SPAX_AppendScriptLine scriptText, "  LogLine ""OpenCurrentDatabase failed: "" & Err.Number & "" - "" & Err.Description"
    SPAX_AppendScriptLine scriptText, "  app.Quit"
    SPAX_AppendScriptLine scriptText, "  WScript.Quit 11"
    SPAX_AppendScriptLine scriptText, "End If"
    SPAX_AppendScriptLine scriptText, "LogLine ""Database opened: "" & dbPath"
    SPAX_AppendScriptLine scriptText, "Err.Clear"
    SPAX_AppendScriptLine scriptText, "app.Run ""SPAX_RunBackgroundWorker"", batchId"
    SPAX_AppendScriptLine scriptText, "If Err.Number <> 0 Then"
    SPAX_AppendScriptLine scriptText, "  LogLine ""app.Run failed: "" & Err.Number & "" - "" & Err.Description"
    SPAX_AppendScriptLine scriptText, "Else"
    SPAX_AppendScriptLine scriptText, "  LogLine ""Worker procedure returned without an Automation error."""
    SPAX_AppendScriptLine scriptText, "End If"
    SPAX_AppendScriptLine scriptText, "Err.Clear"
    SPAX_AppendScriptLine scriptText, "app.CloseCurrentDatabase"
    SPAX_AppendScriptLine scriptText, "If Err.Number <> 0 Then LogLine ""CloseCurrentDatabase failed: "" & Err.Number & "" - "" & Err.Description : Err.Clear"
    SPAX_AppendScriptLine scriptText, "app.Quit"
    SPAX_AppendScriptLine scriptText, "If Err.Number <> 0 Then LogLine ""Access.Quit failed: "" & Err.Number & "" - "" & Err.Description : Err.Clear"
    SPAX_AppendScriptLine scriptText, "LogLine ""Worker script finished."""
    SPAX_AppendScriptLine scriptText, "logFile.Close"
    SPAX_AppendScriptLine scriptText, "fso.DeleteFile WScript.ScriptFullName, True"

    Set fso = CreateObject("Scripting.FileSystemObject")
    Set textFile = fso.CreateTextFile(scriptPath, True, False)
    textFile.Write scriptText
    textFile.Close
    Set textFile = Nothing

    commandText = "wscript.exe //B //NoLogo " & SPAX_Quoted(scriptPath) & " " & SPAX_Quoted(CurrentProject.FullName) & " " & SPAX_Quoted(batchID) & " " & SPAX_Quoted(logPath)

    Set shell = CreateObject("WScript.Shell")
    shell.Run commandText, 0, False

    SPAX_StartWorker = True

CleanExit:
    On Error Resume Next
    If Not textFile Is Nothing Then textFile.Close
    Set textFile = Nothing
    Set shell = Nothing
    Set fso = Nothing
    Exit Function

LaunchError:
    SPAX_StartWorker = False
    Resume CleanExit
End Function

Private Sub SPAX_AppendScriptLine(ByRef scriptText As String, ByVal lineText As String)
    scriptText = scriptText & lineText & vbCrLf
End Sub

Private Function SPAX_Quoted(ByVal valueText As String) As String
    SPAX_Quoted = Chr$(34) & valueText & Chr$(34)
End Function

Private Function SPAX_NewBatchID() As String
    SPAX_NewBatchID = Format$(Now(), "yyyymmddhhnnss") & "-" & _
                      Format$(CLng(Timer * 100), "000000000")
End Function

Private Function SPAX_SourceTypeFromItemType(ByVal itemType As String) As String
    Select Case UCase$(Trim$(itemType))
        Case "FIN"
            SPAX_SourceTypeFromItemType = "FG"
        Case "ING", "PKG"
            SPAX_SourceTypeFromItemType = "RMPKG"
        Case Else
            SPAX_SourceTypeFromItemType = vbNullString
    End Select
End Function

Private Function SPAX_FormatAXCode(ByVal value As Variant) As String
    If IsNull(value) Or IsEmpty(value) Then Exit Function

    If IsNumeric(value) Then
        SPAX_FormatAXCode = Format$(CLng(value), "000000")
    Else
        SPAX_FormatAXCode = Trim$(CStr(value))
    End If
End Function

Private Function SPAX_SQLText(ByVal valueText As String) As String
    SPAX_SQLText = "'" & Replace(valueText, "'", "''") & "'"
End Function
