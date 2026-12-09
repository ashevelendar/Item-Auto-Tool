Attribute VB_Name = "mod9"
Option Compare Database
Option Explicit

' Shared status flag used by the SharePoint workflow steps. Each step sets this False
' on entry and True only after completing successfully.
Public SharePointImportStepOK As Boolean
Public MainImportFailureReason As String
Public MainFullProcessRunning As Boolean
Public MainValidationStepOK As Boolean
Public MainAXUpdateStepOK As Boolean
Public MainAXUpdateFailureReason As String
Public MainExportStepOK As Boolean
Public MainExportFailureReason As String

' Entry point for the Main form Import button.
' Supports Item New or Item Release batches, using one route per batch.
' Finished Goods is separate from the combined Raw Materials/Packaging route.
' Stops immediately when a stage fails, is cancelled, or produces unexpected data.
Public Sub RunSharePointFinishedGoodsImport()
    On Error GoTo ControllerError

    SharePointImportStepOK = False
    MainImportFailureReason = vbNullString

    Dim stageCount As Long
    Dim previewCount As Long
    Dim unsupportedCount As Long
    Dim finishedGoodsCount As Long
    Dim rawMaterialCount As Long
    Dim packagingCount As Long
    Dim routeCount As Long
    Dim routeLabel As String

    ' STEP 1: Ask for one or more SharePoint request IDs and stage all compatible detail rows.
    SharePointImportStepOK = False
    ImportSharePointRequestToStage_ClearStage
    If Not SharePointImportStepOK Then
        MainImportFailureReason = "SharePoint request staging did not complete. The request may have been cancelled, contained invalid IDs, or been rejected."
        MsgBox "Import stopped after Step 1 (SharePoint staging)." & vbCrLf & _
               "The request was cancelled or staging did not complete successfully." & vbCrLf & _
               "No later steps were run.", vbExclamation, "SharePoint Import Stopped"
        Exit Sub
    End If

    stageCount = DCount("*", "SharePointImportStage")
    If stageCount = 0 Then
        SharePointImportStepOK = False
        MainImportFailureReason = "SharePoint staging completed but contained no rows."
        MsgBox "Import stopped: staging reported success but contains no rows.", _
               vbExclamation, "SharePoint Import Stopped"
        Exit Sub
    End If

    ' Permit exactly one processing route per batch: Finished Goods OR RMPKG.
    ' Raw Materials and Packaging may coexist because both use the RMPKG route.
    ' The staging routine has already enforced one Request Type and one company.
    finishedGoodsCount = DCount("*", "SharePointImportStage", "[SourceType]='FG' AND [ItemType]='FIN'")
    rawMaterialCount = DCount("*", "SharePointImportStage", "[SourceType]='RMPKG' AND [ItemType]='ING'")
    packagingCount = DCount("*", "SharePointImportStage", "[SourceType]='RMPKG' AND [ItemType]='PKG'")
    unsupportedCount = DCount("*", "SharePointImportStage", _
        "NOT (([SourceType]='FG' AND [ItemType]='FIN') OR " & _
        "([SourceType]='RMPKG' AND [ItemType]='ING') OR " & _
        "([SourceType]='RMPKG' AND [ItemType]='PKG'))")

    routeCount = 0
    If finishedGoodsCount > 0 Then routeCount = routeCount + 1
    If rawMaterialCount + packagingCount > 0 Then routeCount = routeCount + 1

    If unsupportedCount > 0 Or routeCount <> 1 Then
        SharePointImportStepOK = False
        MainImportFailureReason = "The staged request contains unsupported item types or mixes Finished Goods with Raw Materials/Packaging."
        MsgBox "Import stopped: the staged request is not a supported single route." & vbCrLf & _
               "Supported routes: Finished Goods (FG/FIN) or Raw Materials/Packaging (RMPKG/ING and RMPKG/PKG)." & vbCrLf & _
               "Item New and Item Release batches are supported separately, never mixed." & vbCrLf & _
               "No preview or production transfer was run.", _
               vbExclamation, "Unsupported Import Route"
        Exit Sub
    End If

    If finishedGoodsCount > 0 Then
        routeLabel = "Finished Goods"
    Else
        routeLabel = "Raw Materials/Packaging"
    End If

    ' STEP 2: Build the preview. The preview routine must explicitly report success.
    SharePointImportStepOK = False
    BuildSharePointTransferPreview
    If Not SharePointImportStepOK Then
        MainImportFailureReason = "The SharePoint transfer preview could not be created."
        MsgBox "Import stopped after Step 2 (preview creation)." & vbCrLf & _
               "No production transfer was run.", vbExclamation, "SharePoint Import Stopped"
        Exit Sub
    End If

    previewCount = DCount("*", "SharePointTransferPreview")
    If previewCount = 0 Or previewCount <> stageCount Then
        SharePointImportStepOK = False
        MainImportFailureReason = "The preview row count did not match the staged row count. Staged: " & stageCount & "; preview: " & previewCount & "."
        MsgBox "Import stopped: the preview row count does not match staging." & vbCrLf & _
               "Staged rows: " & stageCount & vbCrLf & _
               "Preview rows: " & previewCount & vbCrLf & _
               "SourceDocumentData has not been transferred by this controller.", _
               vbExclamation, "Preview Count Mismatch"
        Exit Sub
    End If

    ' STEP 3: Transfer preview to the legacy validation input. The existing routine
    ' retains its own confirmation prompt before replacing SourceDocumentData.
    SharePointImportStepOK = False
    ImportSharePointPreviewToSourceDocumentData
    If Not SharePointImportStepOK Then
        MainImportFailureReason = "The preview-to-SourceDocumentData production transfer did not complete. Inspect SourceDocumentData before retrying."
        MsgBox "Import stopped at Step 3 (production transfer)." & vbCrLf & _
               "The transfer was cancelled or did not report successful completion." & vbCrLf & _
               "Inspect SourceDocumentData before retrying if an error occurred.", _
               vbExclamation, "SharePoint Import Stopped"
        Exit Sub
    End If

    If Not MainFullProcessRunning Then
        MsgBox "SharePoint import completed successfully!" & vbCrLf & vbCrLf & _
               "Import type: " & routeLabel & vbCrLf & _
               "Total item lines: " & previewCount, _
               vbInformation, "Import Completed"
    End If

    Exit Sub

ControllerError:
    MainImportFailureReason = "Import controller error " & Err.Number & ": " & Err.Description
    SharePointImportStepOK = False
    If Not MainFullProcessRunning Then
        MsgBox "The SharePoint import controller stopped unexpectedly." & vbCrLf & _
               "Error " & Err.Number & ": " & Err.Description & vbCrLf & vbCrLf & _
               "No further workflow steps will be run.", vbExclamation, "Import Controller Error"
    End If
End Sub

