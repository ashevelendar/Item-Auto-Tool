Attribute VB_Name = "ImportSharePointPreviewToSourceDocumentData_mod"
Option Compare Database
Option Explicit

' First production hand-off from the SharePoint preview into the existing legacy workflow.
' IMPORTANT: this clears SourceDocumentData and S21ItemCodesAX, just like the old Excel import button.
' It does not modify SharePointImportStage or SharePointTransferPreview.

Public Sub ImportSharePointPreviewToSourceDocumentData()
    SharePointImportStepOK = False
    On Error GoTo ErrorHandler

    Dim db As DAO.Database
    Dim previewCount As Long
    Dim insertedCount As Long

    Set db = CurrentDb
    EnsureFGReviewFieldsOnTable db, "SourceDocumentData"

    previewCount = DCount("*", "SharePointTransferPreview")
    If previewCount = 0 Then
        MsgBox "SharePointTransferPreview is empty." & vbCrLf & _
               "Import a request and build the preview first.", vbExclamation, "Nothing to Import"
        GoTo CleanExit
    End If

    If DCount("*", "SharePointTransferPreview", "ItemType Is Null OR ItemType=''") > 0 Then
        MsgBox "At least one preview row has no ItemType. SourceDocumentData was not changed.", _
               vbExclamation, "Import Stopped"
        GoTo CleanExit
    End If


    ' Match the existing Excel import workflow.
    db.Execute "DELETE FROM [SourceDocumentData]", dbFailOnError
    db.Execute "DELETE FROM [S21ItemCodesAX]", dbFailOnError

    ' Explicit field mapping. AutoNumber/calculated fields (ID, RecID, ItemSearchName,
    ' UoMConvFact) are left to Access and the existing table/query design.
    db.Execute _
        "INSERT INTO [SourceDocumentData] " & _
        "([ItemType],[Company],[ItemDesc],[S21ItemDesc],[SBCustName],[VATGroup]," & _
        "[SupplierItemDesc],[SuppItemCode],[Site],[Warehouse],[AX_Location],[StockedUOM]," & _
        "[ExistingAXItemCode],[Sys21ItemCode],[Sys21SuppCode],[AXItemCat],[AXProcurCat]," & _
        "[AXItemGroup],[AXSuppACNum],[AX SuppName],[AXPurchUnit],[AXPurchPricePerUnit]," & _
        "[NewAXItemCode],[ItemPackSize],[NetWeight],[SellingPrice],[CustGroup],[EDIItem]," & _
        "[GTIN],[M_SPromoItem],[FromDate],[ToDate],[ReceivingDepot]," & _
        "[CustomerItemCode],[DateRangeFrom],[WmiCubeVolume],[WmiCases]) " & _
        "SELECT [ItemType],[Company],[ItemDesc],[S21ItemDesc],[SBCustName],[VATGroup]," & _
        "[SupplierItemDesc],[SuppItemCode],[Site],[Warehouse],[AX_Location],[StockedUOM]," & _
        "[ExistingAXItemCode],[Sys21ItemCode],[Sys21SuppCode],[AXItemCat],[AXProcurCat]," & _
        "[AXItemGroup],[AXSuppACNum],[AX SuppName],[AXPurchUnit],[AXPurchPricePerUnit]," & _
        "[NewAXItemCode],[ItemPackSize],[NetWeight],[SellingPrice],[CustGroup],[EDIItem]," & _
        "[GTIN],[M_SPromoItem],[FromDate],[ToDate],[ReceivingDepot]," & _
        "[CustomerItemCode],[DateRangeFrom],[WmiCubeVolume],[WmiCases] " & _
        "FROM [SharePointTransferPreview]", dbFailOnError

    insertedCount = DCount("*", "SourceDocumentData")

    ' Reuse the existing lookup query from the Excel import process.
    DoCmd.SetWarnings False
    DoCmd.OpenQuery "AppendS21ItemCodesAX"
    DoCmd.SetWarnings True

    On Error Resume Next
    CurrentDb.Execute "UPDATE [SysInfo] SET [LastImport] = Now()", dbFailOnError
    Forms!main.Refresh
    On Error GoTo ErrorHandler

    SharePointImportStepOK = True

CleanExit:
    On Error Resume Next
    DoCmd.SetWarnings True
    Set db = Nothing
    Exit Sub

ErrorHandler:
    On Error Resume Next
    DoCmd.SetWarnings True
    MsgBox "SharePoint transfer failed." & vbCrLf & _
           "Error " & Err.Number & ": " & Err.Description & vbCrLf & vbCrLf & _
           "Check SourceDocumentData before retrying; this routine does not use transactions.", _
           vbExclamation, "SharePoint Transfer Error"
    Resume CleanExit
End Sub


Private Sub EnsureFGReviewFieldsOnTable(ByVal db As DAO.Database, ByVal tableName As String)
    EnsureFGTextField db, tableName, "CustomerItemCode", 255
    EnsureFGTextField db, tableName, "DateRangeFrom", 100
    EnsureFGTextField db, tableName, "WmiCubeVolume", 100
    EnsureFGTextField db, tableName, "WmiCases", 100
End Sub

Private Sub EnsureFGTextField(ByVal db As DAO.Database, ByVal tableName As String, ByVal fieldName As String, ByVal fieldSize As Integer)
    Dim tdf As DAO.TableDef
    Dim fld As DAO.Field
    Dim found As Boolean

    Set tdf = db.TableDefs(tableName)
    For Each fld In tdf.Fields
        If StrComp(fld.Name, fieldName, vbTextCompare) = 0 Then
            found = True
            Exit For
        End If
    Next fld

    If Not found Then
        tdf.Fields.Append tdf.CreateField(fieldName, dbText, fieldSize)
        tdf.Fields.Refresh
    End If
End Sub
