Attribute VB_Name = "BuildSharePointTransferPreview_mod"
Option Compare Database
Option Explicit

' Number of AX Item Group translations automatically added while building the current preview.
Public AutoAddedAXItemGroupCount As Long

' SAFETY-FIRST PREVIEW ONLY.
' Reads SharePointImportStage and writes a separate SharePointTransferPreview table.
' Does NOT clear or modify SourceDocumentData, S21ItemCodesAX, SharePoint lists, or export files.
' Once the preview has been checked, a separate production transfer can be built.

Public Sub BuildSharePointTransferPreview()
    SharePointImportStepOK = False
    AutoAddedAXItemGroupCount = 0
    On Error GoTo ErrorHandler

    Dim db As DAO.Database
    Dim rsStage As DAO.Recordset
    Dim rsPreview As DAO.Recordset
    Dim requestID As Long
    Dim rowCount As Long
    Dim sourceType As String
    Dim warehouseLabel As String
    Dim siteCode As String
    Dim warehouseCode As String
    Dim locationCode As String
    Dim companyCode As String
    Dim siteLabel As String
    Dim axItemGroupLabel As String
    Dim axItemGroupCode As String

    Set db = CurrentDb

    If DCount("*", "SharePointImportStage") = 0 Then
        MsgBox "SharePointImportStage is empty. Import a SharePoint request first.", vbExclamation, "Nothing to Preview"
        GoTo CleanExit
    End If

    EnsurePreviewTable db
    EnsurePreviewReviewFields db

    ' Only the preview table is cleared. The live legacy table is never touched.
    db.Execute "DELETE FROM [SharePointTransferPreview]", dbFailOnError

    Set rsStage = db.OpenRecordset("SELECT * FROM [SharePointImportStage] ORDER BY [StageID]", dbOpenSnapshot)
    Set rsPreview = db.OpenRecordset("SharePointTransferPreview", dbOpenDynaset)

    Do While Not rsStage.EOF
        sourceType = UCase$(Trim$(NzText(rsStage.Fields("SourceType").value)))
        companyCode = ExtractCodeBeforeDash(NzText(rsStage.Fields("Company").value))
        siteLabel = NzText(rsStage.Fields("Site").value)
        warehouseLabel = NzText(rsStage.Fields("Warehouse").value)

        siteCode = vbNullString
        warehouseCode = vbNullString
        locationCode = vbNullString

        If sourceType = "FG" Then
            ' FG SharePoint Warehouse label example: CHW - OAK - DC (Oak Meadow)
            ' Legacy fields: Site=CHW, Warehouse=OAK, AX_Location=DC.
            ParseFinishedGoodsWarehouse warehouseLabel, siteCode, warehouseCode, locationCode
        Else
            ' RMPKG has separate fields. Site can be a descriptive label such as BAG - Ashton G...
            siteCode = ExtractCodeBeforeDash(siteLabel)
            warehouseCode = ExtractCodeBeforeDash(warehouseLabel)
            locationCode = NzText(rsStage.Fields("AX_Location").value)
        End If

        rsPreview.AddNew
        rsPreview.Fields("RequestID").value = NzLong(rsStage.Fields("RequestID").value)
        rsPreview.Fields("SourceType").value = sourceType
        SetPreviewText rsPreview, "ItemType", NzText(rsStage.Fields("ItemType").value)
        rsPreview.Fields("Company").value = companyCode
        SetPreviewText rsPreview, "ItemDesc", NzText(rsStage.Fields("ItemDesc").value)
        SetPreviewText rsPreview, "S21ItemDesc", NzText(rsStage.Fields("S21ItemDesc").value)
        SetPreviewText rsPreview, "SBCustName", NzText(rsStage.Fields("SBCustName").value)
        SetPreviewText rsPreview, "VATGroup", TranslateSharePointValue(sourceType, "VATGroup", NzText(rsStage.Fields("VATGroup").value), companyCode)
        SetPreviewText rsPreview, "SupplierItemDesc", NzText(rsStage.Fields("SupplierItemDesc").value)
        SetPreviewText rsPreview, "SuppItemCode", NzText(rsStage.Fields("SuppItemCode").value)
        rsPreview.Fields("Site").value = siteCode
        rsPreview.Fields("Warehouse").value = warehouseCode
        rsPreview.Fields("AX_Location").value = locationCode
        SetPreviewText rsPreview, "StockedUOM", TranslateSharePointValue(sourceType, "StockedUOM", NzText(rsStage.Fields("StockedUOM").value), companyCode)
        SetPreviewText rsPreview, "ExistingAXItemCode", NzText(rsStage.Fields("ExistingAXItemCode").value)
        SetPreviewText rsPreview, "Sys21ItemCode", NzText(rsStage.Fields("Sys21ItemCode").value)
        SetPreviewText rsPreview, "Sys21SuppCode", NzText(rsStage.Fields("Sys21SuppCode").value)
        SetPreviewText rsPreview, "AXItemCat", TranslateSharePointValue(sourceType, "AXItemCat", NzText(rsStage.Fields("AXItemCat").value), companyCode)
        ' The legacy ImportAccess mapping carries the selected FG AX Sales Category
        ' into the legacy AXProcurCat validation field. Preserve it for FG and RMPKG.
        SetPreviewText rsPreview, "AXProcurCat", TranslateSharePointValue(sourceType, "AXProcurCat", NzText(rsStage.Fields("AXProcCat").value), companyCode)
        ' AX Item Group values may arrive as a new display label such as "Plant Bread - 0008".
        ' Add a valid missing mapping BEFORE translating and writing the preview, so the
        ' current import receives the AX code and does not require a manual reimport.
        axItemGroupLabel = Trim$(NzText(rsStage.Fields("AXItemGroup").value))
        If TryParseAXItemGroupLabel(axItemGroupLabel, axItemGroupCode) Then
            If EnsureAXItemGroupTranslation(sourceType, axItemGroupLabel, axItemGroupCode, companyCode) Then
                AutoAddedAXItemGroupCount = AutoAddedAXItemGroupCount + 1
            End If
        End If
        SetPreviewText rsPreview, "AXItemGroup", TranslateSharePointValue(sourceType, "AXItemGroup", axItemGroupLabel, companyCode)
        SetPreviewText rsPreview, "AXSuppACNum", NzText(rsStage.Fields("AXSuppACNum").value)
        SetPreviewText rsPreview, "AX SuppName", NzText(rsStage.Fields("AX SuppName").value)
        SetPreviewText rsPreview, "AXPurchUnit", TranslateSharePointValue(sourceType, "StockedUOM", NzText(rsStage.Fields("AXPurchUnit").value), companyCode)
        SetPreviewText rsPreview, "AXPurchPricePerUnit", NzText(rsStage.Fields("AXPurchPricePerUnit").value)
        SetPreviewText rsPreview, "NewAXItemCode", vbNullString
        SetPreviewText rsPreview, "ItemPackSize", NzText(rsStage.Fields("ItemPackSize").value)
        SetPreviewText rsPreview, "NetWeight", NzText(rsStage.Fields("NetWeight").value)
        SetPreviewText rsPreview, "SellingPrice", NzText(rsStage.Fields("SellingPrice").value)
        SetPreviewText rsPreview, "CustGroup", TranslateSharePointValue(sourceType, "CustGroup", NzText(rsStage.Fields("CustGroup").value), companyCode)
        SetPreviewText rsPreview, "EDIItem", NzText(rsStage.Fields("EDIItem").value)
        SetPreviewText rsPreview, "GTIN", CleanGTIN(NzText(rsStage.Fields("GTIN").value))
        SetPreviewText rsPreview, "CustomerItemCode", NzText(rsStage.Fields("CustomerItemCode").value)
        SetPreviewText rsPreview, "DateRangeFrom", NzText(rsStage.Fields("DateRangeFrom").value)
        SetPreviewText rsPreview, "WmiCubeVolume", NzText(rsStage.Fields("WmiCubeVolume").value)
        SetPreviewText rsPreview, "WmiCases", NzText(rsStage.Fields("WmiCases").value)
        SetPreviewText rsPreview, "M_SPromoItem", NzText(rsStage.Fields("M_SPromoItem").value)
        SetPreviewText rsPreview, "FromDate", NzText(rsStage.Fields("FromDate").value)
        SetPreviewText rsPreview, "ToDate", NzText(rsStage.Fields("ToDate").value)
        SetPreviewText rsPreview, "ReceivingDepot", NzText(rsStage.Fields("ReceivingDepot").value)
        SetPreviewText rsPreview, "MappingNote", BuildMappingNote(sourceType, warehouseLabel, siteLabel, siteCode, warehouseCode, locationCode)
        rsPreview.Update

        rowCount = rowCount + 1
        rsStage.MoveNext
    Loop

    SharePointImportStepOK = True

CleanExit:
    On Error Resume Next
    If Not rsPreview Is Nothing Then rsPreview.Close
    If Not rsStage Is Nothing Then rsStage.Close
    Set rsPreview = Nothing
    Set rsStage = Nothing
    Set db = Nothing
    Exit Sub

ErrorHandler:
    MsgBox "Could not build the SharePoint transfer preview." & vbCrLf & _
           "Error " & Err.Number & ": " & Err.Description & vbCrLf & vbCrLf & _
           "SourceDocumentData was not changed.", vbExclamation, "Preview Error"
    Resume CleanExit
End Sub



Private Function TryParseAXItemGroupLabel(ByVal labelText As String, ByRef AXCode As String) As Boolean
    Dim dashPos As Long
    Dim descriptionText As String
    Dim codeText As String
    Dim i As Long
    Dim ch As String

    AXCode = vbNullString
    labelText = Trim$(labelText)
    dashPos = InStrRev(labelText, " - ")
    If dashPos <= 1 Or dashPos + 3 > Len(labelText) Then Exit Function

    descriptionText = Trim$(Left$(labelText, dashPos - 1))
    codeText = Trim$(Mid$(labelText, dashPos + 3))
    If Len(descriptionText) = 0 Or Len(codeText) = 0 Then Exit Function

    ' Accept numeric codes of any length and preserve leading zeroes.
    For i = 1 To Len(codeText)
        ch = Mid$(codeText, i, 1)
        If ch < "0" Or ch > "9" Then Exit Function
    Next i

    AXCode = codeText
    TryParseAXItemGroupLabel = True
End Function


Private Sub SetPreviewText(ByVal rs As DAO.Recordset, ByVal fieldName As String, ByVal textValue As String)

    textValue = CleanAXText(textValue)

    If Len(textValue) = 0 Then
        rs.Fields(fieldName).value = Null
    Else
        rs.Fields(fieldName).value = textValue
    End If

End Sub


Private Sub EnsurePreviewTable(ByVal db As DAO.Database)
    Dim tdf As DAO.TableDef
    Dim exists As Boolean

    On Error Resume Next
    Set tdf = db.TableDefs("SharePointTransferPreview")
    exists = (Err.Number = 0)
    Err.Clear
    On Error GoTo 0

    If exists Then Exit Sub

    Set tdf = db.CreateTableDef("SharePointTransferPreview")
    AddTextField tdf, "RequestID", 20
    AddTextField tdf, "SourceType", 20
    AddTextField tdf, "ItemType", 20
    AddTextField tdf, "Company", 50
    AddTextField tdf, "ItemDesc", 255
    AddTextField tdf, "S21ItemDesc", 255
    AddTextField tdf, "SBCustName", 255
    AddTextField tdf, "VATGroup", 255
    AddTextField tdf, "SupplierItemDesc", 255
    AddTextField tdf, "SuppItemCode", 255
    AddTextField tdf, "Site", 100
    AddTextField tdf, "Warehouse", 100
    AddTextField tdf, "AX_Location", 100
    AddTextField tdf, "StockedUOM", 100
    AddTextField tdf, "ExistingAXItemCode", 255
    AddTextField tdf, "Sys21ItemCode", 255
    AddTextField tdf, "Sys21SuppCode", 255
    AddTextField tdf, "AXItemCat", 255
    AddTextField tdf, "AXProcurCat", 255
    AddTextField tdf, "AXItemGroup", 255
    AddTextField tdf, "AXSuppACNum", 255
    AddTextField tdf, "AX SuppName", 255
    AddTextField tdf, "AXPurchUnit", 255
    AddTextField tdf, "AXPurchPricePerUnit", 255
    AddTextField tdf, "NewAXItemCode", 255
    AddTextField tdf, "ItemPackSize", 255
    AddTextField tdf, "NetWeight", 255
    AddTextField tdf, "SellingPrice", 255
    AddTextField tdf, "CustGroup", 255
    AddTextField tdf, "EDIItem", 255
    AddTextField tdf, "GTIN", 255
    AddTextField tdf, "M_SPromoItem", 255
    AddTextField tdf, "FromDate", 255
    AddTextField tdf, "ToDate", 255
    AddTextField tdf, "ReceivingDepot", 255
    AddTextField tdf, "MappingNote", 255
    AddTextField tdf, "CustomerItemCode", 255
    AddTextField tdf, "DateRangeFrom", 100
    AddTextField tdf, "WmiCubeVolume", 100
    AddTextField tdf, "WmiCases", 100
    db.TableDefs.Append tdf
    db.TableDefs.Refresh
End Sub

Private Sub AddTextField(ByVal tdf As DAO.TableDef, ByVal fieldName As String, ByVal fieldSize As Integer)
    tdf.Fields.Append tdf.CreateField(fieldName, dbText, fieldSize)
End Sub

Private Sub ParseFinishedGoodsWarehouse(ByVal labelText As String, ByRef siteCode As String, ByRef warehouseCode As String, ByRef locationCode As String)
    Dim cleanText As String
    Dim bracketPos As Long
    Dim parts() As String

    cleanText = Trim$(labelText)
    bracketPos = InStr(1, cleanText, "(", vbTextCompare)
    If bracketPos > 0 Then cleanText = Trim$(Left$(cleanText, bracketPos - 1))

    parts = Split(cleanText, "-")
    If UBound(parts) >= 0 Then siteCode = Trim$(parts(0))
    If UBound(parts) >= 1 Then warehouseCode = Trim$(parts(1))
    If UBound(parts) >= 2 Then locationCode = Trim$(parts(2))
End Sub

Private Function ExtractCodeBeforeDash(ByVal labelText As String) As String
    Dim cleanText As String
    Dim dashPos As Long

    cleanText = Trim$(labelText)
    dashPos = InStr(1, cleanText, "-", vbTextCompare)
    If dashPos > 0 Then cleanText = Trim$(Left$(cleanText, dashPos - 1))
    ExtractCodeBeforeDash = cleanText
End Function

Private Function BuildMappingNote(ByVal sourceType As String, ByVal warehouseLabel As String, ByVal siteLabel As String, _
                                  ByVal siteCode As String, ByVal warehouseCode As String, ByVal locationCode As String) As String
    If sourceType = "FG" Then
        If Len(Trim$(warehouseLabel)) = 0 Or Len(siteCode) = 0 Or Len(warehouseCode) = 0 Or Len(locationCode) = 0 Then
            BuildMappingNote = "CHECK: FG Warehouse label did not yield all 3 codes. Original=[" & warehouseLabel & "]"
        Else
            BuildMappingNote = "FG parsed from Warehouse label: " & warehouseLabel
        End If
    Else
        If Len(Trim$(siteLabel)) = 0 Or Len(siteCode) = 0 Or Len(warehouseCode) = 0 Then
            BuildMappingNote = "CHECK: RMPKG Site/Warehouse mapping. Site=[" & siteLabel & "], Warehouse=[" & warehouseCode & "]"
        Else
            BuildMappingNote = "RMPKG uses separate Site, Warehouse and Receipt Location fields"
        End If
    End If
End Function

Private Function NzText(ByVal value As Variant) As String
    If IsNull(value) Or IsEmpty(value) Then
        NzText = vbNullString
    Else
        NzText = CStr(value)
    End If
End Function


Private Function CleanGTIN(ByVal rawValue As String) As String
    Dim i As Long
    Dim ch As String

    rawValue = Trim$(rawValue)

    If Len(rawValue) = 0 Then Exit Function

    For i = 1 To Len(rawValue)
        ch = Mid$(rawValue, i, 1)

        ' Reject the whole value if any character is not a digit.
        If ch < "0" Or ch > "9" Then
            CleanGTIN = vbNullString
            Exit Function
        End If
    Next i

    ' Return the original digit string so leading zeros are preserved.
    CleanGTIN = rawValue
End Function

Private Function NzLong(ByVal value As Variant) As Long
    If IsNull(value) Or IsEmpty(value) Or Not IsNumeric(value) Then
        NzLong = 0
    Else
        NzLong = CLng(value)
    End If
End Function




Private Sub EnsurePreviewReviewFields(ByVal db As DAO.Database)
    EnsurePreviewTextField db, "CustomerItemCode", 255
    EnsurePreviewTextField db, "DateRangeFrom", 100
    EnsurePreviewTextField db, "WmiCubeVolume", 100
    EnsurePreviewTextField db, "WmiCases", 100
End Sub

Private Sub EnsurePreviewTextField(ByVal db As DAO.Database, ByVal fieldName As String, ByVal fieldSize As Integer)
    Dim tdf As DAO.TableDef
    Dim fld As DAO.Field
    Dim found As Boolean

    Set tdf = db.TableDefs("SharePointTransferPreview")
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
