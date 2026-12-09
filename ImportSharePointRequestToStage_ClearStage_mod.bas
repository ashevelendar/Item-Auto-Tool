Attribute VB_Name = "ImportSharePointRequestToStage_ClearStage_mod"
Option Compare Database
Option Explicit

' Imports one SharePoint request into the local SharePointImportStage table using legacy ItemType codes.
' This module does NOT modify SourceDocumentData or any SharePoint records.
' Supports Item Release requests using the same detail-line structure as new items.
' Each line's own AX Item Code is copied into ExistingAXItemCode.
' Mapping: Finished Goods=FIN, Raw Material=ING, Packaging=PKG.
' Existing downstream post-processing remains responsible for applicable INT conversions.

Public Sub ImportSharePointRequestToStage_ClearStage()
    SharePointImportStepOK = False
    On Error GoTo ErrorHandler

    Dim db As DAO.Database
    Dim ws As DAO.Workspace
    Dim rsRequest As DAO.Recordset
    Dim rsSource As DAO.Recordset
    Dim rsStage As DAO.Recordset
    Dim requestInput As String
    Dim tokens() As String
    Dim token As Variant
    Dim tokenText As String
    Dim requestID As Long
    Dim requestType As String
    Dim whatType As String
    Dim companyValue As String
    Dim detailTable As String
    Dim sourceType As String
    Dim sql As String
    Dim itemTypeValue As String
    Dim importedCount As Long
    Dim totalImported As Long
    Dim batchRequestType As String
    Dim batchRoute As String
    Dim batchCompany As String
    Dim skippedMessage As String
    Dim fatalMessage As String
    Dim seenIDs As Object
    Dim validRequests As Collection
    Dim requestInfo As Variant
    Dim inTransaction As Boolean
    Dim savedErrNumber As Long
    Dim savedErrDescription As String

    requestInput = InputBox( _
        "Enter one or more SharePoint Request IDs, separated by commas or semicolons:" & vbCrLf & _
        "Example: 17578, 17579; 17580", _
        "SharePoint Import")
    If Len(Trim$(requestInput)) = 0 Then Exit Sub

    requestInput = Replace(requestInput, ";", ",")
    tokens = Split(requestInput, ",")
    Set db = CurrentDb
    Set validRequests = New Collection
    Set seenIDs = CreateObject("Scripting.Dictionary")
    seenIDs.CompareMode = 1 ' TextCompare

    ' Validate every supplied ID before touching the existing staging data.
    For Each token In tokens
        tokenText = Trim$(CStr(token))
        If Len(tokenText) = 0 Then GoTo NextToken

        If Not IsPositiveWholeNumberLegacyTypes(tokenText) Then
            skippedMessage = skippedMessage & vbCrLf & "- '" & tokenText & "': invalid Request ID."
            GoTo NextToken
        End If

        If CDbl(tokenText) > 2147483647# Then
            skippedMessage = skippedMessage & vbCrLf & "- '" & tokenText & "': Request ID is too large."
            GoTo NextToken
        End If

        requestID = CLng(tokenText)
        If seenIDs.exists(CStr(requestID)) Then
            skippedMessage = skippedMessage & vbCrLf & "- " & requestID & ": duplicate ID, skipped."
            GoTo NextToken
        End If
        seenIDs.Add CStr(requestID), True

        sql = "SELECT * FROM [Requests] WHERE [ID]=" & CStr(requestID)
        Set rsRequest = db.OpenRecordset(sql, dbOpenSnapshot)
        If rsRequest.EOF Then
            skippedMessage = skippedMessage & vbCrLf & "- " & requestID & ": not found."
            rsRequest.Close
            Set rsRequest = Nothing
            GoTo NextToken
        End If

        requestType = Trim$(GetFieldTextLegacyTypes(rsRequest, "Request Type"))
        whatType = Trim$(GetFieldTextLegacyTypes(rsRequest, "What Type"))
        companyValue = Trim$(GetFieldTextLegacyTypes(rsRequest, "AX Bakery Number"))
        rsRequest.Close
        Set rsRequest = Nothing

        If UCase$(requestType) <> "ITEM NEW" And UCase$(requestType) <> "ITEM RELEASE" Then
            skippedMessage = skippedMessage & vbCrLf & "- " & requestID & ": Request Type '" & requestType & "' is not supported."
            GoTo NextToken
        End If

        detailTable = GetDetailTableLegacyTypes(whatType)
        If Len(detailTable) = 0 Then
            skippedMessage = skippedMessage & vbCrLf & "- " & requestID & ": unsupported What Type '" & whatType & "'."
            GoTo NextToken
        End If
        If Len(companyValue) = 0 Then
            skippedMessage = skippedMessage & vbCrLf & "- " & requestID & ": AX Bakery Number is blank."
            GoTo NextToken
        End If

        If UCase$(whatType) = "FINISHED GOODS" Then
            sourceType = "FG"
            itemTypeValue = "FIN"
        Else
            sourceType = "RMPKG"
            Select Case UCase$(whatType)
                Case "RAW MATERIAL", "RAW MATERIALS", "INGREDIENT", "INGREDIENTS": itemTypeValue = "ING"
                Case "PACKAGING": itemTypeValue = "PKG"
                Case Else: itemTypeValue = vbNullString
            End Select
        End If

        sql = "SELECT * FROM [" & detailTable & "] WHERE [BatchID]=" & CStr(requestID)
        Set rsSource = db.OpenRecordset(sql, dbOpenSnapshot)
        If rsSource.EOF Then
            skippedMessage = skippedMessage & vbCrLf & "- " & requestID & ": no detail lines found in " & detailTable & "."
            rsSource.Close
            Set rsSource = Nothing
            GoTo NextToken
        End If
        rsSource.MoveLast
        importedCount = rsSource.RecordCount
        rsSource.Close
        Set rsSource = Nothing

        ' Only requests with actual detail rows establish or conflict with batch rules.
        If batchRequestType = vbNullString Then
            batchRequestType = UCase$(requestType)
            batchCompany = companyValue
            batchRoute = sourceType
        Else
            If UCase$(requestType) <> batchRequestType Then
                fatalMessage = "The selected requests mix Item New and Item Release. These must be imported in separate batches."
                GoTo BatchRejected
            End If
            If StrComp(companyValue, batchCompany, vbTextCompare) <> 0 Then
                fatalMessage = "The selected requests belong to different companies (AX Bakery Number). Import requests for one company at a time."
                GoTo BatchRejected
            End If
            If sourceType <> batchRoute Then
                fatalMessage = "The selected requests mix Finished Goods with Raw Materials/Packaging. These routes must be imported separately."
                GoTo BatchRejected
            End If
        End If

        ' Store only validated request metadata. Source rows are re-opened during staging.
        validRequests.Add Array(requestID, requestType, whatType, companyValue, detailTable, sourceType, itemTypeValue, importedCount)

NextToken:
        If Not rsRequest Is Nothing Then
            rsRequest.Close
            Set rsRequest = Nothing
        End If
        If Not rsSource Is Nothing Then
            rsSource.Close
            Set rsSource = Nothing
        End If
    Next token

    If validRequests.Count = 0 Then
        MsgBox "No valid requests were found. Existing staging records have not been changed." & _
               IIf(Len(skippedMessage) > 0, vbCrLf & vbCrLf & "Skipped requests:" & skippedMessage, vbNullString), _
               vbExclamation, "Nothing to Import"
        GoTo CleanExit
    End If

    ' Only after all IDs and batch compatibility are checked do we replace staging.
    Set ws = DBEngine.Workspaces(0)
    ws.BeginTrans
    inTransaction = True
    db.Execute "DELETE FROM [SharePointImportStage]", dbFailOnError
    Set rsStage = db.OpenRecordset("SharePointImportStage", dbOpenDynaset)

    For Each requestInfo In validRequests
        requestID = CLng(requestInfo(0))
        requestType = CStr(requestInfo(1))
        whatType = CStr(requestInfo(2))
        companyValue = CStr(requestInfo(3))
        detailTable = CStr(requestInfo(4))
        sourceType = CStr(requestInfo(5))
        itemTypeValue = CStr(requestInfo(6))

        sql = "SELECT * FROM [" & detailTable & "] WHERE [BatchID]=" & CStr(requestID)
        Set rsSource = db.OpenRecordset(sql, dbOpenSnapshot)

        Do While Not rsSource.EOF
            rsStage.AddNew
            rsStage.Fields("RequestID").value = requestID
            rsStage.Fields("SourceType").value = sourceType
            SetStageText rsStage, "Company", companyValue

            If sourceType = "FG" Then
                rsStage.Fields("ItemType").value = "FIN"
                SetStageText rsStage, "ItemDesc", BuildFinishedGoodsDescriptionLegacyTypes( _
                    rsSource, GetFieldTextLegacyTypes(rsSource, "Proposed Item Description"))
                SetStageText rsStage, "SBCustName", GetFieldTextLegacyTypes(rsSource, "SB Customer Name")
                SetStageText rsStage, "VATGroup", GetFieldTextLegacyTypes(rsSource, "Selling VAT Group")
                SetStageText rsStage, "Warehouse", GetFieldTextLegacyTypes(rsSource, "Warehouse")
                SetStageText rsStage, "StockedUOM", GetFieldTextLegacyTypes(rsSource, "AX Selling Unit")
                SetStageText rsStage, "ExistingAXItemCode", CleanExistingAXCode(GetFieldTextLegacyTypes(rsSource, "AX Item Code"))
                SetStageText rsStage, "Sys21ItemCode", GetFieldTextLegacyTypes(rsSource, "Sys 21 Item Code")
                SetStageText rsStage, "AXItemCat", GetFieldTextLegacyTypes(rsSource, "AX Item Category")
                SetStageText rsStage, "AXProcCat", GetFieldTextLegacyTypes(rsSource, "AX Sales Category")
                SetStageText rsStage, "AXItemGroup", GetFieldTextLegacyTypes(rsSource, "AX Item Group")
                SetStageText rsStage, "ItemPackSize", CleanNumericValue(GetFieldTextLegacyTypes(rsSource, "Case Size"))
                SetStageText rsStage, "NetWeight", CleanNumericValue(GetFieldTextLegacyTypes(rsSource, "Net Weight per Case"))
                SetStageText rsStage, "SellingPrice", GetFieldTextLegacyTypes(rsSource, "AX Selling Price Per Unit")
                SetStageText rsStage, "CustGroup", GetFieldTextLegacyTypes(rsSource, "Customer Group")
                SetStageText rsStage, "EDIItem", GetFieldTextLegacyTypes(rsSource, "EDI Item")
                SetStageText rsStage, "GTIN", GetFieldTextLegacyTypes(rsSource, "GTIN")
                SetStageText rsStage, "CustomerItemCode", GetFieldTextLegacyTypes(rsSource, "Customer Item Code")
                SetStageText rsStage, "DateRangeFrom", GetFieldTextLegacyTypes(rsSource, "Date Range From")
                SetStageText rsStage, "WmiCubeVolume", GetFieldTextLegacyTypes(rsSource, "WMI Data - Cube Volume")
                SetStageText rsStage, "WmiCases", GetFieldTextLegacyTypes(rsSource, "WMI Data - Cases")
                SetStageText rsStage, "FromDate", GetFieldDateTextLegacyTypes(rsSource, "From Date")
                SetStageText rsStage, "ToDate", GetFieldDateTextLegacyTypes(rsSource, "To Date")
                SetStageText rsStage, "ReceivingDepot", GetFieldTextLegacyTypes(rsSource, "Receiving Depot")
            Else
                rsStage.Fields("ItemType").value = itemTypeValue
                If itemTypeValue = "ING" Then
                    SetStageText rsStage, "ItemDesc", BuildRawMaterialDescription(rsSource, GetFieldTextLegacyTypes(rsSource, "Proposed Item Description"))
                Else
                    SetStageText rsStage, "ItemDesc", GetFieldTextLegacyTypes(rsSource, "Proposed Item Description")
                End If
                SetStageText rsStage, "SBCustName", GetFieldTextLegacyTypes(rsSource, "SB Customer")
                SetStageText rsStage, "VATGroup", GetFieldTextLegacyTypes(rsSource, "VAT Group")
                SetStageText rsStage, "SupplierItemDesc", GetFieldTextLegacyTypes(rsSource, "Supplier Item Description As Per Spec")
                SetStageText rsStage, "SuppItemCode", GetFieldTextLegacyTypes(rsSource, "Supplier Item Code As Per Spec")
                SetStageText rsStage, "Site", GetFieldTextLegacyTypes(rsSource, "Site")
                SetStageText rsStage, "Warehouse", GetFieldTextLegacyTypes(rsSource, "Warehouse")
                SetStageText rsStage, "AX_Location", GetFieldTextLegacyTypes(rsSource, "Receipt Location")
                SetStageText rsStage, "StockedUOM", GetFieldTextLegacyTypes(rsSource, "Stocked Unit of Measure")
                SetStageText rsStage, "ExistingAXItemCode", GetFieldTextLegacyTypes(rsSource, "AX Item Code")
                SetStageText rsStage, "Sys21ItemCode", GetFieldTextLegacyTypes(rsSource, "Sys 21 Item Code")
                SetStageText rsStage, "Sys21SuppCode", GetFieldTextLegacyTypes(rsSource, "Sys 21 Supplier Code")
                SetStageText rsStage, "AXItemCat", GetFieldTextLegacyTypes(rsSource, "AX Item Category")
                SetStageText rsStage, "AXProcCat", GetFieldTextLegacyTypes(rsSource, "AX Procurement Category")
                SetStageText rsStage, "AXItemGroup", GetFieldTextLegacyTypes(rsSource, "AX Item Group")
                SetStageText rsStage, "AXSuppACNum", GetFieldTextLegacyTypes(rsSource, "AX Supplier A/C Number")
                SetStageText rsStage, "AX SuppName", GetFieldTextLegacyTypes(rsSource, "AX Supplier Name")
                SetStageText rsStage, "AXPurchUnit", GetFieldTextLegacyTypes(rsSource, "AX Purchase Unit")
                SetStageText rsStage, "AXPurchPricePerUnit", GetFieldTextLegacyTypes(rsSource, "AX Purchase Price per Unit")
            End If

            rsStage.Update
            totalImported = totalImported + 1
            rsSource.MoveNext
        Loop

        rsSource.Close
        Set rsSource = Nothing
    Next requestInfo

    rsStage.Close
    Set rsStage = Nothing
    ws.CommitTrans
    inTransaction = False
    SharePointImportStepOK = True
    GoTo CleanExit

'    MsgBox validRequests.Count & " request(s) staged successfully." & vbCrLf & _
'           "Total item lines: " & totalImported & _
'          IIf(Len(skippedMessage) > 0, vbCrLf & vbCrLf & "Skipped requests:" & skippedMessage, vbNullString), _
'           IIf(Len(skippedMessage) > 0, vbExclamation, vbInformation), "SharePoint Import"
'    GoTo CleanExit

BatchRejected:
    MsgBox fatalMessage & vbCrLf & vbCrLf & _
           "The batch was rejected. Existing staging records have not been changed." & _
           IIf(Len(skippedMessage) > 0, vbCrLf & vbCrLf & "Other skipped requests:" & skippedMessage, vbNullString), _
           vbCritical, "Incompatible Request Batch"
    GoTo CleanExit

CleanExit:
    On Error Resume Next
    If Not rsStage Is Nothing Then rsStage.Close
    If Not rsSource Is Nothing Then rsSource.Close
    If Not rsRequest Is Nothing Then rsRequest.Close
    Set rsStage = Nothing
    Set rsSource = Nothing
    Set rsRequest = Nothing
    Set validRequests = Nothing
    Set seenIDs = Nothing
    Set db = Nothing
    Set ws = Nothing
    Exit Sub

ErrorHandler:
    savedErrNumber = Err.Number
    savedErrDescription = Err.Description
    On Error Resume Next
    If Not rsStage Is Nothing Then rsStage.Close
    If Not rsSource Is Nothing Then rsSource.Close
    If Not rsRequest Is Nothing Then rsRequest.Close
    If inTransaction Then ws.Rollback
    inTransaction = False
    MsgBox "The SharePoint import failed." & vbCrLf & vbCrLf & _
           "Error " & savedErrNumber & ": " & savedErrDescription & vbCrLf & vbCrLf & _
           "The staging transaction was rolled back, so the previous staging data should remain intact.", _
           vbExclamation, "SharePoint Import Error"
    Resume CleanExit
End Sub

Private Function GetDetailTableLegacyTypes(ByVal whatType As String) As String
    Select Case UCase$(Trim$(whatType))
        Case "FINISHED GOODS"
            GetDetailTableLegacyTypes = "Item Request - FG"

        Case "PACKAGING", "RAW MATERIALS", "RAW MATERIAL", "INGREDIENT", "INGREDIENTS"
            GetDetailTableLegacyTypes = "Item Request - RMPKG"

        Case Else
            GetDetailTableLegacyTypes = vbNullString
    End Select
End Function


Private Function IsPositiveWholeNumberLegacyTypes(ByVal valueText As String) As Boolean
    Dim numberValue As Double

    If Len(Trim$(valueText)) = 0 Then Exit Function
    If Not IsNumeric(valueText) Then Exit Function

    numberValue = CDbl(valueText)
    IsPositiveWholeNumberLegacyTypes = (numberValue >= 1 And numberValue = Fix(numberValue))
End Function


Private Function GetFieldTextLegacyTypes(ByVal rs As DAO.Recordset, ByVal fieldName As String) As String
    Dim fieldValue As Variant

    On Error GoTo FieldMissing
    fieldValue = rs.Fields(fieldName).value

    If IsNull(fieldValue) Or IsEmpty(fieldValue) Then
        GetFieldTextLegacyTypes = vbNullString
    Else
        GetFieldTextLegacyTypes = CleanAXText(fieldValue)
    End If

    Exit Function

FieldMissing:
    Err.Clear
    GetFieldTextLegacyTypes = vbNullString
End Function


Private Function GetFieldDateTextLegacyTypes(ByVal rs As DAO.Recordset, ByVal fieldName As String) As String
    Dim fieldValue As Variant

    On Error GoTo FieldMissing
    fieldValue = rs.Fields(fieldName).value

    If IsNull(fieldValue) Or IsEmpty(fieldValue) Then
        GetFieldDateTextLegacyTypes = vbNullString
    ElseIf IsDate(fieldValue) Then
        GetFieldDateTextLegacyTypes = Format$(CDate(fieldValue), "dd/mm/yyyy")
    Else
        GetFieldDateTextLegacyTypes = CStr(fieldValue)
    End If

    Exit Function

FieldMissing:
    Err.Clear
    GetFieldDateTextLegacyTypes = vbNullString
End Function



Private Sub SetStageText(ByVal rs As DAO.Recordset, ByVal fieldName As String, ByVal textValue As String)

    textValue = CleanAXText(textValue)

    ' Store blank values as Null rather than zero-length strings.
    If Len(textValue) = 0 Then
        rs.Fields(fieldName).value = Null
    Else
        rs.Fields(fieldName).value = textValue
    End If

End Sub




Private Function CleanExistingAXCode(ByVal rawValue As String) As String
    Dim i As Long
    Dim ch As String

    rawValue = Trim$(rawValue)

    ' AX codes must be exactly 6 characters.
    If Len(rawValue) <> 6 Then Exit Function

    ' AX codes must start with 1, 2 or 3.
    If Left$(rawValue, 1) < "1" Or Left$(rawValue, 1) > "3" Then Exit Function

    ' Every character must be a digit.
    For i = 1 To Len(rawValue)
        ch = Mid$(rawValue, i, 1)

        If ch < "0" Or ch > "9" Then Exit Function
    Next i

    CleanExistingAXCode = rawValue
End Function


Private Function CleanNumericValue(ByVal rawValue As String) As String
    rawValue = Trim$(rawValue)

    If Len(rawValue) = 0 Then Exit Function

    If IsNumeric(rawValue) Then
        CleanNumericValue = rawValue
    End If
End Function

Private Function BuildFinishedGoodsDescriptionLegacyTypes(ByVal rsSource As DAO.Recordset, ByVal OriginalDescription As String) As String

    Dim ItemType As String
    Dim customerItemCode As String
    Dim customerAbbreviation As String
    Dim customerName As String
    Dim descriptionText As String
    Dim result As String
    Dim parsedCode As String
    Dim parsedName As String

    ItemType = GetFinishedGoodsItemTypeLegacyTypes(rsSource)

    ' Customer Item Code is the numeric/customer-specific code used for standard FG.
    customerItemCode = CleanFinishedGoodsCustomerCodeLegacyTypes( _
        GetFieldTextLegacyTypes(rsSource, "Customer Item Code"))

    ' SB Customer Name contains values such as "BKR - Booker" or "BUD - Budgens".
    ' Keep the abbreviation for the AX description, not the full customer name.
    customerName = GetFieldTextLegacyTypes(rsSource, "SB Customer Name")
    ParseFinishedGoodsCustomerLegacyTypes customerName, parsedCode, parsedName
    customerAbbreviation = CleanFinishedGoodsCustomerCodeLegacyTypes(parsedCode)

    descriptionText = Trim$(OriginalDescription)

    Select Case ItemType
        Case "ASSEMBLY LEVEL"
            descriptionText = RemoveLeadingTokenLegacyTypes(descriptionText, "Assy")
            If Len(customerAbbreviation) > 0 Then
                descriptionText = RemoveLeadingTokenLegacyTypes(descriptionText, customerAbbreviation)
            End If
            result = "Assy"
            result = AppendFinishedGoodsPartLegacyTypes(result, customerAbbreviation)

        Case "SANDWICH LEVEL"
            descriptionText = RemoveLeadingTokenLegacyTypes(descriptionText, "SW")
            If Len(customerAbbreviation) > 0 Then
                descriptionText = RemoveLeadingTokenLegacyTypes(descriptionText, customerAbbreviation)
            End If
            result = "SW"
            result = AppendFinishedGoodsPartLegacyTypes(result, customerAbbreviation)

        Case Else
            ' Standard Finished Goods: Customer Item Code + SB customer abbreviation.
            If Len(customerItemCode) > 0 Then
                descriptionText = RemoveLeadingTokenLegacyTypes(descriptionText, customerItemCode)
            End If
            If Len(customerAbbreviation) > 0 Then
                descriptionText = RemoveLeadingTokenLegacyTypes(descriptionText, customerAbbreviation)
            End If
            result = customerItemCode
            result = AppendFinishedGoodsPartLegacyTypes(result, customerAbbreviation)
    End Select

    result = AppendFinishedGoodsPartLegacyTypes(result, descriptionText)

    ' AX permits a maximum of 62 characters. Trim only from the end.
    If Len(result) > 62 Then result = Left$(result, 62)

    BuildFinishedGoodsDescriptionLegacyTypes = Trim$(result)

End Function


Private Function GetFinishedGoodsItemTypeLegacyTypes(ByVal rsSource As DAO.Recordset) As String

    Dim ItemType As String

    ' Access exposes the SharePoint display value in Item Type1.
    ' The separate Item Type field returns the lookup value 0, so do not use it.
    ItemType = UCase$(Trim$(GetFieldTextLegacyTypes(rsSource, "Item Type1")))

    If InStr(1, ItemType, "ASSEMBLY LEVEL", vbTextCompare) > 0 Or ItemType = "ASSY" Then
        GetFinishedGoodsItemTypeLegacyTypes = "ASSEMBLY LEVEL"
    ElseIf InStr(1, ItemType, "SANDWICH LEVEL", vbTextCompare) > 0 Or ItemType = "SW" Then
        GetFinishedGoodsItemTypeLegacyTypes = "SANDWICH LEVEL"
    Else
        GetFinishedGoodsItemTypeLegacyTypes = "FINISHED GOODS"
    End If

End Function


Private Sub ParseFinishedGoodsCustomerLegacyTypes(ByVal rawCustomer As String, ByRef customerCode As String, ByRef customerName As String)

    Dim parts() As String
    Dim leftPart As String
    Dim tokens() As String

    customerCode = vbNullString
    customerName = Trim$(rawCustomer)
    If Len(customerName) = 0 Then Exit Sub

    If InStr(1, customerName, " - ", vbTextCompare) > 0 Then
        parts = Split(customerName, " - ")
        leftPart = Trim$(parts(0))
        customerName = Trim$(Mid$(rawCustomer, InStr(1, rawCustomer, " - ", vbTextCompare) + 3))
        tokens = Split(leftPart, " ")
        If UBound(tokens) >= 0 Then
            customerCode = Trim$(tokens(UBound(tokens)))
        End If
    End If

End Sub


Private Function RemoveLeadingTokenLegacyTypes(ByVal textValue As String, ByVal token As String) As String

    textValue = Trim$(textValue)
    token = Trim$(token)

    If Len(token) > 0 And Len(textValue) >= Len(token) Then
        If StrComp(Left$(textValue, Len(token)), token, vbTextCompare) = 0 Then
            If Len(textValue) = Len(token) Then
                textValue = vbNullString
            ElseIf Mid$(textValue, Len(token) + 1, 1) = " " Then
                textValue = Trim$(Mid$(textValue, Len(token) + 1))
            End If
        End If
    End If

    RemoveLeadingTokenLegacyTypes = textValue

End Function


Private Function GetFinishedGoodsCostGroupLegacyTypes(ByVal rsSource As DAO.Recordset) As String

    Dim costGroup As String
    Dim ItemType As String
    Dim AXItemGroup As String

    ' Prefer the explicit Cost Group field if the linked SharePoint table exposes it.
    costGroup = UCase$(Trim$(GetFirstNonBlankFieldTextLegacyTypes(rsSource, _
        Array("Cost Group", "CostGroup", "AX Cost Group", "AX CostGroup", "Item Cost Group"))))

    Select Case costGroup
        Case "FG", "FG - FINISHED GOODS", "FINISHED GOODS", "FINISHED GOOD"
            GetFinishedGoodsCostGroupLegacyTypes = "FG"
            Exit Function
        Case "AL", "AL - ASSEMBLY LEVEL", "ASSEMBLY LEVEL", "ASSEMBLY", "ASSY"
            GetFinishedGoodsCostGroupLegacyTypes = "AL"
            Exit Function
        Case "SW", "SW - SANDWICH LEVEL", "SANDWICH LEVEL", "SANDWICH"
            GetFinishedGoodsCostGroupLegacyTypes = "SW"
            Exit Function
    End Select

    ' Fallback to the form's Item Type when Cost Group is not populated or not present.
    ItemType = UCase$(Trim$(GetFirstNonBlankFieldTextLegacyTypes(rsSource, _
        Array("Item Type", "ItemType", "FG Item Type"))))

    If InStr(1, ItemType, "ASSEMBLY LEVEL", vbTextCompare) > 0 Or ItemType = "ASSY" Then
        GetFinishedGoodsCostGroupLegacyTypes = "AL"
        Exit Function
    End If

    If InStr(1, ItemType, "SANDWICH LEVEL", vbTextCompare) > 0 Or ItemType = "SW" Then
        GetFinishedGoodsCostGroupLegacyTypes = "SW"
        Exit Function
    End If

    ' Last fallback: AX Item Group uses labels such as "Assembly Level - 3200"
    ' and "Sandwich Level - 3100". Other item groups are treated as FG.
    AXItemGroup = UCase$(Trim$(GetFirstNonBlankFieldTextLegacyTypes(rsSource, _
        Array("AX Item Group", "AXItemGroup"))))

    If AXItemGroup = "AL" Or InStr(1, AXItemGroup, "ASSEMBLY LEVEL", vbTextCompare) > 0 _
        Or AXItemGroup = "3200" Or AXItemGroup = "03200" Then
        GetFinishedGoodsCostGroupLegacyTypes = "AL"
    ElseIf AXItemGroup = "SW" Or InStr(1, AXItemGroup, "SANDWICH LEVEL", vbTextCompare) > 0 _
        Or AXItemGroup = "3100" Or AXItemGroup = "03100" Then
        GetFinishedGoodsCostGroupLegacyTypes = "SW"
    Else
        ' The remaining Finished Goods requests use the standard FG convention.
        GetFinishedGoodsCostGroupLegacyTypes = "FG"
    End If

End Function


Private Function GetFirstNonBlankFieldTextLegacyTypes(ByVal rs As DAO.Recordset, ByVal fieldNames As Variant) As String

    Dim fieldName As Variant
    Dim fieldValue As String

    For Each fieldName In fieldNames
        fieldValue = Trim$(GetFieldTextLegacyTypes(rs, CStr(fieldName)))
        If Len(fieldValue) > 0 Then
            GetFirstNonBlankFieldTextLegacyTypes = fieldValue
            Exit Function
        End If
    Next fieldName

End Function


Private Function CleanFinishedGoodsCustomerCodeLegacyTypes(ByVal customerCode As String) As String

    customerCode = Trim$(customerCode)

    Select Case UCase$(customerCode)
        Case "", "N/A", "NA", "NOT APPLICABLE", "NOT AVAILABLE", "NONE", "NULL", "0", "0.0"
            CleanFinishedGoodsCustomerCodeLegacyTypes = vbNullString
        Case Else
            CleanFinishedGoodsCustomerCodeLegacyTypes = customerCode
    End Select

End Function


Private Function RemoveLeadingCustomerNameLegacyTypes(ByVal descriptionText As String, ByVal customerName As String) As String

    descriptionText = Trim$(descriptionText)
    customerName = Trim$(customerName)

    If Len(customerName) > 0 And Len(descriptionText) >= Len(customerName) Then
        If StrComp(Left$(descriptionText, Len(customerName)), customerName, vbTextCompare) = 0 Then
            If Len(descriptionText) = Len(customerName) Then
                descriptionText = vbNullString
            ElseIf Mid$(descriptionText, Len(customerName) + 1, 1) = " " Then
                descriptionText = Trim$(Mid$(descriptionText, Len(customerName) + 1))
            End If
        End If
    End If

    RemoveLeadingCustomerNameLegacyTypes = descriptionText

End Function


Private Function AppendFinishedGoodsPartLegacyTypes(ByVal currentText As String, ByVal newPart As String) As String

    currentText = Trim$(currentText)
    newPart = Trim$(newPart)

    If Len(newPart) = 0 Then
        AppendFinishedGoodsPartLegacyTypes = currentText
    ElseIf Len(currentText) = 0 Then
        AppendFinishedGoodsPartLegacyTypes = newPart
    Else
        AppendFinishedGoodsPartLegacyTypes = currentText & " " & newPart
    End If

End Function



Private Function BuildRawMaterialDescription(ByVal rsSource As DAO.Recordset, ByVal OriginalDescription As String) As String

    Dim result As String
    Dim storageValue As String
    Dim welfareValue As String
    Dim allergenValues As Collection
    Dim allergenCodes As String
    Dim existingCodes As String
    Dim codeArray() As String
    Dim i As Long

    result = Trim$(OriginalDescription)

    ' Extract existing allergen codes from the proposed description.
    ' Remove the existing suffix so it can be rebuilt only once.
    existingCodes = ExtractExistingAllergenCodesLegacyTypes(result)

    ' Read the actual SharePoint column name: Storage Temp.
    storageValue = GetFirstChoiceValueLegacyTypes(rsSource, Array("Storage Temp"))

    storageValue = Trim$(storageValue)

    Do While Len(storageValue) > 0 And Right$(storageValue, 1) = ","
        storageValue = Trim$(Left$(storageValue, Len(storageValue) - 1))
    Loop

    Select Case LCase$(Trim$(storageValue))
        Case "fresh"
            storageValue = "FR"
        Case "frozen", "frz"
            storageValue = "FZ"
        Case "ambient"
            storageValue = "AMB"
        Case "iqf"
            storageValue = "IQF"
        Case "intermediate bulk container"
            storageValue = "IBC"
        Case "tempered"
            storageValue = "TMP"
        Case Else
            storageValue = vbNullString
    End Select

    If Len(storageValue) > 0 Then
        result = AppendDescriptionPartLegacyTypes(result, storageValue)
    End If

    ' Read and abbreviate Welfare Standard.
    welfareValue = GetFirstChoiceValueLegacyTypes(rsSource, Array("Welfare Standard"))
    welfareValue = WelfareAbbreviationLegacyTypes(welfareValue)

    If Len(welfareValue) > 0 Then
        result = AppendDescriptionPartLegacyTypes(result, welfareValue)
    End If

    ' Start with the allergens already present in the proposed description.
    Set allergenValues = New Collection

    If Len(existingCodes) > 0 Then
        codeArray = Split(existingCodes, ".")

        For i = LBound(codeArray) To UBound(codeArray)
            If Len(Trim$(codeArray(i))) > 0 Then
                allergenValues.Add "*" & Trim$(codeArray(i)) & "*"
            End If
        Next i
    End If

    ' Add allergens selected in SharePoint.
    Dim sharePointAllergens As Collection
    Dim allergenValue As Variant

    Set sharePointAllergens = GetChoiceValuesLegacyTypes(rsSource, Array("Allergens"))

    For Each allergenValue In sharePointAllergens
        allergenValues.Add allergenValue
    Next allergenValue

    ' Combine, deduplicate and alphabetically sort all allergen codes.
    allergenCodes = AllergenCodesLegacyTypes(allergenValues)

    If Len(allergenCodes) > 0 Then
        result = AppendDescriptionPartLegacyTypes(result, "*" & allergenCodes & "*")
    End If

    BuildRawMaterialDescription = result

End Function



Private Function WelfareAbbreviationLegacyTypes(ByVal welfareText As String) As String

    Dim cleanText As String

    cleanText = Trim$(welfareText)
    If Len(cleanText) = 0 Then Exit Function

    Select Case LCase$(cleanText)
        Case "not applicable", "n/a"
            WelfareAbbreviationLegacyTypes = vbNullString
        Case "a list": WelfareAbbreviationLegacyTypes = "A List"
        Case "absolute": WelfareAbbreviationLegacyTypes = "Abs"
        Case "alcohol by volume": WelfareAbbreviationLegacyTypes = "ABV"
        Case "aquaculture stewardship council": WelfareAbbreviationLegacyTypes = "ASC"
        Case "bord bia": WelfareAbbreviationLegacyTypes = "BB"
        Case "best aquaculture practice": WelfareAbbreviationLegacyTypes = "BAP"
        Case "british meat processors association": WelfareAbbreviationLegacyTypes = "BMPA"
        Case "bmpa quality assured pork (or bqap)": WelfareAbbreviationLegacyTypes = "BQAP"
        Case "chef & farmer": WelfareAbbreviationLegacyTypes = "C&F"
        Case "clean dec": WelfareAbbreviationLegacyTypes = "CD"
        Case "denominazione di origine protetta": WelfareAbbreviationLegacyTypes = "DOP"
        Case "field to fork": WelfareAbbreviationLegacyTypes = "F2F"
        Case "fad-free": WelfareAbbreviationLegacyTypes = "FAD FREE"
        Case "freedom food": WelfareAbbreviationLegacyTypes = "FF"
        Case "free range": WelfareAbbreviationLegacyTypes = "Fr Rng"
        Case "fresh": WelfareAbbreviationLegacyTypes = "FR"
        Case "frozen": WelfareAbbreviationLegacyTypes = "FZ"
        Case "gluten free": WelfareAbbreviationLegacyTypes = "GF"
        Case "global gap": WelfareAbbreviationLegacyTypes = "GG"
        Case "highcare": WelfareAbbreviationLegacyTypes = "HC"
        Case "heat treated": WelfareAbbreviationLegacyTypes = "HT"
        Case "hinge sliced": WelfareAbbreviationLegacyTypes = "H/S"
        Case "higher welfare": WelfareAbbreviationLegacyTypes = "HWF"
        Case "individually quick frozen": WelfareAbbreviationLegacyTypes = "IQF"
        Case "low care": WelfareAbbreviationLegacyTypes = "LC"
        Case "linking environment & farming": WelfareAbbreviationLegacyTypes = "LEAF"
        Case "pork welfare standard": WelfareAbbreviationLegacyTypes = "LINK"
        Case "leg of mutton cut": WelfareAbbreviationLegacyTypes = "LMC"
        Case "mass balance": WelfareAbbreviationLegacyTypes = "MB"
        Case "meat processor quality assurance scheme": WelfareAbbreviationLegacyTypes = "MPQAS"
        Case "marine stewardship council": WelfareAbbreviationLegacyTypes = "MSC"
        Case "non egg": WelfareAbbreviationLegacyTypes = "NE"
        Case "nfc": WelfareAbbreviationLegacyTypes = "NFC"
        Case "outdoor bred": WelfareAbbreviationLegacyTypes = "ODB"
        Case "outdoor reared": WelfareAbbreviationLegacyTypes = "ODR"
        Case "organic": WelfareAbbreviationLegacyTypes = "Org"
        Case "pole & line": WelfareAbbreviationLegacyTypes = "P&L"
        Case "pasteurised": WelfareAbbreviationLegacyTypes = "Past"
        Case "prepared & trimmed": WelfareAbbreviationLegacyTypes = "PAT"
        Case "protected geographic indication": WelfareAbbreviationLegacyTypes = "PGI"
        Case "quality meat scotland": WelfareAbbreviationLegacyTypes = "QMS"
        Case "royal society for the prevention of cruelty to animals": WelfareAbbreviationLegacyTypes = "RSPCA"
        Case "roundtable on sustainable palm oil": WelfareAbbreviationLegacyTypes = "RSPO"
        Case "red tractor": WelfareAbbreviationLegacyTypes = "RT"
        Case "segregated": WelfareAbbreviationLegacyTypes = "SG"
        Case "select farms": WelfareAbbreviationLegacyTypes = "SF"
        Case "steam treated": WelfareAbbreviationLegacyTypes = "ST"
        Case "tesco nurture": WelfareAbbreviationLegacyTypes = "TN"
        Case "tesco welfare approved": WelfareAbbreviationLegacyTypes = "TWA"
        Case "uk higher welfare": WelfareAbbreviationLegacyTypes = "UKHW"
        Case "uk red tractor": WelfareAbbreviationLegacyTypes = "UKRT"
        Case "un-calibrated": WelfareAbbreviationLegacyTypes = "Uncal"
        Case "under thirty months": WelfareAbbreviationLegacyTypes = "UTM"
        Case "fishery improvement programme": WelfareAbbreviationLegacyTypes = "FIP"
        Case "quality wild venison scheme": WelfareAbbreviationLegacyTypes = "QWVS"
        Case Else
            ' Preserve values already supplied as abbreviations.
            WelfareAbbreviationLegacyTypes = cleanText
    End Select

End Function

Private Function AppendDescriptionPartLegacyTypes(ByVal currentDescription As String, ByVal newPart As String) As String

    currentDescription = Trim$(currentDescription)
    newPart = Trim$(newPart)

    If Len(newPart) = 0 Then
        AppendDescriptionPartLegacyTypes = currentDescription
    ElseIf Len(currentDescription) = 0 Then
        AppendDescriptionPartLegacyTypes = newPart
    ElseIf InStr(1, " " & currentDescription & " ", " " & newPart & " ", vbTextCompare) > 0 Then
        ' Prevent adding the exact same suffix token more than once.
        AppendDescriptionPartLegacyTypes = currentDescription
    Else
        AppendDescriptionPartLegacyTypes = currentDescription & " " & newPart
    End If

End Function


Private Function GetFirstChoiceValueLegacyTypes(ByVal rs As DAO.Recordset, ByVal fieldNames As Variant) As String

    Dim values As Collection

    Set values = GetChoiceValuesLegacyTypes(rs, fieldNames)

    If values.Count > 0 Then
        GetFirstChoiceValueLegacyTypes = CStr(values(1))
    Else
        GetFirstChoiceValueLegacyTypes = vbNullString
    End If

End Function


Private Function GetChoiceValuesLegacyTypes(ByVal rs As DAO.Recordset, ByVal fieldNames As Variant) As Collection

    Dim results As Collection
    Dim fieldName As Variant
    Dim fieldValue As Variant
    Dim childRS As DAO.Recordset2
    Dim childValue As Variant

    Set results = New Collection

    For Each fieldName In fieldNames

        Set childRS = Nothing
        Err.Clear

        ' SharePoint multi-value fields are exposed by DAO as a child Recordset2.
        On Error Resume Next
        Set childRS = rs.Fields(CStr(fieldName)).value

        If Err.Number = 0 And Not childRS Is Nothing Then
            Err.Clear
            On Error GoTo 0

            Do While Not childRS.EOF
                childValue = childRS.Fields(0).value

                If Not IsNull(childValue) And Not IsEmpty(childValue) Then
                    If Len(Trim$(CStr(childValue))) > 0 Then
                        results.Add CleanAXText(childValue)
                    End If
                End If

                childRS.MoveNext
            Loop

            childRS.Close
            Set childRS = Nothing

        Else
            ' Single-value choice fields are returned as ordinary scalar values.
            Err.Clear
            Set childRS = Nothing
            On Error GoTo 0

            On Error Resume Next
            fieldValue = rs.Fields(CStr(fieldName)).value

            If Err.Number = 0 Then
                If Not IsNull(fieldValue) And Not IsEmpty(fieldValue) Then
                    If Len(Trim$(CStr(fieldValue))) > 0 Then
                        results.Add CleanAXText(fieldValue)
                    End If
                End If
            End If

            Err.Clear
            On Error GoTo 0
        End If

    Next fieldName

    Set GetChoiceValuesLegacyTypes = results

End Function


Private Function AllergenCodesLegacyTypes(ByVal allergenValues As Collection) As String

    Dim codes As Object
    Dim allergenValue As Variant
    Dim allergenText As String
    Dim allergenCode As String
    Dim codeArray() As String
    Dim key As Variant
    Dim i As Long
    Dim j As Long
    Dim temp As String
    Dim result As String

    Set codes = CreateObject("Scripting.Dictionary")
    codes.CompareMode = vbTextCompare

    For Each allergenValue In allergenValues

        allergenText = Trim$(CStr(allergenValue))
        allergenCode = AllergenCodeFromSharePointLegacyTypes(allergenText)

        If Len(allergenCode) > 0 Then
            If Not codes.exists(allergenCode) Then
                codes.Add allergenCode, True
            End If
        End If

    Next allergenValue

    If codes.Count = 0 Then
        AllergenCodesLegacyTypes = vbNullString
        Exit Function
    End If

    ReDim codeArray(0 To codes.Count - 1)

    i = 0
    For Each key In codes.Keys
        codeArray(i) = CStr(key)
        i = i + 1
    Next key

    ' Alphabetical sort, independent of the order SharePoint returns choices.
    For i = LBound(codeArray) To UBound(codeArray) - 1
        For j = i + 1 To UBound(codeArray)
            If StrComp(codeArray(i), codeArray(j), vbTextCompare) > 0 Then
                temp = codeArray(i)
                codeArray(i) = codeArray(j)
                codeArray(j) = temp
            End If
        Next j
    Next i

    For i = LBound(codeArray) To UBound(codeArray)
        If Len(result) > 0 Then result = result & "."
        result = result & codeArray(i)
    Next i

    AllergenCodesLegacyTypes = result

End Function


Private Function AllergenCodeFromSharePointLegacyTypes(ByVal allergenText As String) As String

    Dim cleanText As String
    Dim openPos As Long
    Dim closePos As Long
    Dim code As String

    cleanText = Trim$(allergenText)

    If Len(cleanText) = 0 Then Exit Function

    Select Case LCase$(cleanText)
        Case "not applicable", "n/a", "cereals"
            Exit Function

        Case "celery", "celery *ce*"
            code = "CE"
        Case "cereals containing gluten", "cereals containing gluten *gl*"
            code = "GL"
        Case "cereals containing wheat", "cereals containing wheat *wh*"
            code = "WH"
        Case "cereals containing rye"
            code = "RY"
        Case "cereals containing barley", "cereals containing barley *ba*"
            code = "BA"
        Case "cereals containing oats", "cereals containing oats *oa*"
            code = "OA"
        Case "crustaceans", "crustaceans *cr*", "crustacean"
            code = "CR"
        Case "eggs", "eggs *eg*", "egg"
            code = "EG"
        Case "fish", "fish *fi*"
            code = "FI"
        Case "lupin", "lupin *lu*"
            code = "LU"
        Case "milk", "milk *mi*"
            code = "MI"
        Case "molluscs", "molluscs *mo*"
            code = "MO"
        Case "mustard", "mustard *mu*"
            code = "MU"
        Case "nuts", "nuts *nu*"
            code = "NU"
        Case "peanuts", "peanuts *pe*"
            code = "PE"
        Case "sesame seeds", "sesame seeds *se*", "sesame"
            code = "SE"
        Case "soya", "soya *so*"
            code = "SO"
        Case "sulphur dioxide", "sulphur dioxide *su*", "sulphites"
            code = "SU"
        Case Else
            ' Also accept values already supplied in *XX* form.
            openPos = InStr(1, cleanText, "*", vbBinaryCompare)
            If openPos > 0 Then
                closePos = InStr(openPos + 1, cleanText, "*", vbBinaryCompare)
                If closePos > openPos Then
                    code = UCase$(Trim$(Mid$(cleanText, openPos + 1, closePos - openPos - 1)))
                End If
            End If
    End Select

    AllergenCodeFromSharePointLegacyTypes = UCase$(Trim$(code))

End Function



Private Function ExtractExistingAllergenCodesLegacyTypes(ByRef descriptionText As String) As String

    Dim openPos As Long
    Dim closePos As Long
    Dim codes As String
    Dim i As Long
    Dim charCode As Long
    Dim currentChar As String

    descriptionText = Trim$(descriptionText)

    ' Only recognise an allergen suffix at the end of the description.
    closePos = Len(descriptionText)

    If closePos = 0 Then Exit Function
    If Right$(descriptionText, 1) <> "*" Then Exit Function

    openPos = InStrRev(descriptionText, "*", closePos - 1)

    If openPos = 0 Then Exit Function
    If openPos = closePos Then Exit Function

    codes = UCase$(Trim$(Mid$(descriptionText, openPos + 1, closePos - openPos - 1)))

    If Len(codes) = 0 Then Exit Function

    ' Only accept codes containing letters and dots.
    For i = 1 To Len(codes)

        currentChar = Mid$(codes, i, 1)
        charCode = AscW(currentChar)

        If Not ((charCode >= 65 And charCode <= 90) Or currentChar = ".") Then
            Exit Function
        End If

    Next i

    ' Remove the original suffix from the description.
    descriptionText = Trim$(Left$(descriptionText, openPos - 1))

    ExtractExistingAllergenCodesLegacyTypes = codes

End Function



' Adds the extra Finished Good review fields to the staging table when needed.
Private Sub EnsureFGReviewFieldsOnTable(ByVal db As DAO.Database, ByVal tableName As String)
    EnsureTextFieldFG db, tableName, "CustomerItemCode", 255
    EnsureTextFieldFG db, tableName, "DateRangeFrom", 100
    EnsureTextFieldFG db, tableName, "WmiCubeVolume", 100
    EnsureTextFieldFG db, tableName, "WmiCases", 100
End Sub

Private Sub EnsureTextFieldFG(ByVal db As DAO.Database, ByVal tableName As String, ByVal fieldName As String, ByVal fieldSize As Integer)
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
