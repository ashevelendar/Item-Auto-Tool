Attribute VB_Name = "CreateAndLoadTranslationTable_mod"
Option Compare Database
Option Explicit

' Creates/refreshes TranslationTable from the user's update.xlsx workbook.
' It does not change SharePointImportStage, SharePointTransferPreview,
' SourceDocumentData, AllPassFail, or any live AX table.
'
' Import supported mappings from update.xlsx:
'   List:       StockedUOM, VATGroup, AXItemGroup, AXProcurCat
'   List FG:    StockedUOM, AXItemGroup, CustGroup, VATGroup, AXItemCat
'
' Add additional mappings only after confirming the source/target columns.

Public Sub CreateAndLoadTranslationTable()
    On Error GoTo ErrHandler

    Dim filePath As String
    Dim xl As Object, wb As Object
    Dim ws As Object
    Dim db As DAO.Database
    Dim rs As DAO.Recordset
    Dim added As Long

    filePath = PickWorkbookPath()
    If Len(filePath) = 0 Then Exit Sub

    Set db = CurrentDb
    EnsureTranslationTable db

    Set xl = CreateObject("Excel.Application")
    xl.Visible = False
    xl.DisplayAlerts = False
    Set wb = xl.Workbooks.Open(filePath, False, True) ' Read-only

    ' Refresh only mappings imported from this workbook. Table is dedicated to these mappings.
    db.Execute "DELETE FROM TranslationTable", dbFailOnError
    Set rs = db.OpenRecordset("TranslationTable", dbOpenDynaset, dbAppendOnly)

    Set ws = wb.Worksheets("List")
    ' List!AK (37): AX Unit labels such as "CA - Case". Stored value is the prefix.
    added = added + ImportUnitMappings(ws, 37, "RMPKG", rs, "List")
    ' List!AL (38): VAT Group values are already AX codes.
    added = added + ImportSelfMappings(ws, 38, "VATGroup", "RMPKG", rs, "List")
    ' List!BY:BZ (77:78): AX Item Group label and its stored code.
    added = added + ImportPairMappings(ws, 77, 78, "AXItemGroup", "RMPKG", rs, "List", False)
    ' List!BA:BS contain the selectable procurement subcategories. Each column
    ' header is a parent category label (e.g. "Cooked Red Meat - 45").
    ' Match that header to List!AX:AY and map each child value to its AX code.
    added = added + ImportProcurementCategoryMappings(ws, 53, 71, 50, 51, "AXProcurCat", "RMPKG", rs, "List")

    Set ws = wb.Worksheets("List FG")
    ' List FG!G (7): unit labels such as "EA - Each".
    added = added + ImportUnitMappings(ws, 7, "FG", rs, "List FG")
    ' List FG!B (2): item-group labels end in the AX code, e.g. "Desserts - 17001".
    added = added + ImportTrailingCodeMappings(ws, 2, "AXItemGroup", "FG", rs, "List FG")
    ' Customer group display labels map to the short code used by the old ImportAccess form.
    ' N=CustomerGroup FI, P=short code (e.g. "AMA - Amazon" -> "AMA").
    added = added + ImportPairMappings(ws, 14, 16, "CustGroup", "FG", rs, "List FG", False)
    ' VAT options in the customer-specific columns K:M are already AX VAT codes.
    added = added + ImportSelfMappingsInColumns(ws, Array(11, 12, 13), "VATGroup", "FG", rs, "List FG")
    ' The legacy FG template uses AX Item Category 5000 for FG rows.
    AddTranslation rs, "FG", "AXItemCat", "Finished Goods", "5000", "", "List FG (legacy template default)"
    AddTranslation rs, "FG", "AXItemCat", "Finished Goods - 5000", "5000", "", "List FG (legacy template default)"
    added = added + 2

    rs.Close
    wb.Close False
    xl.Quit
    Set rs = Nothing: Set ws = Nothing: Set wb = Nothing: Set xl = Nothing: Set db = Nothing

    MsgBox "TranslationTable created/refreshed from:" & vbCrLf & filePath & vbCrLf & vbCrLf & _
           "Mappings loaded: " & added & vbCrLf & vbCrLf & _
           "No staging, preview, legacy data, validation query, or AX data was changed.", _
           vbInformation, "Translation Table Loaded"
    Exit Sub

ErrHandler:
    On Error Resume Next
    If Not rs Is Nothing Then rs.Close
    If Not wb Is Nothing Then wb.Close False
    If Not xl Is Nothing Then xl.Quit
    MsgBox "Could not load TranslationTable." & vbCrLf & "Error " & Err.Number & ": " & Err.Description, _
           vbExclamation, "Translation Table Error"
End Sub

Private Sub EnsureTranslationTable(ByVal db As DAO.Database)
    Dim tdf As DAO.TableDef
    On Error Resume Next
    Set tdf = db.TableDefs("TranslationTable")
    If Err.Number = 0 Then
        Err.Clear
        On Error GoTo 0
        Exit Sub
    End If
    Err.Clear
    On Error GoTo 0

    Set tdf = db.CreateTableDef("TranslationTable")
    Dim fldID As DAO.Field
    Set fldID = tdf.CreateField("TranslationID", dbLong)
    fldID.Attributes = dbAutoIncrField
    tdf.Fields.Append fldID
    AddTextField tdf, "RequestType", 20
    AddTextField tdf, "FieldName", 64
    AddTextField tdf, "SharePointValue", 255
    AddTextField tdf, "AccessValue", 255
    AddTextField tdf, "CompanyCode", 20
    AddTextField tdf, "SourceSheet", 64
    AddTextField tdf, "IsActive", 1
    db.TableDefs.Append tdf
    db.TableDefs.Refresh
End Sub

Private Sub AddTextField(ByVal tdf As DAO.TableDef, ByVal fieldName As String, ByVal fieldSize As Integer)
    tdf.Fields.Append tdf.CreateField(fieldName, dbText, fieldSize)
End Sub

Private Function PickWorkbookPath() As String
    Dim fd As Object
    Set fd = Application.FileDialog(3) ' msoFileDialogFilePicker
    With fd
        .Title = "Select update.xlsx (translation source workbook)"
        .AllowMultiSelect = False
        .Filters.Clear
        .Filters.Add "Excel workbooks", "*.xlsx;*.xlsm;*.xls"
        If .Show <> -1 Then
            PickWorkbookPath = vbNullString
        Else
            PickWorkbookPath = .SelectedItems(1)
        End If
    End With
End Function

Private Function ImportUnitMappings(ByVal ws As Object, ByVal col As Long, ByVal requestType As String, _
                                    ByVal rs As DAO.Recordset, ByVal sourceSheet As String) As Long
    Dim r As Long, lastRow As Long, label As String, code As String, n As Long, p As Long
    lastRow = ws.Cells(ws.Rows.Count, col).End(-4162).Row ' xlUp
    For r = 2 To lastRow
        label = CellText(ws.Cells(r, col).value)
        If Len(label) > 0 Then
            p = InStr(1, label, " - ", vbTextCompare)
            If p > 0 Then
                code = Trim$(Left$(label, p - 1))
                AddTranslation rs, requestType, "StockedUOM", label, code, "", sourceSheet
                n = n + 1
            End If
        End If
    Next r
    ImportUnitMappings = n
End Function

Private Function ImportSelfMappings(ByVal ws As Object, ByVal col As Long, ByVal fieldName As String, _
                                    ByVal requestType As String, ByVal rs As DAO.Recordset, ByVal sourceSheet As String) As Long
    Dim cols As Variant
    cols = Array(col)
    ImportSelfMappings = ImportSelfMappingsInColumns(ws, cols, fieldName, requestType, rs, sourceSheet)
End Function

Private Function ImportSelfMappingsInColumns(ByVal ws As Object, ByVal cols As Variant, ByVal fieldName As String, _
                                             ByVal requestType As String, ByVal rs As DAO.Recordset, ByVal sourceSheet As String) As Long
    Dim c As Variant, r As Long, lastRow As Long, valueText As String, n As Long
    For Each c In cols
        lastRow = ws.Cells(ws.Rows.Count, CLng(c)).End(-4162).Row
        For r = 2 To lastRow
            valueText = Trim$(CellText(ws.Cells(r, CLng(c)).value))
            If Len(valueText) > 0 And LCase$(valueText) <> "selling vat fi" Then
                AddTranslation rs, requestType, fieldName, valueText, valueText, "", sourceSheet
                n = n + 1
            End If
        Next r
    Next c
    ImportSelfMappingsInColumns = n
End Function

Private Function ImportPairMappings(ByVal ws As Object, ByVal sourceCol As Long, ByVal targetCol As Long, _
                                    ByVal fieldName As String, ByVal requestType As String, ByVal rs As DAO.Recordset, _
                                    ByVal sourceSheet As String, ByVal companySpecific As Boolean) As Long
    Dim r As Long, lastRow As Long, sourceValue As String, targetValue As String, n As Long
    lastRow = ws.Cells(ws.Rows.Count, sourceCol).End(-4162).Row
    For r = 2 To lastRow
        sourceValue = Trim$(CellText(ws.Cells(r, sourceCol).value))
        targetValue = Trim$(CellText(ws.Cells(r, targetCol).value))
        If Len(sourceValue) > 0 And Len(targetValue) > 0 Then
            If Left$(sourceValue, 1) <> "=" And Left$(targetValue, 1) <> "#" Then
                AddTranslation rs, requestType, fieldName, sourceValue, targetValue, "", sourceSheet
                n = n + 1
            End If
        End If
    Next r
    ImportPairMappings = n
End Function

Private Function ImportTrailingCodeMappings(ByVal ws As Object, ByVal col As Long, ByVal fieldName As String, _
                                            ByVal requestType As String, ByVal rs As DAO.Recordset, ByVal sourceSheet As String) As Long
    Dim r As Long, lastRow As Long, label As String, code As String, p As Long, n As Long
    lastRow = ws.Cells(ws.Rows.Count, col).End(-4162).Row
    For r = 2 To lastRow
        label = Trim$(CellText(ws.Cells(r, col).value))
        If Len(label) > 0 Then
            p = InStrRev(label, " - ")
            If p > 0 Then
                code = Trim$(Mid$(label, p + 3))
                If Len(code) > 0 And IsNumeric(code) Then
                    AddTranslation rs, requestType, fieldName, label, code, "", sourceSheet
                    n = n + 1
                    ' Also accept the bare display name where SharePoint omits the " - code" suffix.
                    AddTranslation rs, requestType, fieldName, Trim$(Left$(label, p - 1)), code, "", sourceSheet
                    n = n + 1
                End If
            End If
        End If
    Next r
    ImportTrailingCodeMappings = n
End Function

Private Function ImportProcurementCategoryMappings(ByVal ws As Object, ByVal firstChildCol As Long, _
                                                       ByVal lastChildCol As Long, ByVal parentLabelCol As Long, _
                                                       ByVal parentCodeCol As Long, ByVal fieldName As String, _
                                                       ByVal requestType As String, ByVal rs As DAO.Recordset, _
                                                       ByVal sourceSheet As String) As Long
    Dim c As Long, r As Long, parentRow As Long, lastRow As Long, parentLabel As String
    Dim parentCode As String, childValue As String, n As Long, lastParentRow As Long

    lastParentRow = ws.Cells(ws.Rows.Count, parentLabelCol).End(-4162).Row
    For c = firstChildCol To lastChildCol
        parentLabel = Trim$(CellText(ws.Cells(1, c).value))
        parentCode = vbNullString

        ' Resolve this child-list column's header to the AX category label/code table.
        For parentRow = 2 To lastParentRow
            If StrComp(Trim$(CellText(ws.Cells(parentRow, parentLabelCol).value)), parentLabel, vbTextCompare) = 0 Then
                parentCode = Trim$(CellText(ws.Cells(parentRow, parentCodeCol).value))
                If Len(parentCode) > 0 Then Exit For
            End If
        Next parentRow

        If Len(parentLabel) > 0 And Len(parentCode) > 0 Then
            lastRow = ws.Cells(ws.Rows.Count, c).End(-4162).Row
            For r = 2 To lastRow
                childValue = Trim$(CellText(ws.Cells(r, c).value))
                If Len(childValue) > 0 Then
                    AddTranslation rs, requestType, fieldName, childValue, parentCode, "", sourceSheet
                    n = n + 1
                End If
            Next r
        End If
    Next c
    ImportProcurementCategoryMappings = n
End Function

Private Sub AddTranslation(ByVal rs As DAO.Recordset, ByVal requestType As String, ByVal fieldName As String, _
                           ByVal sourceValue As String, ByVal accessValue As String, ByVal companyCode As String, _
                           ByVal sourceSheet As String)
    Dim criteria As String
    criteria = "[RequestType]=" & SqlText(requestType) & _
               " AND [FieldName]=" & SqlText(fieldName) & _
               " AND [SharePointValue]=" & SqlText(sourceValue)
    If Len(Trim$(companyCode)) = 0 Then
        criteria = criteria & " AND [CompanyCode] Is Null"
    Else
        criteria = criteria & " AND [CompanyCode]=" & SqlText(companyCode)
    End If
    If DCount("*", "TranslationTable", criteria) > 0 Then Exit Sub

    rs.AddNew
    rs.Fields("RequestType").value = requestType
    rs.Fields("FieldName").value = fieldName
    rs.Fields("SharePointValue").value = sourceValue
    rs.Fields("AccessValue").value = accessValue
    If Len(Trim$(companyCode)) = 0 Then
        rs.Fields("CompanyCode").value = Null
    Else
        rs.Fields("CompanyCode").value = Trim$(companyCode)
    End If
    rs.Fields("SourceSheet").value = sourceSheet
    rs.Fields("IsActive").value = "Y"
    rs.Update
End Sub

' Ensures a SharePoint AX Item Group display label has an active translation.
' Returns True only when a row is inserted or an existing inactive row is reactivated.
Public Function EnsureAXItemGroupTranslation(ByVal requestType As String, ByVal sourceValue As String, _
                                             ByVal accessValue As String, Optional ByVal companyCode As String = "") As Boolean
    Dim db As DAO.Database
    Dim criteria As String
    Dim sql As String
    Dim existingCount As Long
    Dim companySql As String

    requestType = UCase$(Trim$(requestType))
    sourceValue = Trim$(sourceValue)
    accessValue = Trim$(accessValue)
    companyCode = Trim$(companyCode)

    If (requestType <> "FG" And requestType <> "RMPKG") Then Exit Function
    If Len(sourceValue) = 0 Or Len(accessValue) = 0 Then Exit Function

    criteria = "[RequestType]=" & SqlText(requestType) & _
               " AND [FieldName]='AXItemGroup'" & _
               " AND [SharePointValue]=" & SqlText(sourceValue)
    If Len(companyCode) = 0 Then
        criteria = criteria & " AND ([CompanyCode] Is Null OR [CompanyCode]='')"
        companySql = "Null"
    Else
        criteria = criteria & " AND ([CompanyCode]=" & SqlText(companyCode) & _
                   " OR [CompanyCode] Is Null OR [CompanyCode]='')"
        companySql = SqlText(companyCode)
    End If

    Set db = CurrentDb
    existingCount = DCount("*", "TranslationTable", criteria)

    If existingCount > 0 Then
        ' An inactive matching row must be reactivated, otherwise DLookup will ignore it.
        If DCount("*", "TranslationTable", criteria & " AND [IsActive]='Y'") = 0 Then
            sql = "UPDATE [TranslationTable] SET [AccessValue]=" & SqlText(accessValue) & _
                  ", [IsActive]='Y', [SourceSheet]='Auto-added from SharePoint' WHERE " & criteria
            db.Execute sql, dbFailOnError
            EnsureAXItemGroupTranslation = (db.RecordsAffected > 0)
        End If
    Else
        sql = "INSERT INTO [TranslationTable] ([RequestType],[FieldName],[SharePointValue],[AccessValue],[CompanyCode],[SourceSheet],[IsActive]) " & _
              "VALUES (" & SqlText(requestType) & ",'AXItemGroup'," & SqlText(sourceValue) & "," & _
              SqlText(accessValue) & "," & companySql & ",'Auto-added from SharePoint','Y')"
        db.Execute sql, dbFailOnError
        EnsureAXItemGroupTranslation = (db.RecordsAffected > 0)
    End If

    Set db = Nothing
End Function

Private Function SqlText(ByVal valueText As String) As String
    SqlText = "'" & Replace(valueText, "'", "''") & "'"
End Function

Private Function CellText(ByVal value As Variant) As String
    If IsError(value) Or IsNull(value) Or IsEmpty(value) Then
        CellText = vbNullString
    Else
        CellText = Trim$(CStr(value))
    End If
End Function

' Reusable lookup for the preview builder.
' Returns the original value if no active mapping is found, so callers can flag it.
Public Function TranslateSharePointValue(ByVal requestType As String, ByVal fieldName As String, _
                                         ByVal sourceValue As String, Optional ByVal companyCode As String = "") As String
    Dim criteria As String
    Dim result As Variant
    sourceValue = Trim$(sourceValue)
    If Len(sourceValue) = 0 Then
        TranslateSharePointValue = vbNullString
        Exit Function
    End If

    criteria = "[IsActive]='Y' AND [RequestType]=" & SqlText(UCase$(Trim$(requestType))) & _
               " AND [FieldName]=" & SqlText(fieldName) & _
               " AND [SharePointValue]=" & SqlText(sourceValue) & _
               " AND ([CompanyCode]=" & SqlText(companyCode) & " OR [CompanyCode] Is Null OR [CompanyCode]='')"
    result = DLookup("[AccessValue]", "TranslationTable", criteria)
    If IsNull(result) Then
        TranslateSharePointValue = sourceValue
    Else
        TranslateSharePointValue = CStr(result)
    End If
End Function

