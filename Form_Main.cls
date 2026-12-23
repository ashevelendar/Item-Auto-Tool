Option Compare Database

Private PostProcessExportOK As Boolean
Private PostProcessExportFailureReason As String

'Keep the Item-Prices costing version aligned with the current calendar year.
'Only the quoted year immediately before AS X_VersionId is changed.
Private Function EnsureCurrentCostingVersion() As Boolean

    On Error GoTo ErrHandler

    Dim qdf As DAO.QueryDef
    Dim sqlText As String
    Dim aliasPos As Long
    Dim quoteEnd As Long
    Dim quoteStart As Long
    Dim existingYear As String
    Dim currentYear As String

    currentYear = CStr(Year(Date))
    Set qdf = CurrentDb.QueryDefs("Item-Prices")
    sqlText = qdf.SQL

    aliasPos = InStr(1, sqlText, "AS X_VersionId", vbTextCompare)
    If aliasPos = 0 Then
        Err.Raise vbObjectError + 2101, "EnsureCurrentCostingVersion", _
                  "The Item-Prices query does not contain the X_VersionId field."
    End If

    quoteEnd = InStrRev(sqlText, """", aliasPos, vbBinaryCompare)
    If quoteEnd = 0 Then
        Err.Raise vbObjectError + 2102, "EnsureCurrentCostingVersion", _
                  "Could not find the closing quote for the X_VersionId value."
    End If

    quoteStart = InStrRev(sqlText, """", quoteEnd - 1, vbBinaryCompare)
    If quoteStart = 0 Then
        Err.Raise vbObjectError + 2103, "EnsureCurrentCostingVersion", _
                  "Could not find the opening quote for the X_VersionId value."
    End If

    existingYear = Mid$(sqlText, quoteStart + 1, quoteEnd - quoteStart - 1)

    If Not IsNumeric(existingYear) Or Len(existingYear) <> 4 Then
        Err.Raise vbObjectError + 2104, "EnsureCurrentCostingVersion", _
                  "The X_VersionId value is not a four-digit year."
    End If

    If existingYear <> currentYear Then
        sqlText = Left$(sqlText, quoteStart) & currentYear & Mid$(sqlText, quoteEnd)
        qdf.SQL = sqlText
    End If

    EnsureCurrentCostingVersion = True
    Exit Function

ErrHandler:
    EnsureCurrentCostingVersion = False
    MsgBox "The costing version could not be checked or updated." & vbCrLf & vbCrLf & _
           Err.Description & vbCrLf & vbCrLf & _
           "Import has been stopped to avoid using an outdated costing version.", _
           vbCritical, "Costing Version Check"

End Function

Private Sub ButtonSysUp_Click()

   Dim strPasswd

    strPasswd = InputBox("Enter Password", "Update Sys Info")

    'Check to see if there is any entry made to input box, or if
    'cancel button is pressed. If no entry made then exit sub.

    If strPasswd = "" Or strPasswd = Empty Then
        MsgBox "No Input Provided", vbInformation, "Required Data"
        Exit Sub
    End If

    'If correct password is entered open form
    'If incorrect password entered give message and exit sub

    If strPasswd = "ax" Then
            
    DoCmd.OpenForm "SysUpdate"
    
    Else
        MsgBox "Sorry, you do not have access to this form", vbOKOnly, "Important Information"
        Exit Sub
    End If


End Sub

'Import from item template'
Private Sub ButtonImp_Click()

SharePointImportStepOK = False
MainImportFailureReason = vbNullString

If DCount("*", "SourceDocumentTrim") = 0 Then
    MainImportFailureReason = "The company setup is missing (SourceDocumentTrim contains no rows)."
    MsgBox "Missing Company"

Else

    'Check/update the costing year before importing any data.
    If Not EnsureCurrentCostingVersion() Then
        MainImportFailureReason = "The Item-Prices costing version could not be checked or updated."
        Exit Sub
    End If

    RunSharePointFinishedGoodsImport
    UpdateSupplierAXReviewButtonVisibility
    UpdateFinishedGoodButtonVisibility

End If

End Sub


'Validate imported data'
Private Sub ButtonVal_Click()

    MainValidationStepOK = False

    If Me.LstImp < Me.LstVal Or DCount("*", "SourceDocumentData") = 0 Then
        MsgBox "Import Data"
        GoTo ValidationExit
    End If

    If DCount("*", "CompanyPassFail") > 1 Then
        MsgBox "Failed Company Validation"
        GoTo ValidationExit
    End If

    'Apply the agreed Item Group 3100 / Customer Group exception before validation.
    If DCount("*", "SourceDocumentData", "AXItemGroup = '3100' AND CustGroup = 'N/A - N/A - Not Applicable'") > 0 Then
        CurrentDb.Execute "UPDATE SourceDocumentData SET CustGroup = Null WHERE AXItemGroup = '3100' AND CustGroup = 'N/A - N/A - Not Applicable'", dbFailOnError
        MsgBox "Warning: Customer Group was cleared for Item Group 3100 because it was set to 'N/A - N/A - Not Applicable'. Validation will continue.", vbExclamation, "Customer Group Warning"
    End If

    'Description length is a correction step, not a reason to stop before
    'the remaining validations. Open the editor modally, then recheck the
    'length rule after the form has been closed.
    If DCount("*", "AllPassFail", "ItemDescLenVal = 'Fail'") > 0 Then
        DoCmd.OpenForm "SearchNameUpdate", WindowMode:=acDialog
        Me.Requery
    End If

    'Re-evaluate the description-length rule after the correction form closes.
    If DCount("*", "AllPassFail", "ItemDescLenVal = 'Fail'") > 0 Then
        MsgBox "Failed Item Description Length (>60 Char). One or more descriptions still exceed 60 characters.", vbExclamation, "Item Description Length"
        GoTo ValidationExit
    End If

    If DCount("*", "AllPassFail", "ItemTypeVal = 'Fail'") > 0 Then
        MsgBox "Failed Company Validation"
        GoTo ValidationExit
    End If

    If DCount("*", "AllPassFail", "CompanyVal = 'Fail'") > 0 Then
        MsgBox "Failed Company Validation"
        GoTo ValidationExit
    End If

    If DCount("*", "AllPassFail", "SiteVal = 'Fail'") > 0 Then
        MsgBox "Failed Site Validation"
        GoTo ValidationExit
    End If

    If DCount("*", "AllPassFail", "ItemDescVal = 'Fail'") > 0 Then
        MsgBox "Failed Item Description Validation"
        GoTo ValidationExit
    End If

    If DCount("*", "AllPassFail", "Sys21ItemCodeVal = 'Fail'") > 0 Then
        MsgBox "Failed S21 Item Code Validation"
        GoTo ValidationExit
    End If

    If DCount("*", "AllPassFail", "CategoryVal = 'Fail'") > 0 Then
        MsgBox "Failed Category Heirachy Validation"
        GoTo ValidationExit
    End If

    If DCount("*", "AllPassFail", "CustGrpVal = 'Fail'") > 0 Then
        MsgBox "Failed Customer Group Validation"
        GoTo ValidationExit
    End If

    If DCount("*", "AllPassFail", "S21ItemExistVal = 'Fail'") > 0 Then
        MsgBox "Failed S21 Item Exist Validation"
        GoTo ValidationExit
    End If

    'Mixes are exempt from supplier validation failures because export post-processing
    'removes supplier and procurement category values for those rows.
    If DCount("*", "AllPassFail", _
        "SupplierVal = 'Fail' AND NOT (Sys21ItemCode Like 'MM[A-Z]###[A-Z][A-Z]')") > 0 Then
        MsgBox "Failed AX Supplier Validation"
        GoTo ValidationExit
    End If

    If DCount("*", "AllPassFail", "VatGrpVal = 'Fail'") > 0 Then
        MsgBox "Failed VAT Group Validation"
        GoTo ValidationExit
    End If

    If DCount("*", "AllPassFail", "WHSLocVal = 'Fail'") > 0 Then
        MsgBox "Failed Warehouse Location Validation"
        GoTo ValidationExit
    End If

    If DCount("*", "AllPassFail", "StockUoMVal = 'Fail'") > 0 Then
        MsgBox "Failed Stock UOM Validation"
        GoTo ValidationExit
    End If

    If DCount("*", "AllPassFail", "PurchUoMVal = 'Fail'") > 0 Then
        MsgBox "Failed Purch UOM Validation"
        GoTo ValidationExit
    End If

    If DCount("*", "AllPassFail", "AXItemCatVal = 'Fail'") > 0 Then
        MsgBox "Failed Item Category Validation"
        GoTo ValidationExit
    End If

    If DCount("*", "AllPassFail", "AXItemGroupVal = 'Fail'") > 0 Then
        MsgBox "Failed Item Group Validation"
        GoTo ValidationExit
    End If

    If DCount("*", "AllPassFail", "ExistingAXItemCodeVal = 'Fail'") > 0 Then
        MsgBox "Failed Existing AX Item Validation"
        GoTo ValidationExit
    End If

    If DCount("*", "AllPassFail", "PurchPriceNumVal = 'Fail'") > 0 Then
        MsgBox "Failed Purch Price Number Validation"
        GoTo ValidationExit
    End If

    If DCount("*", "AllPassFail", "ItemPackSizeNumVal = 'Fail' AND ItemPackSize Is Not Null AND ItemPackSize <> ''") > 0 Then
        MsgBox "Failed Pack Size Number Validation"
        GoTo ValidationExit
    End If

    If DCount("*", "AllPassFail", "NetWeightNumVal = 'Fail' AND NetWeight Is Not Null AND NetWeight <> ''") > 0 Then
        MsgBox "Failed Net Weight Number Validation"
        GoTo ValidationExit
    End If

    If DCount("*", "AllPassFail", "GTINVal = 'Fail'") > 0 Then
        MsgBox "Failed GTIN Validation"
        GoTo ValidationExit
    End If

    If DCount("*", "AllPassFail", "UomSeqGrpIdVal = 'Fail'") > 0 Then
        MsgBox "Failed UoMSeqGrp Validation"
        GoTo ValidationExit
    End If

    If DCount("*", "AllPassFail", "PurchPriceNumVal = 'Warning'") > 0 Then
        MsgBox "Missing Purch Price"
    End If

    If DCount("*", "SourceDocumentData", "ItemType = 'FIN' AND (ItemPackSize Is Null OR ItemPackSize = '')") > 0 Then
        MsgBox "Warning: Missing Pack Size"
    End If

    If DCount("*", "SourceDocumentData", "ItemType = 'FIN' AND (NetWeight Is Null OR NetWeight = '')") > 0 Then
        MsgBox "Warning: Missing Net Weight"
    End If

    If DCount("*", "AllPassFail", "GTINVal = 'Warning'") > 0 Then
        MsgBox "Missing GTIN or already Exists In That Company"
        DoCmd.OpenForm "GTIN"
    End If

    'Automatically populate the approved 1000:1 UoM conversions.
    'Only populate blank factors, preserving any value already entered.
    CurrentDb.Execute _
        "UPDATE SourceDocumentData SET UoMConvFact = 1000 " & _
        "WHERE ((AXPurchUnit = 'TH' AND StockedUOM = 'EA') " & _
        "OR (AXPurchUnit = 'KG' AND StockedUOM = 'G') " & _
        "OR (AXPurchUnit = 'TM' AND StockedUOM = 'M')) " & _
        "AND UoMConvFact Is Null;", dbFailOnError

    'Only open UoM Check when a conversion factor is still missing.
    If DCount("*", "UoMConvCheck", "[Check] = 'Check' AND UoMConvFact Is Null") > 0 Then
        MsgBox "Some UoM conversions require manual attention.", vbExclamation, "UoM Conversion Check"
        DoCmd.OpenForm "UoMCheck"
    End If

    DoCmd.SetWarnings False
    DoCmd.RunSQL "UPDATE SysInfo Set LastValidate = Now()"
    DoCmd.SetWarnings True

    Forms!main.Refresh
    DoCmd.OpenForm "Validation"
    MainValidationStepOK = True

    If Not MainFullProcessRunning Then
        If AutoAddedAXItemGroupCount > 0 Then
            MsgBox "Validation Complete" & vbCrLf & vbCrLf & _
                   AutoAddedAXItemGroupCount & " new AX Item Group translation(s) were added automatically to TranslationTable.", _
                   vbInformation, "Validation Complete"
        Else
            MsgBox "Validation Complete"
        End If
    End If

ValidationExit:
    DoCmd.SetWarnings True

End Sub


DoCmd.SetWarnings True

End Sub

'Open Validation Check'
Private Sub ValChck_Click()

DoCmd.OpenForm "Validation"

End Sub





Private Sub ButtonUoM_Click()

If Me.LstVal < Me.LstImp Then

MsgBox ("Not Validated")

Else

DoCmd.OpenForm "UoMCheck"

End If


End Sub


'Update AX ID'
Private Sub ButtonUpAxId_Click()

    On Error GoTo AXUpdateError
    MainAXUpdateStepOK = False
    MainAXUpdateFailureReason = vbNullString
    SPAX_LastQueueMessage = vbNullString

    If Me.LstVal < Me.LstImp Then
        MainAXUpdateFailureReason = "Validation has not been completed for the current import."
        MsgBox ("Not Validated")
        Exit Sub
    End If

    ' Existing AX Item Release records follow the legacy release path.
    If DCount("*", "ExistingAXItemRelease") > 0 Then
        DoCmd.SetWarnings False
        DoCmd.RunSQL "UPDATE SysInfo Set LastItemUpdate = Now()"
        DoCmd.SetWarnings True

        ' Deliberately do not open AXItemCheck automatically.
        ' DoCmd.OpenForm "AXItemCheck"

        MainAXUpdateStepOK = True
        If Not MainFullProcessRunning Then MsgBox ("Update Complete")
        Forms!main.Refresh
        Exit Sub
    End If

    Dim strAXID As String
    Dim db As DAO.Database
    Dim rs As DAO.Recordset
    Dim sql As String
    Dim i As Long
    Dim itemCount As Long
    Dim suggestedCode As String
    Dim availabilityReason As String
    Dim sharePointWritebackStarted As Boolean

    Set db = CurrentDb
    itemCount = DCount("*", "NewAXItems")

    If itemCount = 0 Then
        MainAXUpdateFailureReason = "There are no new AX items requiring codes."
        MsgBox "There are no new items requiring AX Item Codes.", vbInformation, "AX Item Code"
        Exit Sub
    End If

    ' Create the local register if this is the first time the feature is used.
    EnsureAXCodeRegister

    ' Suggest the next consecutive block after the highest code found in AX or the local register.
    suggestedCode = GetNextAXCodeBlock(itemCount)
    If Len(suggestedCode) = 0 Then
        MainAXUpdateFailureReason = "A consecutive block of six-digit AX Item Codes could not be found."
        MsgBox MainAXUpdateFailureReason, vbExclamation, "AX Item Code"
        Exit Sub
    End If

    strAXID = Trim$(InputBox("Please enter the starting AX Item Code. The suggested next available code is shown below. You can change it if required.", _
                             "AX Item Code", suggestedCode))

    If Len(strAXID) = 0 Then
        MainAXUpdateFailureReason = "The AX Item Code prompt was cancelled."
        MsgBox "AX Item Code update cancelled. No codes were assigned.", vbInformation, "AX Item Code"
        Exit Sub
    End If

    If Not (strAXID Like "######") Then
        MainAXUpdateFailureReason = "The starting AX Item Code must contain exactly six digits."
        MsgBox "Invalid AX Code. Please enter exactly six digits.", vbInformation, "Required Data"
        Exit Sub
    End If

    If Not IsAXCodeBlockAvailable(CLng(strAXID), itemCount, availabilityReason) Then
        MainAXUpdateFailureReason = availabilityReason
        MsgBox availabilityReason, vbExclamation, "AX Item Code Already Used"
        Exit Sub
    End If

    DoCmd.SetWarnings False

    ' Clear existing generated codes before assigning the new sequence.
    db.Execute "UPDATE NewAXItems Set NewAXItemCode = Null", dbFailOnError

    Set rs = db.OpenRecordset("NewAXItems", dbOpenDynaset)
    i = CLng(strAXID) - 1

    Do While Not rs.EOF
        If IsNull(rs!NewAXItemCode) Then
            i = i + 1
            sql = "UPDATE NewAXItems Set NewAXItemCode = " & CStr(i) & _
                  " WHERE NewAXItems.RecID = '" & Replace(CStr(rs!RecID), "'", "''") & "'"
            db.Execute sql, dbFailOnError
        End If
        rs.MoveNext
    Loop

    rs.Close
    Set rs = Nothing
    Set db = Nothing

    DoCmd.SetWarnings True

    If DCount("*", "NewAXItemCodeCheck") > 0 Then
        MainAXUpdateFailureReason = "One or more generated AX Item Codes already exist."
        MsgBox ("AX Item Code(s) Already Exist")
        Exit Sub
    End If

    DoCmd.SetWarnings False
    DoCmd.RunSQL "UPDATE SysInfo Set LastItemUpdate = Now()"
    DoCmd.SetWarnings True

    ' Queue the newly assigned codes for background write-back to SharePoint.
    ' The worker skips any SharePoint row that already has an AX Item Code.
    sharePointWritebackStarted = SPAX_QueueAndLaunch()

    ' Deliberately do not open AXItemCheck automatically.
    ' DoCmd.OpenForm "AXItemCheck"

    MainAXUpdateStepOK = True
    If Not MainFullProcessRunning Then
        If sharePointWritebackStarted Then
            MsgBox "AX Item Codes assigned." & vbCrLf & vbCrLf & _
                   SPAX_LastQueueMessage, vbInformation, "AX Item Code Update"
        Else
            MsgBox "AX Item Codes assigned, but the SharePoint write-back was not started." & vbCrLf & vbCrLf & _
                   SPAX_LastQueueMessage, vbExclamation, "AX Item Code Update"
        End If
    End If
    Forms!main.Refresh
    Exit Sub

AXUpdateError:
    MainAXUpdateFailureReason = "AX Item Code update error " & Err.Number & ": " & Err.Description
    On Error Resume Next
    If Not rs Is Nothing Then rs.Close
    Set rs = Nothing
    Set db = Nothing
    DoCmd.SetWarnings True
    MainAXUpdateStepOK = False
    If Not MainFullProcessRunning Then
        MsgBox "AX Item Code update failed." & vbCrLf & _
               "Error " & Err.Number & ": " & Err.Description, vbExclamation, "AX Item Code Update"
    End If
End Sub

Private Sub ButtonUpSearchName_Click()

If Me.LstAX < Me.LstVal Then

MsgBox ("AX Item Codes Not Updated")

Else

DoCmd.OpenForm "SearchNameUpdate"

End If

End Sub

'Export to BIS template'
Private Sub ButtonExp_Click()

MainExportStepOK = False
MainExportFailureReason = vbNullString
Err.Clear
On Error GoTo ExportError
'MsgBox ("TEST0")

'MsgBox (Me.LstVal)
'MsgBox (Me.LstImp)
'MsgBox (Me.LstAX)

If Me.LstVal < Me.LstImp Then
MainExportFailureReason = "Validation has not been completed for the current import."
MsgBox ("Not Validated")

Else

If Me.LstAX < Me.LstVal Then
MainExportFailureReason = "AX Item Codes have not been updated for the current validation."
MsgBox ("AX Item Codes Not Updated")

Else

If Me.LstAX < Me.LstExp Then
MainExportFailureReason = "This batch has already been exported."
MsgBox ("Already Exported")

Else

DoCmd.SetWarnings False

If IsDate(DLookup("[LastExport]", "SysInfo", "format([LastExport], 'dd/mm/yyyy') <> Date()")) Then
DoCmd.RunSQL "Update SysInfo set LastExport = Now()"
DoCmd.RunSQL "Update SysInfo set SequenceNumber = 1"

DoCmd.TransferSpreadsheet acExport, 10, "Item-Main", Me.OutLoc & Me.Filename & Format(Now(), "yyyy-mmm-dd_") & Format(Me.SeqID, "000") & ".xlsx", True
DoCmd.TransferSpreadsheet acExport, 10, "Item-MainExist", Me.OutLoc & Me.Filename & Format(Now(), "yyyy-mmm-dd_") & Format(Me.SeqID, "000") & ".xlsx", True
DoCmd.TransferSpreadsheet acExport, 10, "Item-OrderSettings", Me.OutLoc & Me.Filename & Format(Now(), "yyyy-mmm-dd_") & Format(Me.SeqID, "000") & ".xlsx", True
DoCmd.TransferSpreadsheet acExport, 10, "Item-InventModule", Me.OutLoc & Me.Filename & Format(Now(), "yyyy-mmm-dd_") & Format(Me.SeqID, "000") & ".xlsx", True
DoCmd.TransferSpreadsheet acExport, 10, "Item-UoM", Me.OutLoc & Me.Filename & Format(Now(), "yyyy-mmm-dd_") & Format(Me.SeqID, "000") & ".xlsx", True
DoCmd.TransferSpreadsheet acExport, 10, "Item-Prices", Me.OutLoc & Me.Filename & Format(Now(), "yyyy-mmm-dd_") & Format(Me.SeqID, "000") & ".xlsx", True
DoCmd.TransferSpreadsheet acExport, 10, "ApprovedSupplier", Me.OutLoc & Me.Filename & Format(Now(), "yyyy-mmm-dd_") & Format(Me.SeqID, "000") & ".xlsx", True
DoCmd.TransferSpreadsheet acExport, 10, "GTIN", Me.OutLoc & Me.Filename & Format(Now(), "yyyy-mmm-dd_") & Format(Me.SeqID, "000") & ".xlsx", True
DoCmd.TransferSpreadsheet acExport, 10, "LocationUpdate", Me.OutLoc & Me.Filename & Format(Now(), "yyyy-mmm-dd_") & Format(Me.SeqID, "000") & ".xlsx", True
DoCmd.TransferSpreadsheet acExport, 10, "Item-InventBatch", Me.OutLoc & Me.Filename & Format(Now(), "yyyy-mmm-dd_") & Format(Me.SeqID, "000") & ".xlsx", True
DoCmd.TransferSpreadsheet acExport, 10, "Product", Me.OutLoc & Me.Filename & Format(Now(), "yyyy-mmm-dd_") & Format(Me.SeqID, "000") & ".xlsx", True
DoCmd.TransferSpreadsheet acExport, 10, "UOMSeqID", Me.OutLoc & Me.Filename & Format(Now(), "yyyy-mmm-dd_") & Format(Me.SeqID, "000") & ".xlsx", True
DoCmd.TransferSpreadsheet acExport, 10, "CrossReference", Me.OutLoc & Me.Filename & Format(Now(), "yyyy-mmm-dd_") & Format(Me.SeqID, "000") & ".xlsx", True
DoCmd.TransferSpreadsheet acExport, 10, "TradeAgreement", Me.OutLoc & Me.Filename & Format(Now(), "yyyy-mmm-dd_") & Format(Me.SeqID, "000") & ".xlsx", True

ExportTradeAgreementUpload

PostProcessOriginalExport Me.OutLoc & Me.Filename & Format(Now(), "yyyy-mmm-dd_") & Format(Me.SeqID, "000") & ".xlsx"
If Not PostProcessExportOK Then
    MainExportFailureReason = PostProcessExportFailureReason
    GoTo ExportError
End If

' Record allocated AX codes only after the BIS export and Excel post-processing succeed.
RegisterExportedAXCodes

DoCmd.RunSQL "UPDATE SysInfo Set SequenceNumber = SequenceNumber + 1"
If Not MainFullProcessRunning Then MsgBox ("Export Complete")
Forms!main.Refresh
MainExportStepOK = True

DoCmd.SetWarnings True

Else

'MsgBox ("TEST4")
DoCmd.SetWarnings False

'MsgBox (Me.Filename)
DoCmd.TransferSpreadsheet acExport, 10, "Item-Main", Me.OutLoc & Me.Filename & Format(Now(), "yyyy-mmm-dd_") & Format(Me.SeqID, "000") & ".xlsx", True
DoCmd.TransferSpreadsheet acExport, 10, "Item-MainExist", Me.OutLoc & Me.Filename & Format(Now(), "yyyy-mmm-dd_") & Format(Me.SeqID, "000") & ".xlsx", True
DoCmd.TransferSpreadsheet acExport, 10, "Item-OrderSettings", Me.OutLoc & Me.Filename & Format(Now(), "yyyy-mmm-dd_") & Format(Me.SeqID, "000") & ".xlsx", True
DoCmd.TransferSpreadsheet acExport, 10, "Item-InventModule", Me.OutLoc & Me.Filename & Format(Now(), "yyyy-mmm-dd_") & Format(Me.SeqID, "000") & ".xlsx", True
DoCmd.TransferSpreadsheet acExport, 10, "Item-UoM", Me.OutLoc & Me.Filename & Format(Now(), "yyyy-mmm-dd_") & Format(Me.SeqID, "000") & ".xlsx", True
DoCmd.TransferSpreadsheet acExport, 10, "Item-Prices", Me.OutLoc & Me.Filename & Format(Now(), "yyyy-mmm-dd_") & Format(Me.SeqID, "000") & ".xlsx", True
DoCmd.TransferSpreadsheet acExport, 10, "ApprovedSupplier", Me.OutLoc & Me.Filename & Format(Now(), "yyyy-mmm-dd_") & Format(Me.SeqID, "000") & ".xlsx", True
DoCmd.TransferSpreadsheet acExport, 10, "GTIN", Me.OutLoc & Me.Filename & Format(Now(), "yyyy-mmm-dd_") & Format(Me.SeqID, "000") & ".xlsx", True
DoCmd.TransferSpreadsheet acExport, 10, "LocationUpdate", Me.OutLoc & Me.Filename & Format(Now(), "yyyy-mmm-dd_") & Format(Me.SeqID, "000") & ".xlsx", True
DoCmd.TransferSpreadsheet acExport, 10, "Item-InventBatch", Me.OutLoc & Me.Filename & Format(Now(), "yyyy-mmm-dd_") & Format(Me.SeqID, "000") & ".xlsx", True
DoCmd.TransferSpreadsheet acExport, 10, "Product", Me.OutLoc & Me.Filename & Format(Now(), "yyyy-mmm-dd_") & Format(Me.SeqID, "000") & ".xlsx", True
DoCmd.TransferSpreadsheet acExport, 10, "UOMSeqID", Me.OutLoc & Me.Filename & Format(Now(), "yyyy-mmm-dd_") & Format(Me.SeqID, "000") & ".xlsx", True
DoCmd.TransferSpreadsheet acExport, 10, "CrossReference", Me.OutLoc & Me.Filename & Format(Now(), "yyyy-mmm-dd_") & Format(Me.SeqID, "000") & ".xlsx", True
DoCmd.TransferSpreadsheet acExport, 10, "TradeAgreement", Me.OutLoc & Me.Filename & Format(Now(), "yyyy-mmm-dd_") & Format(Me.SeqID, "000") & ".xlsx", True

ExportTradeAgreementUpload

PostProcessOriginalExport Me.OutLoc & Me.Filename & Format(Now(), "yyyy-mmm-dd_") & Format(Me.SeqID, "000") & ".xlsx"
If Not PostProcessExportOK Then
    MainExportFailureReason = PostProcessExportFailureReason
    GoTo ExportError
End If

' Record allocated AX codes only after the BIS export and Excel post-processing succeed.
RegisterExportedAXCodes

DoCmd.RunSQL "Update SysInfo set LastExport = Now()"
DoCmd.RunSQL "UPDATE SysInfo Set SequenceNumber = SequenceNumber + 1"
If Not MainFullProcessRunning Then MsgBox ("Export Complete")
Forms!main.Refresh
MainExportStepOK = True

End If
End If
End If
End If
'MsgBox ("TEST5")
DoCmd.SetWarnings True
Exit Sub

ExportError:
    MainExportStepOK = False
    If Len(MainExportFailureReason) = 0 Then
        MainExportFailureReason = "Export error " & Err.Number & ": " & Err.Description
    End If
    On Error Resume Next
    DoCmd.SetWarnings True
    If Not MainFullProcessRunning Then
        MsgBox "Export failed." & vbCrLf & _
               "Error " & Err.Number & ": " & Err.Description, vbExclamation, "Export Error"
    End If
End Sub

Private Sub EnsureAXCodeRegister()
    Dim db As DAO.Database
    Dim tdf As DAO.TableDef
    Dim fld As DAO.Field
    Dim idx As DAO.Index
    Dim tableExists As Boolean

    Set db = CurrentDb
    tableExists = False

    For Each tdf In db.TableDefs
        If StrComp(tdf.Name, "tblAXCodeRegister", vbTextCompare) = 0 Then
            tableExists = True
            Exit For
        End If
    Next tdf

    If Not tableExists Then
        Set tdf = db.CreateTableDef("tblAXCodeRegister")
        Set fld = tdf.CreateField("AXItemCode", dbText, 6)
        tdf.Fields.Append fld
        Set fld = tdf.CreateField("RecID", dbText, 255)
        tdf.Fields.Append fld
        Set fld = tdf.CreateField("DateExported", dbDate)
        tdf.Fields.Append fld

        Set idx = tdf.CreateIndex("PrimaryAXCode")
        idx.Primary = True
        idx.Unique = True
        idx.Fields.Append idx.CreateField("AXItemCode")
        tdf.Indexes.Append idx

        db.TableDefs.Append tdf
        db.TableDefs.Refresh
    End If

    Set idx = Nothing
    Set fld = Nothing
    Set tdf = Nothing
    Set db = Nothing
End Sub

Private Function GetNextAXCodeBlock(ByVal requiredCount As Long) As String
    Dim rs As DAO.Recordset
    Dim maxCode As Long
    Dim candidate As Long
    Dim codeText As String
    Dim reason As String

    If requiredCount < 1 Then Exit Function

    EnsureAXCodeRegister
    maxCode = 0

    ' Read the linked AX item IDs. Only six-digit numeric IDs participate in this sequence.
    Set rs = CurrentDb.OpenRecordset("SELECT [Item] FROM [ItemsLive] WHERE [Item] Is Not Null", dbOpenSnapshot)
    Do While Not rs.EOF
        codeText = Trim$(CStr(Nz(rs.Fields("Item").value, vbNullString)))
        If Len(codeText) = 6 And codeText Like "######" Then
            If CLng(codeText) > maxCode Then maxCode = CLng(codeText)
        End If
        rs.MoveNext
    Loop
    rs.Close
    Set rs = Nothing

    ' Include locally exported codes that have not appeared in the midnight AX refresh yet.
    Set rs = CurrentDb.OpenRecordset("SELECT [AXItemCode] FROM [tblAXCodeRegister] WHERE [AXItemCode] Is Not Null", dbOpenSnapshot)
    Do While Not rs.EOF
        codeText = Trim$(CStr(Nz(rs.Fields("AXItemCode").value, vbNullString)))
        If Len(codeText) = 6 And codeText Like "######" Then
            If CLng(codeText) > maxCode Then maxCode = CLng(codeText)
        End If
        rs.MoveNext
    Loop
    rs.Close
    Set rs = Nothing

    candidate = maxCode + 1
    Do While candidate <= 999999 - requiredCount + 1
        If IsAXCodeBlockAvailable(candidate, requiredCount, reason) Then
            GetNextAXCodeBlock = Format$(candidate, "000000")
            Exit Function
        End If
        candidate = candidate + 1
    Loop
End Function

Private Function IsAXCodeBlockAvailable(ByVal firstCode As Long, ByVal requiredCount As Long, _
                                        ByRef failureReason As String) As Boolean
    Dim n As Long
    Dim codeText As String

    IsAXCodeBlockAvailable = False
    failureReason = vbNullString

    If firstCode < 0 Or firstCode > 999999 Or requiredCount < 1 Then
        failureReason = "The requested AX Item Code block is outside the six-digit range."
        Exit Function
    End If

    If firstCode + requiredCount - 1 > 999999 Then
        failureReason = "There are not enough six-digit AX Item Codes remaining for this batch."
        Exit Function
    End If

    EnsureAXCodeRegister

    For n = 0 To requiredCount - 1
        codeText = Format$(firstCode + n, "000000")

        If DCount("*", "ItemsLive", "[Item]=" & SqlTextForAX(codeText)) > 0 Then
            failureReason = "AX Item Code " & codeText & " already exists in the linked AX data. Please choose another starting code."
            Exit Function
        End If

        If DCount("*", "tblAXCodeRegister", "[AXItemCode]=" & SqlTextForAX(codeText)) > 0 Then
            failureReason = "AX Item Code " & codeText & " has already been exported and is reserved locally. Please choose another starting code."
            Exit Function
        End If
    Next n

    IsAXCodeBlockAvailable = True
End Function

Private Function SqlTextForAX(ByVal valueText As String) As String
    SqlTextForAX = "'" & Replace(valueText, "'", "''") & "'"
End Function

Private Sub RegisterExportedAXCodes()
    Dim db As DAO.Database
    Dim rsSource As DAO.Recordset
    Dim rsRegister As DAO.Recordset
    Dim codeText As String
    Dim recIDText As String
    Dim existingRecID As Variant
    Dim criteria As String

    EnsureAXCodeRegister
    Set db = CurrentDb
    Set rsSource = db.OpenRecordset( _
        "SELECT [RecID], [NewAXItemCode] FROM [SourceDocumentData] " & _
        "WHERE ([ExistingAXItemCode] Is Null OR [ExistingAXItemCode]='') " & _
        "AND [NewAXItemCode] Is Not Null", dbOpenSnapshot)
    Set rsRegister = db.OpenRecordset("tblAXCodeRegister", dbOpenDynaset, dbAppendOnly)

    Do While Not rsSource.EOF
        codeText = Format$(CLng(rsSource.Fields("NewAXItemCode").value), "000000")
        recIDText = CStr(Nz(rsSource.Fields("RecID").value, vbNullString))
        criteria = "[AXItemCode]=" & SqlTextForAX(codeText)

        existingRecID = DLookup("[RecID]", "tblAXCodeRegister", criteria)
        If Not IsNull(existingRecID) Then
            If CStr(existingRecID) <> recIDText Then
                Err.Raise vbObjectError + 1601, "RegisterExportedAXCodes", _
                          "AX Item Code " & codeText & " is already registered against a different RecID. The export register was not updated."
            End If
        Else
            rsRegister.AddNew
            rsRegister.Fields("AXItemCode").value = codeText
            rsRegister.Fields("RecID").value = recIDText
            rsRegister.Fields("DateExported").value = Now()
            rsRegister.Update
        End If

        rsSource.MoveNext
    Loop

    rsSource.Close
    rsRegister.Close
    Set rsSource = Nothing
    Set rsRegister = Nothing
    Set db = Nothing
End Sub

Private Sub ExportTradeAgreementUpload()

Dim CostGroupCount As Long
Dim dataAreaID As String
Dim TradeAgreementPath As String
Dim TradeAgreementFile As String

' Only create the additional Trade Agreement file when every Item-Main record
' has a Cost Group of PK or RM.
CostGroupCount = DCount("*", "Item-Main")

If CostGroupCount = 0 Then Exit Sub

If DCount("*", "Item-Main", "A_CostGroupId NOT IN ('PK','RM') OR A_CostGroupId Is Null") > 0 Then
    Exit Sub
End If

' CrossReference will contain one dataAreaId value for the export.
dataAreaID = Nz(DLookup("dataAreaId", "CrossReference"), "")

' Only the agreed dataAreaId values are valid destinations.
If dataAreaID <> "26" And dataAreaID <> "27" And dataAreaID <> "29" And dataAreaID <> "30" And dataAreaID <> "33" Then
    MsgBox "Invalid dataAreaId for Trade Agreement export: " & dataAreaID, vbExclamation, "Trade Agreement Export"
    Exit Sub
End If

TradeAgreementPath = "\\Sbseaxlfs01\" & dataAreaID & "\Trade_Agreement_Upload\"
TradeAgreementFile = TradeAgreementPath & "TradeAgreement_" & Format(Now(), "yyyy-mmm-dd_") & Format(Me.SeqID, "000") & ".xlsx"

If Dir(TradeAgreementPath, vbDirectory) = "" Then
    MsgBox "Trade Agreement folder does not exist:" & vbCrLf & TradeAgreementPath, vbExclamation, "Trade Agreement Export"
    Exit Sub
End If

DoCmd.TransferSpreadsheet acExport, 10, "TradeAgreement", TradeAgreementFile, True

If Err.Description <> "" Then
    MsgBox Err.Description, vbExclamation, "Trade Agreement Export"
End If

End Sub

Private Sub PostProcessOriginalExport(ByVal ExportFile As String)

PostProcessExportOK = False
PostProcessExportFailureReason = vbNullString

Dim xlApp As Object
Dim xlBook As Object
Dim wsMain As Object
Dim wsCross As Object
Dim wsOrder As Object
Dim wsLocation As Object
Dim wsSupplier As Object
Dim lastRow As Long
Dim r As Long
Dim orderRow As Long
Dim newRow As Long
Dim checkRow As Long
Dim targetWarehouse As String
Dim matchingTargetRow As Boolean
Dim itemID As String
Dim costGroup As String
Dim defaultSite As String
Dim orderSiteId As String
Dim locationId As String
Dim crossSiteId As String
Dim dataAreaID As String
Dim allowedSites As String
Dim doCopy As Boolean
Dim itemKey As Variant
Dim costGroups As Object
Dim itemSites As Object
Dim mixWipItems As Object
Dim itemData As Object
Dim mixItems As Object
Dim rsMix As DAO.Recordset
Dim sys21Code As String
Dim costGroupColumn As Long
Dim colPmfProductType As Long
Dim colPrimaryVendor As Long
Dim colCategory As Long
Dim colCategoryHierarchy As Long
Dim colDimension3 As Long
Dim colDimension5 As Long
Dim colDimension7 As Long
Dim colItemGroup As Long
Dim lastItemRow As Long
Dim lastOrderRow As Long
Dim lastCrossRow As Long
Dim lastLocationRow As Long
Dim lastSupplierRow As Long
Dim ErrorNumber As Long
Dim ErrorDescription As String
Dim wsError As String
Dim rName As String
Dim rNameColumn As Long

On Error GoTo PostProcessError

' ============================================================
' OPEN THE ORIGINAL EXCEL WORKBOOK
' ============================================================
Set xlApp = CreateObject("Excel.Application")
xlApp.DisplayAlerts = False
Set xlBook = xlApp.Workbooks.Open(ExportFile)

Set wsMain = xlBook.Worksheets("Item_Main")
Set wsCross = xlBook.Worksheets("CrossReference")
Set wsOrder = xlBook.Worksheets("Item_OrderSettings")
Set wsLocation = xlBook.Worksheets("LocationUpdate")
Set wsSupplier = xlBook.Worksheets("ApprovedSupplier")
'Remove leading and trailing spaces from CrossReference column E
TrimCrossReferenceColumnE wsCross

' ============================================================
' BUILD ITEM COST-GROUP / SITE LOOKUPS FROM THE EXPORTED FILE
' ============================================================
' This deliberately reads the workbook itself rather than Access.
' That means the post-export rules are applied to exactly what was
' actually exported.
Set costGroups = CreateObject("Scripting.Dictionary")
Set itemSites = CreateObject("Scripting.Dictionary")
Set mixWipItems = CreateObject("Scripting.Dictionary")
Set itemData = CreateObject("Scripting.Dictionary")
Set mixItems = CreateObject("Scripting.Dictionary")
mixItems.CompareMode = vbTextCompare

' Build the Mix lookup from the imported S21 code and AX item-code pair.
' NewAXItemCode is used for new items; ExistingAXItemCode is used for releases.
Set rsMix = CurrentDb.OpenRecordset( _
    "SELECT [ExistingAXItemCode], [NewAXItemCode], [Sys21ItemCode] " & _
    "FROM [SourceDocumentData]", dbOpenSnapshot)

Do While Not rsMix.EOF
    itemID = Trim$(CStr(Nz(rsMix.Fields("NewAXItemCode").value, vbNullString)))
    If Len(itemID) = 0 Then
        itemID = Trim$(CStr(Nz(rsMix.Fields("ExistingAXItemCode").value, vbNullString)))
    End If

    sys21Code = Trim$(CStr(Nz(rsMix.Fields("Sys21ItemCode").value, vbNullString)))

    If Len(itemID) > 0 And IsMixSys21Code(sys21Code) Then
        mixItems(itemID) = True
    End If

    rsMix.MoveNext
Loop

rsMix.Close
Set rsMix = Nothing

' ------------------------------------------------------------
' FIND R_Name COLUMN IN Item_Main
' ------------------------------------------------------------
' R_Name is located by its header rather than relying on a fixed
' column number. Header search is performed across row 1.
rNameColumn = 0

For r = 1 To wsMain.UsedRange.Columns.Count
    If Trim(UCase(CStr(wsMain.Cells(1, r).value))) = "R_NAME" Then
        rNameColumn = r
        Exit For
    End If
Next r

If rNameColumn = 0 Then
    Err.Raise vbObjectError + 1001, "PostProcessOriginalExport", _
              "Could not find the R_Name column in Item_Main."
End If

' Resolve the export columns by their actual headers.
costGroupColumn = FindExportHeaderColumn(wsMain, "A_CostGroupId")
colPmfProductType = FindExportHeaderColumn(wsMain, "A_PmfProductType")
colPrimaryVendor = FindExportHeaderColumn(wsMain, "A_PrimaryVendorId")
colCategory = FindExportHeaderColumn(wsMain, "A_Category")
colCategoryHierarchy = FindExportHeaderColumn(wsMain, "A_CategoryHierarchy")
colDimension3 = FindExportHeaderColumn(wsMain, "A_DIMENSION3")
colDimension5 = FindExportHeaderColumn(wsMain, "A_DIMENSION5")
colDimension7 = FindExportHeaderColumn(wsMain, "A_DIMENSION7")
colItemGroup = FindExportHeaderColumn(wsMain, "O_ItemGroupId")

' ------------------------------------------------------------
' Item_Main
' A_ItemId = column A
' R_Name   = located by header
' A_CostGroupId = column J
' ------------------------------------------------------------
lastItemRow = wsMain.Cells(wsMain.Rows.Count, "A").End(-4162).Row

For r = 2 To lastItemRow

    itemID = Trim(CStr(wsMain.Cells(r, 1).value))
    rName = Trim(CStr(wsMain.Cells(r, rNameColumn).value))
    costGroup = Trim$(UCase$(CStr(wsMain.Cells(r, costGroupColumn).value)))

    ' --------------------------------------------------------
    ' MIX / WIP COST-GROUP OVERRIDES
    ' --------------------------------------------------------
    ' Mixes are identified by the exact Sys21 code structure:
    '   MM + one letter + three digits + two letters.
    ' WIP items retain their existing R_Name prefix rule.
    '
    ' Both are manufactured items and are tracked separately from
    ' normal purchased RM/PK items.
    If mixItems.exists(itemID) Then

        costGroup = "MX"
        mixWipItems(itemID) = "MIX"

        ' Mix-specific BIS Item_Main values.
        wsMain.Cells(r, colPmfProductType).value = "BOM"
        wsMain.Cells(r, colPrimaryVendor).ClearContents
        wsMain.Cells(r, colCategory).ClearContents
        wsMain.Cells(r, colCategoryHierarchy).ClearContents
        wsMain.Cells(r, colDimension3).ClearContents
        wsMain.Cells(r, colDimension5).value = "3000"
        wsMain.Cells(r, colDimension7).value = "3000"
        wsMain.Cells(r, colItemGroup).value = "3000"

    ElseIf UCase$(Left$(rName, 3)) = "WIP" Then

        costGroup = "IW"

        If itemID <> "" Then
            mixWipItems(itemID) = "WIP"
        End If

    End If

' Write the calculated Cost Group back to Item_Main.
wsMain.Cells(r, costGroupColumn).value = costGroup

If itemID <> "" Then
    costGroups(itemID) = costGroup
End If

Next r

' ------------------------------------------------------------
' Item_OrderSettings
' A_DefaultSite = column A
' D_ItemId      = column C
' E_InventSiteId = column D
' LocationId    = column E
' ------------------------------------------------------------
lastOrderRow = wsOrder.Cells(wsOrder.Rows.Count, "C").End(-4162).Row

For r = 2 To lastOrderRow

    itemID = Trim(CStr(wsOrder.Cells(r, 3).value))
    orderSiteId = Trim(UCase(CStr(wsOrder.Cells(r, 4).value)))

    If itemID <> "" And orderSiteId <> "" Then

        If Not itemSites.exists(itemID) Then
            itemSites.Add itemID, "|" & orderSiteId & "|"
        ElseIf InStr(1, itemSites(itemID), "|" & orderSiteId & "|", vbTextCompare) = 0 Then
            itemSites(itemID) = itemSites(itemID) & orderSiteId & "|"
        End If

    End If

Next r

' ============================================================
' APPROVED SUPPLIER CLEANUP
' ============================================================
' Packaging-page Mix requests are manufactured products, not purchased
' items. Keep the export headers but remove every ApprovedSupplier data row.
wsError = "ApprovedSupplier cleanup"

If mixItems.Count > 0 Then
    lastSupplierRow = wsSupplier.UsedRange.Row + wsSupplier.UsedRange.Rows.Count - 1

    If lastSupplierRow >= 2 Then
        wsSupplier.Rows("2:" & CStr(lastSupplierRow)).Delete
    End If
End If

' ============================================================
' ============================================================
' CROSSREFERENCE FILTERING, PER ITEM
' ============================================================
' COMPANY 26:
' RM / PK + BAG: keep BAG and BMR.
' RM / PK + MLT: keep MLT.
' FG / SL / AL + BAG: keep BAG, BMR and MAN.
' MIX / WIP + BAG: keep BAG and BMR.
'
' COMPANY 27:
' TCB and CHW are exclusive locations for RM / PK / FG.
'
' Other cost groups/sites remain unchanged.
wsError = "CrossReference filtering"

lastCrossRow = wsCross.Cells(wsCross.Rows.Count, "A").End(-4162).Row

For r = lastCrossRow To 2 Step -1

    itemID = Trim(CStr(wsCross.Cells(r, 1).value))
    crossSiteId = Trim(UCase(CStr(wsCross.Cells(r, 4).value)))
    allowedSites = ""

    If costGroups.exists(itemID) And itemSites.exists(itemID) Then

        costGroup = costGroups(itemID)

        If costGroup = "RM" Or costGroup = "PK" Or costGroup = "FG" Then
            If InStr(1, itemSites(itemID), "|TCB|", vbTextCompare) > 0 Then
                allowedSites = "|TCB|"
            ElseIf InStr(1, itemSites(itemID), "|CHW|", vbTextCompare) > 0 Then
                allowedSites = "|CHW|"
            End If
        End If

        If allowedSites = "" Then
            If InStr(1, itemSites(itemID), "|BAG|", vbTextCompare) > 0 Then
                If mixWipItems.exists(itemID) Or costGroup = "RM" Or costGroup = "PK" Then
                    allowedSites = "|BAG|BMR|"
                ElseIf costGroup = "FG" Or costGroup = "SL" Or costGroup = "AL" Then
                    allowedSites = "|BAG|BMR|MAN|"
                End If
            ElseIf InStr(1, itemSites(itemID), "|MLT|", vbTextCompare) > 0 Then
                If costGroup = "RM" Or costGroup = "PK" Then allowedSites = "|MLT|"
            End If
        End If

    End If

    If allowedSites <> "" Then
        If InStr(1, allowedSites, "|" & crossSiteId & "|", vbTextCompare) = 0 Then
            wsCross.Rows(r).Delete
        End If
    End If

Next r

' ============================================================
' BAG / BMR ITEM_ORDERSETTINGS ROWS
' ============================================================
' BAG records are already generated by the standard export.
' For each qualifying AX item, copy each required BAG setup row once
' to create its corresponding BMR setup row.
' SITE: BAG / WHAG -> BMR / WHMR
' DEFAULT: BAG / blank -> BMR / blank
' The source BAG rows are never changed or recreated.
wsError = "Item_OrderSettings BAG / BMR generation"

lastOrderRow = wsOrder.Cells(wsOrder.Rows.Count, "A").End(-4162).Row

For orderRow = 2 To lastOrderRow

    defaultSite = Trim$(UCase$(CStr(wsOrder.Cells(orderRow, 1).value)))
    itemID = Trim$(CStr(wsOrder.Cells(orderRow, 3).value))
    orderSiteId = Trim$(UCase$(CStr(wsOrder.Cells(orderRow, 4).value)))
    locationId = Trim$(UCase$(CStr(wsOrder.Cells(orderRow, 5).value)))
    doCopy = False
    targetWarehouse = vbNullString

    If orderSiteId = "BAG" And costGroups.exists(itemID) Then

        costGroup = UCase$(Trim$(CStr(costGroups(itemID))))

        If costGroup = "RM" Or costGroup = "PK" Or costGroup = "MX" Or _
           costGroup = "IW" Or costGroup = "FG" Or costGroup = "AL" Or _
           costGroup = "SL" Then

            If defaultSite = "SITE" And locationId = "WHAG" Then
                doCopy = True
                targetWarehouse = "WHMR"
            ElseIf defaultSite = "DEFAULT" And locationId = "" Then
                doCopy = True
                targetWarehouse = vbNullString
            End If

        End If

    End If

    If doCopy Then

        matchingTargetRow = False

        For checkRow = 2 To wsOrder.Cells(wsOrder.Rows.Count, "A").End(-4162).Row
            If StrComp(Trim$(CStr(wsOrder.Cells(checkRow, 1).value)), defaultSite, vbTextCompare) = 0 _
               And StrComp(Trim$(CStr(wsOrder.Cells(checkRow, 2).value)), Trim$(CStr(wsOrder.Cells(orderRow, 2).value)), vbTextCompare) = 0 _
               And StrComp(Trim$(CStr(wsOrder.Cells(checkRow, 3).value)), itemID, vbTextCompare) = 0 _
               And StrComp(Trim$(CStr(wsOrder.Cells(checkRow, 4).value)), "BMR", vbTextCompare) = 0 _
               And StrComp(Trim$(CStr(wsOrder.Cells(checkRow, 5).value)), targetWarehouse, vbTextCompare) = 0 Then
                matchingTargetRow = True
                Exit For
            End If
        Next checkRow

        If Not matchingTargetRow Then
            newRow = wsOrder.Cells(wsOrder.Rows.Count, "A").End(-4162).Row + 1

            wsOrder.Rows(orderRow).Copy
            wsOrder.Rows(newRow).PasteSpecial -4104
            xlApp.CutCopyMode = False

            wsOrder.Cells(newRow, 1).value = defaultSite
            wsOrder.Cells(newRow, 4).value = "BMR"
            wsOrder.Cells(newRow, 5).value = targetWarehouse
        End If

    End If

Next orderRow

' BMR / WHMR -> BAG / WHAG REVERSE CHECK
' ============================================================
' If a SITE BMR / WHMR row exists but its matching BAG / WHAG row
' does not, copy the BMR row and restore the BAG site/warehouse values.
' Existing rows are preserved, and matching BAG rows are not duplicated.
wsError = "Item_OrderSettings BMR / BAG reverse generation"

lastOrderRow = wsOrder.Cells(wsOrder.Rows.Count, "A").End(-4162).Row

For orderRow = 2 To lastOrderRow

    defaultSite = Trim$(UCase$(CStr(wsOrder.Cells(orderRow, 1).value)))
    itemID = Trim$(CStr(wsOrder.Cells(orderRow, 3).value))
    orderSiteId = Trim$(UCase$(CStr(wsOrder.Cells(orderRow, 4).value)))
    locationId = Trim$(UCase$(CStr(wsOrder.Cells(orderRow, 5).value)))

    If defaultSite = "SITE" And orderSiteId = "BMR" And _
       locationId = "WHMR" And costGroups.exists(itemID) Then

        costGroup = UCase$(Trim$(CStr(costGroups(itemID))))

        If costGroup = "RM" Or costGroup = "PK" Or costGroup = "MX" Or _
           costGroup = "IW" Or costGroup = "FG" Or costGroup = "AL" Or _
           costGroup = "SL" Then

            matchingTargetRow = False

            For checkRow = 2 To wsOrder.Cells(wsOrder.Rows.Count, "A").End(-4162).Row
                If StrComp(Trim$(CStr(wsOrder.Cells(checkRow, 1).value)), defaultSite, vbTextCompare) = 0 _
                   And StrComp(Trim$(CStr(wsOrder.Cells(checkRow, 2).value)), Trim$(CStr(wsOrder.Cells(orderRow, 2).value)), vbTextCompare) = 0 _
                   And StrComp(Trim$(CStr(wsOrder.Cells(checkRow, 3).value)), itemID, vbTextCompare) = 0 _
                   And StrComp(Trim$(CStr(wsOrder.Cells(checkRow, 4).value)), "BAG", vbTextCompare) = 0 _
                   And StrComp(Trim$(CStr(wsOrder.Cells(checkRow, 5).value)), "WHAG", vbTextCompare) = 0 Then
                    matchingTargetRow = True
                    Exit For
                End If
            Next checkRow

            If Not matchingTargetRow Then
                newRow = wsOrder.Cells(wsOrder.Rows.Count, "A").End(-4162).Row + 1

                wsOrder.Rows(orderRow).Copy
                wsOrder.Rows(newRow).PasteSpecial -4104
                xlApp.CutCopyMode = False

                wsOrder.Cells(newRow, 1).value = defaultSite
                wsOrder.Cells(newRow, 4).value = "BAG"
                wsOrder.Cells(newRow, 5).value = "WHAG"
            End If

        End If

    End If

Next orderRow

' DEFAULT / BMR / blank -> DEFAULT / BAG / blank REVERSE CHECK
' ============================================================
' If a DEFAULT BMR row exists but its matching DEFAULT BAG row
' does not, copy the BMR row and restore the BAG site value.
' Existing rows are preserved, and matching BAG rows are not duplicated.
wsError = "Item_OrderSettings DEFAULT BMR / BAG reverse generation"

lastOrderRow = wsOrder.Cells(wsOrder.Rows.Count, "A").End(-4162).Row

For orderRow = 2 To lastOrderRow

    defaultSite = Trim$(UCase$(CStr(wsOrder.Cells(orderRow, 1).value)))
    itemID = Trim$(CStr(wsOrder.Cells(orderRow, 3).value))
    orderSiteId = Trim$(UCase$(CStr(wsOrder.Cells(orderRow, 4).value)))
    locationId = Trim$(UCase$(CStr(wsOrder.Cells(orderRow, 5).value)))

    If defaultSite = "DEFAULT" And orderSiteId = "BMR" And _
       locationId = "" And costGroups.exists(itemID) Then

        costGroup = UCase$(Trim$(CStr(costGroups(itemID))))

        If costGroup = "RM" Or costGroup = "PK" Or costGroup = "MX" Or _
           costGroup = "IW" Or costGroup = "FG" Or costGroup = "AL" Or _
           costGroup = "SL" Then

            matchingTargetRow = False

            For checkRow = 2 To wsOrder.Cells(wsOrder.Rows.Count, "A").End(-4162).Row
                If StrComp(Trim$(CStr(wsOrder.Cells(checkRow, 1).value)), "DEFAULT", vbTextCompare) = 0 _
                   And StrComp(Trim$(CStr(wsOrder.Cells(checkRow, 2).value)), Trim$(CStr(wsOrder.Cells(orderRow, 2).value)), vbTextCompare) = 0 _
                   And StrComp(Trim$(CStr(wsOrder.Cells(checkRow, 3).value)), itemID, vbTextCompare) = 0 _
                   And StrComp(Trim$(CStr(wsOrder.Cells(checkRow, 4).value)), "BAG", vbTextCompare) = 0 _
                   And StrComp(Trim$(CStr(wsOrder.Cells(checkRow, 5).value)), vbNullString, vbTextCompare) = 0 Then
                    matchingTargetRow = True
                    Exit For
                End If
            Next checkRow

            If Not matchingTargetRow Then
                newRow = wsOrder.Cells(wsOrder.Rows.Count, "A").End(-4162).Row + 1

                wsOrder.Rows(orderRow).Copy
                wsOrder.Rows(newRow).PasteSpecial -4104
                xlApp.CutCopyMode = False

                wsOrder.Cells(newRow, 1).value = "DEFAULT"
                wsOrder.Cells(newRow, 4).value = "BAG"
                wsOrder.Cells(newRow, 5).value = vbNullString
            End If

        End If

    End If

Next orderRow

' FG / SL / AL + BAG -> ADD RR / WHRR AND F1 / WHF1 TO LOCATIONUPDATE
' ============================================================
' Add two rows per unique FG / SL / AL ItemId where that item has BAG in
' Item_OrderSettings.
'
' DataAreaId is taken from the first CrossReference dataAreaId.
wsError = "LocationUpdate additions"

dataAreaID = ""
lastCrossRow = wsCross.Cells(wsCross.Rows.Count, "A").End(-4162).Row

For r = 2 To lastCrossRow

    dataAreaID = Trim(CStr(wsCross.Cells(r, 3).value))

    If dataAreaID <> "" Then Exit For

Next r

For Each itemKey In costGroups.Keys

    itemID = CStr(itemKey)
    costGroup = costGroups(itemID)

    If costGroup = "FG" Or costGroup = "SL" Or costGroup = "AL" Then

        If itemSites.exists(itemID) Then

            If InStr(1, itemSites(itemID), "|BAG|", vbTextCompare) > 0 Then

                newRow = wsLocation.Cells(wsLocation.Rows.Count, "A").End(-4162).Row + 1

                If newRow < 2 Then newRow = 2

                wsLocation.Cells(newRow, 1).value = itemID
                wsLocation.Cells(newRow, 2).value = dataAreaID
                wsLocation.Cells(newRow, 3).value = "RR"
                wsLocation.Cells(newRow, 4).value = "WHRR"

                newRow = wsLocation.Cells(wsLocation.Rows.Count, "A").End(-4162).Row + 1

                wsLocation.Cells(newRow, 1).value = itemID
                wsLocation.Cells(newRow, 2).value = dataAreaID
                wsLocation.Cells(newRow, 3).value = "F1"
                wsLocation.Cells(newRow, 4).value = "WHF1"

            End If

        End If

    End If

Next itemKey

' ============================================================
' EDI DATA SHEET
' ============================================================
' Build the additional EDIData worksheet from the imported source fields
' and the Product / Item_Main data already exported to this workbook.
wsError = "EDIData generation"
BuildEDIDataSheet xlBook, costGroups

' ============================================================
' SAVE AND CLOSE
' ============================================================
wsError = "Saving workbook"

xlBook.Save
xlBook.Close False
xlApp.Quit

Set itemData = Nothing
Set mixItems = Nothing
Set mixWipItems = Nothing
Set costGroups = Nothing
Set itemSites = Nothing
Set wsMain = Nothing
Set wsCross = Nothing
Set wsOrder = Nothing
Set wsLocation = Nothing
Set wsSupplier = Nothing
Set xlBook = Nothing
Set xlApp = Nothing

PostProcessExportOK = True
Exit Sub

PostProcessError:

' Capture the actual error BEFORE cleanup can reset Err.
ErrorNumber = Err.Number
ErrorDescription = Err.Description
PostProcessExportOK = False
PostProcessExportFailureReason = "Post-export Excel processing failed during: " & wsError & _
                                ". Error " & ErrorNumber & ": " & ErrorDescription

On Error Resume Next

If Not xlBook Is Nothing Then xlBook.Close False
If Not xlApp Is Nothing Then xlApp.Quit

Set itemData = Nothing
Set mixWipItems = Nothing
Set costGroups = Nothing
Set itemSites = Nothing
Set wsMain = Nothing
Set wsCross = Nothing
Set wsOrder = Nothing
Set wsLocation = Nothing
Set wsSupplier = Nothing
Set xlBook = Nothing
Set xlApp = Nothing

If Not MainFullProcessRunning Then
    MsgBox "The original export was created, but the post-export Excel changes could not be completed." & vbCrLf & vbCrLf & _
           "Failed during: " & wsError & vbCrLf & _
           "Error " & ErrorNumber & ": " & ErrorDescription, vbExclamation, "Post-Export Processing"
End If

End Sub

Private Function IsMixSys21Code(ByVal sourceCode As String) As Boolean
    sourceCode = UCase$(Trim$(sourceCode))

    ' Exact structure: MM + one alphabetic mix-family letter + 3 digits + 2 letters.
    IsMixSys21Code = (sourceCode Like "MM[A-Z]###[A-Z][A-Z]")
End Function


Private Function FindExportHeaderColumn(ByVal ws As Object, ByVal headerName As String) As Long
    Dim lastColumn As Long
    Dim c As Long
    Dim headerValue As Variant

    lastColumn = ws.Cells(1, ws.Columns.Count).End(-4159).Column

    For c = 1 To lastColumn
        headerValue = ws.Cells(1, c).value

        If Not IsError(headerValue) And Not IsNull(headerValue) Then
            If StrComp(Trim$(CStr(headerValue)), headerName, vbTextCompare) = 0 Then
                FindExportHeaderColumn = c
                Exit Function
            End If
        End If
    Next c

    Err.Raise vbObjectError + 1220, "FindExportHeaderColumn", _
              "Could not find the '" & headerName & "' column in worksheet '" & ws.Name & "'."
End Function


Private Sub BuildEDIDataSheet(ByVal xlBook As Object, ByVal costGroups As Object)

    Dim wsProduct As Object
    Dim wsEDI As Object
    Dim rsEDI As DAO.Recordset
    Dim productNames As Object
    Dim emittedItems As Object
    Dim lastProductRow As Long
    Dim productNumberColumn As Long
    Dim productNameColumn As Long
    Dim r As Long
    Dim outputRow As Long
    Dim itemID As String
    Dim companyCode As String
    Dim sys21Code As String
    Dim CustGroup As String
    Dim customerItemCode As String
    Dim GTIN As String
    Dim caseSize As String
    Dim ediFlag As String
    Dim costGroup As String
    Dim productName As String
    Dim outputKey As String
    Dim headers As Variant
    Dim c As Long
    Dim savedErrNumber As Long
    Dim savedErrDescription As String

    On Error GoTo BuildEDIDataError

    ' Product supplies the item description used to derive CustItemCode.
    Set wsProduct = xlBook.Worksheets("Product")
    productNumberColumn = FindEDIHeaderColumn(wsProduct, "Product number")
    productNameColumn = FindEDIHeaderColumn(wsProduct, "Product Name")

    Set productNames = CreateObject("Scripting.Dictionary")
    productNames.CompareMode = vbTextCompare

    lastProductRow = wsProduct.Cells(wsProduct.Rows.Count, productNumberColumn).End(-4162).Row

    For r = 2 To lastProductRow
        itemID = GetEDIExcelCellText(wsProduct.Cells(r, productNumberColumn))
        productName = GetEDIExcelCellText(wsProduct.Cells(r, productNameColumn))

        If Len(itemID) > 0 Then
            If Not productNames.exists(itemID) Then
                productNames.Add itemID, productName
            End If
        End If
    Next r

    ' Reuse the EDIData worksheet if one is already present. Otherwise create it.
    Set wsEDI = Nothing
    On Error Resume Next
    Set wsEDI = xlBook.Worksheets("EDIData")
    Err.Clear
    On Error GoTo BuildEDIDataError

    If wsEDI Is Nothing Then
        Set wsEDI = xlBook.Worksheets.Add
        wsEDI.Name = "EDIData"
    Else
        wsEDI.Cells.Clear
    End If

    ' Remove only completely empty default Excel sheets (Sheet2, Sheet3, etc.).
    ' Any worksheet containing data, or any deliberately named worksheet, is kept.
    For r = xlBook.Worksheets.Count To 1 Step -1
        If xlBook.Worksheets(r).Name <> "EDIData" Then
            If Left$(xlBook.Worksheets(r).Name, 5) = "Sheet" Then
                If IsNumeric(Mid$(xlBook.Worksheets(r).Name, 6)) Then
                    If xlBook.Application.WorksheetFunction.CountA(xlBook.Worksheets(r).UsedRange) = 0 Then
                        xlBook.Worksheets(r).Delete
                    End If
                End If
            End If
        End If
    Next r

    ' Keep EDIData as the final worksheet in the exported workbook.
    If wsEDI.Index <> xlBook.Worksheets.Count Then
        wsEDI.Move After:=xlBook.Worksheets(xlBook.Worksheets.Count)
    End If

' Open the workbook on Item_Main rather than EDIData.
xlBook.Worksheets("Item_Main").Activate


    headers = Array("DataAreaId", "ItemId", "ItemS21", "CustGroup", "CustItemCode", "GTIN", "CaseSize")

    For c = LBound(headers) To UBound(headers)
        wsEDI.Cells(1, c + 1).value = CStr(headers(c))
    Next c

    ' All output columns are text. This is particularly important for GTINs,
    ' which can begin with zero and must not be converted to scientific notation.
    wsEDI.Columns("A:G").NumberFormat = "@"
    wsEDI.Range("A1:G1").Font.Bold = True

    Set emittedItems = CreateObject("Scripting.Dictionary")
    emittedItems.CompareMode = vbTextCompare

    ' These values already exist in SourceDocumentData from the SharePoint import.
    ' AX Item ID is the generated NewAXItemCode, or ExistingAXItemCode for releases.
    Set rsEDI = CurrentDb.OpenRecordset( _
        "SELECT [Company], [ExistingAXItemCode], [NewAXItemCode], [Sys21ItemCode], " & _
        "[CustGroup], [GTIN], [ItemPackSize], [EDIItem] " & _
        "FROM [SourceDocumentData]", dbOpenSnapshot)

    outputRow = 2

    Do While Not rsEDI.EOF

        ediFlag = GetEDIRecordText(rsEDI, "EDIItem")

        If StrComp(ediFlag, "Yes", vbTextCompare) = 0 Then

            companyCode = GetEDIRecordText(rsEDI, "Company")
            itemID = GetEDIRecordText(rsEDI, "NewAXItemCode")

            If Len(itemID) = 0 Then
                itemID = GetEDIRecordText(rsEDI, "ExistingAXItemCode")
            End If

            If Len(companyCode) = 0 Then
                Err.Raise vbObjectError + 1201, "BuildEDIDataSheet", _
                          "An EDI-enabled SourceDocumentData row has no Company / DataAreaId."
            End If

            If Len(itemID) = 0 Then
                Err.Raise vbObjectError + 1202, "BuildEDIDataSheet", _
                          "An EDI-enabled SourceDocumentData row has no NewAXItemCode or ExistingAXItemCode."
            End If

            If Not costGroups.exists(itemID) Then
                Err.Raise vbObjectError + 1203, "BuildEDIDataSheet", _
                          "EDI item " & itemID & " was not found in Item_Main, so its A_CostGroupId cannot be checked."
            End If

            If Not productNames.exists(itemID) Then
                Err.Raise vbObjectError + 1204, "BuildEDIDataSheet", _
                          "EDI item " & itemID & " was not found in the Product worksheet."
            End If

            outputKey = companyCode & "|" & itemID

            ' One EDIData row per DataAreaId + ItemId, even if an input query returns duplicates.
            If Not emittedItems.exists(outputKey) Then

                costGroup = UCase$(Trim$(CStr(costGroups(itemID))))
                productName = CStr(productNames(itemID))

                customerItemCode = vbNullString
                If costGroup = "FG" Then
                    ' Only standard Finished Goods carry CustItemCode.
                    ' The first token of Product Name is the customer item code.
                    customerItemCode = FirstTokenForEDI(productName)
                End If

                sys21Code = GetEDIRecordText(rsEDI, "Sys21ItemCode")
                CustGroup = GetEDIRecordText(rsEDI, "CustGroup")
                GTIN = GetEDIRecordText(rsEDI, "GTIN")
                caseSize = GetEDIRecordText(rsEDI, "ItemPackSize")

                wsEDI.Cells(outputRow, 1).value = companyCode
                wsEDI.Cells(outputRow, 2).value = itemID
                wsEDI.Cells(outputRow, 3).value = sys21Code
                wsEDI.Cells(outputRow, 4).value = CustGroup
                wsEDI.Cells(outputRow, 5).value = customerItemCode
                wsEDI.Cells(outputRow, 6).value = GTIN
                wsEDI.Cells(outputRow, 7).value = caseSize

                emittedItems.Add outputKey, True
                outputRow = outputRow + 1

            End If

        End If

        rsEDI.MoveNext
    Loop

    wsEDI.Columns("A:G").AutoFit

    rsEDI.Close
    Set rsEDI = Nothing
    Set emittedItems = Nothing
    Set productNames = Nothing
    Set wsEDI = Nothing
    Set wsProduct = Nothing

    Exit Sub

BuildEDIDataError:
    savedErrNumber = Err.Number
    savedErrDescription = Err.Description

    On Error Resume Next
    If Not rsEDI Is Nothing Then rsEDI.Close
    Set rsEDI = Nothing
    Set emittedItems = Nothing
    Set productNames = Nothing
    Set wsEDI = Nothing
    Set wsProduct = Nothing

    On Error GoTo 0
    Err.Raise savedErrNumber, "BuildEDIDataSheet", savedErrDescription

End Sub


Private Function FindEDIHeaderColumn(ByVal ws As Object, ByVal headerName As String) As Long

    Dim lastColumn As Long
    Dim c As Long
    Dim headerValue As Variant

    lastColumn = ws.Cells(1, ws.Columns.Count).End(-4159).Column

    For c = 1 To lastColumn
        headerValue = ws.Cells(1, c).value

        If Not IsError(headerValue) Then
            If StrComp(Trim$(CStr(headerValue)), headerName, vbTextCompare) = 0 Then
                FindEDIHeaderColumn = c
                Exit Function
            End If
        End If
    Next c

    Err.Raise vbObjectError + 1210, "FindEDIHeaderColumn", _
              "Could not find the '" & headerName & "' column in worksheet '" & ws.Name & "'."

End Function


Private Function GetEDIExcelCellText(ByVal targetCell As Object) As String

    Dim cellValue As Variant

    cellValue = targetCell.value

    If IsError(cellValue) Or IsNull(cellValue) Or IsEmpty(cellValue) Then Exit Function

    GetEDIExcelCellText = Trim$(CStr(cellValue))

End Function


Private Function GetEDIRecordText(ByVal rs As DAO.Recordset, ByVal fieldName As String) As String

    Dim fieldValue As Variant

    fieldValue = rs.Fields(fieldName).value

    If IsNull(fieldValue) Or IsEmpty(fieldValue) Then Exit Function

    GetEDIRecordText = Trim$(CStr(fieldValue))

End Function


Private Function FirstTokenForEDI(ByVal sourceText As String) As String

    sourceText = Replace(sourceText, ChrW(160), " ")
    sourceText = Replace(sourceText, vbTab, " ")
    sourceText = Trim$(sourceText)

    Do While InStr(1, sourceText, "  ", vbBinaryCompare) > 0
        sourceText = Replace(sourceText, "  ", " ")
    Loop

    If Len(sourceText) = 0 Then Exit Function

    If InStr(1, sourceText, " ", vbBinaryCompare) > 0 Then
        FirstTokenForEDI = Left$(sourceText, InStr(1, sourceText, " ", vbBinaryCompare) - 1)
    Else
        FirstTokenForEDI = sourceText
    End If

End Function






Private Sub ButtonRunFullProcess_Click()

    Dim failedStage As String
    Dim failureReason As String
    Dim completedStages As String
    Dim remainingStages As String

    MainFullProcessRunning = True
    SharePointImportStepOK = False
    MainImportFailureReason = vbNullString
    MainValidationStepOK = False
    MainAXUpdateStepOK = False
    MainAXUpdateFailureReason = vbNullString
    MainExportStepOK = False
    MainExportFailureReason = vbNullString

    On Error GoTo FullProcessError

    ' STAGE 1: Import
    failedStage = "Import"
    ButtonImp_Click

    If Not SharePointImportStepOK Then
        failureReason = MainImportFailureReason
        If Len(failureReason) = 0 Then failureReason = "The SharePoint import did not report successful completion."
        GoTo FullProcessFailed
    End If

    completedStages = "Import"
    Me.Refresh

    ' STAGE 2: Validation
    failedStage = "Validation"
    ButtonVal_Click

    If Not MainValidationStepOK Then
        failureReason = "Validation did not complete successfully. Review the validation message and the Validation form for the failed checks."
        GoTo FullProcessFailed
    End If

    completedStages = completedStages & ", Validation"
    Me.Refresh

    ' STAGE 3: AX Item Code assignment
    failedStage = "AX Item Code Update"
    ButtonUpAxId_Click

    If Not MainAXUpdateStepOK Then
        failureReason = MainAXUpdateFailureReason
        If Len(failureReason) = 0 Then failureReason = "The AX Item Code update was cancelled, rejected, or did not complete."
        GoTo FullProcessFailed
    End If

   
completedStages = completedStages & ", AX Item Code Update"
Me.Refresh

' STAGE 4: Description Update
failedStage = "Description Update"

If Me.LstAX < Me.LstVal Then
    failureReason = "AX Item Codes have not been updated. Description Update cannot proceed."
    GoTo FullProcessFailed
End If

' Open the description update form and WAIT until it is closed.
DoCmd.OpenForm "SearchNameUpdate", WindowMode:=acDialog

completedStages = completedStages & ", Description Update"
Me.Refresh

' STAGE 5: Export
failedStage = "Export"
ButtonExp_Click


    If Not MainExportStepOK Then
        failureReason = MainExportFailureReason
        If Len(failureReason) = 0 Then failureReason = "The export did not report successful completion."
        GoTo FullProcessFailed
    End If

    completedStages = completedStages & ", Export"

    MsgBox "FULL PROCESS COMPLETED" & vbCrLf & vbCrLf & _
           "All five stages completed successfully:" & vbCrLf & _
"1. Import" & vbCrLf & _
"2. Validation" & vbCrLf & _
"3. AX Item Code Update" & vbCrLf & _
"4. Description Update" & vbCrLf & _
"5. Export" & vbCrLf & vbCrLf & _
           IIf(Len(SPAX_LastQueueMessage) > 0, _
               "SharePoint AX write-back: " & SPAX_LastQueueMessage, _
               "No SharePoint AX write-back was required for this batch.") & _
           IIf(AutoAddedAXItemGroupCount > 0, vbCrLf & vbCrLf & _
               AutoAddedAXItemGroupCount & " new AX Item Group translation(s) were added automatically.", vbNullString), _
           vbInformation, "Run Full Process"
    GoTo FullProcessCleanExit

FullProcessFailed:
    Select Case failedStage
        Case "Import": remainingStages = "Validation, AX Item Code Update, Export"
        Case "Validation": remainingStages = "AX Item Code Update, Export"
        Case "AX Item Code Update": remainingStages = "Description Update, Export"
Case "Description Update": remainingStages = "Export"
Case "Export": remainingStages = "Export did not complete, a partial output file may exist and should be checked before retrying"
        Case Else: remainingStages = "None, all earlier stages completed"
    End Select

    MsgBox "FULL PROCESS STOPPED" & vbCrLf & vbCrLf & _
           "Failed stage: " & failedStage & vbCrLf & _
           "Reason: " & failureReason & vbCrLf & vbCrLf & _
           "Completed: " & IIf(Len(completedStages) = 0, "None", completedStages) & vbCrLf & _
           "Not run: " & remainingStages & vbCrLf & vbCrLf & _
           "Work completed by earlier stages has been left in place.", _
           vbExclamation, "Run Full Process"
    GoTo FullProcessCleanExit

FullProcessError:
    failureReason = "Unexpected error " & Err.Number & ": " & Err.Description
    If Len(failedStage) = 0 Then failedStage = "Workflow Controller"
    Resume FullProcessFailed

FullProcessCleanExit:
    MainFullProcessRunning = False
    On Error Resume Next
    DoCmd.SetWarnings True
    Me.Refresh
End Sub

Private Sub Form_Load()
    UpdateSupplierAXReviewButtonVisibility
    UpdateFinishedGoodButtonVisibility
End Sub

Private Sub ButtonFinG_Click()
    OpenFinishedGoodAXReview
End Sub



Private Sub TrimCrossReferenceColumnE(ByVal wsCross As Object)

    Dim lastRow As Long
    Dim r As Long
    Dim cellValue As Variant

    'Find the last used row in column E
    lastRow = wsCross.Cells(wsCross.Rows.Count, "E").End(-4162).Row

    'Start from row 2, preserving the header
    For r = 2 To lastRow

        cellValue = wsCross.Cells(r, "E").value

        If Not IsError(cellValue) Then
            If Not IsNull(cellValue) Then
                wsCross.Cells(r, "E").value = Trim(CStr(cellValue))
            End If
        End If

    Next r

End Sub

