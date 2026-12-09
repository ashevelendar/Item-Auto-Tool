Attribute VB_Name = "modSupplierAXReview"
Option Compare Database
Option Explicit

Private Const REVIEW_FORM_NAME As String = "SupplierAXReview"
Private Const REVIEW_BUTTON_NAME As String = "cmdSupplierAXReview"

' Run this procedure ONCE from the VBA Immediate Window (Ctrl+G):
'     BuildSupplierAXReviewUI
' It creates the continuous review form and adds a hidden button to Main.
Public Sub BuildSupplierAXReviewUI()
    On Error GoTo BuildError

    Dim frm As Access.Form
    Dim ctl As Access.Control
    Dim tempFormName As String

    ' Remove a previous generated version so the builder can safely be rerun.
    If FormExists(REVIEW_FORM_NAME) Then
        DoCmd.DeleteObject acForm, REVIEW_FORM_NAME
    End If

' Create the review form.
Set frm = CreateForm

' Create the Form Header section.
DoCmd.RunCommand acCmdFormHdrFtr

tempFormName = frm.Name

    With frm
        .Caption = "Supplier Reference Review"
        .RecordSource = _
            "SELECT * FROM [SourceDocumentData] " & _
            "WHERE [ItemType] IN ('ING','PKG') " & _
            "ORDER BY [Site], [AXSuppACNum], [NewAXItemCode], [ExistingAXItemCode];"
        .DefaultView = 1                 ' Continuous Forms
        .Section(acHeader).Height = 600
        .Section(acDetail).Height = 420
        .Width = 7900
        .AutoCenter = True
        .PopUp = True
        .Modal = False
        .NavigationButtons = True
        .RecordSelectors = False
        .ScrollBars = 2                 ' Vertical only
        .AllowEdits = False
        .AllowAdditions = False
        .AllowDeletions = False
        .DataEntry = False
    End With

    ' Column headings.
    Set ctl = CreateControl(tempFormName, acLabel, acHeader, , , 300, 120, 2300, 360)
    ctl.Name = "lblAXItemCode"
    ctl.Caption = "AX Item Code"
    ctl.FontBold = True
    Set ctl = CreateControl(tempFormName, acLabel, acHeader, , , 2800, 120, 1800, 360)
    ctl.Name = "lblSupplierAC"
    ctl.Caption = "Supplier A/C"
    ctl.FontBold = True
    Set ctl = CreateControl(tempFormName, acLabel, acHeader, , , 4800, 120, 2800, 360)
    ctl.Name = "lblSupplierItemCode"
    ctl.Caption = "Supplier Item Code"
    ctl.FontBold = True

    ' AX Item Code: use the newly assigned code, falling back to the existing
    ' AX code for release records.
    Set ctl = CreateControl(tempFormName, acTextBox, acDetail, , _
        "=IIf(Nz([NewAXItemCode],'')<>'',[NewAXItemCode],[ExistingAXItemCode])", _
        300, 30, 2300, 330)
    ctl.Name = "txtAXItemCode"
    ctl.Locked = True
    ctl.TabStop = False

    Set ctl = CreateControl(tempFormName, acTextBox, acDetail, , "AXSuppACNum", 2800, 30, 1800, 330)
    ctl.Name = "txtSupplierAC"
    ctl.Locked = True
    ctl.TabStop = False

    ' Special rule: PKG at Charnwood (CHW) displays Supplier Item Description.
    ' Every other ING/PKG line displays Supplier Item Code.
    Set ctl = CreateControl(tempFormName, acTextBox, acDetail, , _
        "=IIf(UCase(Nz([ItemType],''))='PKG' And UCase(Nz([Site],''))='CHW',Nz([SupplierItemDesc],''),Nz([SuppItemCode],''))", _
        4800, 30, 2800, 330)
    ctl.Name = "txtSupplierItemCode"
    ctl.Locked = True
    ctl.TabStop = False

    DoCmd.Save acForm, tempFormName
    DoCmd.Close acForm, tempFormName, acSaveYes
    DoCmd.Rename REVIEW_FORM_NAME, acForm, tempFormName

    ' Add the launcher to Main. It starts hidden and is shown only after a
    ' successful SharePoint RMPKG import.
    If Not CurrentProject.AllForms("Main").IsLoaded Then
        DoCmd.OpenForm "Main", acDesign
    Else
        DoCmd.Close acForm, "Main", acSaveYes
        DoCmd.OpenForm "Main", acDesign
    End If

    On Error Resume Next
    Application.DeleteControl "Main", REVIEW_BUTTON_NAME
    On Error GoTo BuildError

    Set ctl = CreateControl("Main", acCommandButton, acDetail, , , _
        14500, 4500, 2500, 520)
    ctl.Name = REVIEW_BUTTON_NAME
    ctl.Caption = "Supplier Details"
    ctl.OnClick = "=OpenSupplierAXReview()"
    ctl.Visible = False
    ctl.FontBold = True

    DoCmd.Save acForm, "Main"
    DoCmd.Close acForm, "Main", acSaveYes

    MsgBox "Supplier Reference Review form and Main button created." & vbCrLf & _
           "The button is initially hidden and will appear after a successful RMPKG SharePoint import.", _
           vbInformation, "Build Complete"
    Exit Sub

BuildError:
    Dim buildErrNumber As Long
    Dim buildErrDescription As String
    buildErrNumber = Err.Number
    buildErrDescription = Err.Description
    On Error Resume Next
    If Len(tempFormName) > 0 Then DoCmd.Close acForm, tempFormName, acSaveNo
    If CurrentProject.AllForms("Main").IsLoaded Then DoCmd.Close acForm, "Main", acSaveNo
    MsgBox "The Supplier Review UI could not be created." & vbCrLf & _
           "Error " & buildErrNumber & ": " & buildErrDescription, vbExclamation, "Builder Error"
End Sub

' Visibility is controlled by the current successful SharePoint import.
Public Sub UpdateSupplierAXReviewButtonVisibility()
    On Error GoTo SafeExit

    If Not CurrentProject.AllForms("Main").IsLoaded Then Exit Sub

    Forms("Main").Controls(REVIEW_BUTTON_NAME).Visible = _
        (SharePointImportStepOK And _
         DCount("*", "SharePointImportStage", "[SourceType]='RMPKG'") > 0 And _
         DCount("*", "SourceDocumentData", "[ItemType] IN ('ING','PKG')") > 0)

SafeExit:
End Sub

' Button action.
Public Function OpenSupplierAXReview() As Boolean
    On Error GoTo OpenError

    If DCount("*", "SourceDocumentData", "[ItemType] IN ('ING','PKG')") = 0 Then
        MsgBox "There are no Raw Material or Packaging records to review.", vbInformation, "Nothing to Review"
        Exit Function
    End If

    DoCmd.OpenForm REVIEW_FORM_NAME, acNormal
    OpenSupplierAXReview = True
    Exit Function

OpenError:
    MsgBox "The Supplier Reference Review form could not be opened." & vbCrLf & _
           "Error " & Err.Number & ": " & Err.Description, vbExclamation, "Open Review Form"
End Function

Private Function FormExists(ByVal formName As String) As Boolean
    Dim ao As AccessObject
    For Each ao In CurrentProject.AllForms
        If StrComp(ao.Name, formName, vbTextCompare) = 0 Then
            FormExists = True
            Exit Function
        End If
    Next ao
End Function
