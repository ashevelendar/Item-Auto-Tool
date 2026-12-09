VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Form_ItemSearchName"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Compare Database

Private Sub NewDescription_AfterUpdate()

    Dim db As DAO.Database
    Dim sql As String
    Dim AXCode As String
    Dim newDesc As String

    Set db = CurrentDb

    AXCode = Replace(Nz(Me.AXCode, ""), "'", "''")
    newDesc = Replace(Trim(Nz(Me.NewDescription, "")), "'", "''")

    If Len(newDesc) > 62 Then
        MsgBox "Item descriptions cannot exceed 62 characters.", vbExclamation
        Me.NewDescription.Undo
        Exit Sub
    End If

    sql = "UPDATE SourceDocumentData " & _
          "SET ItemDesc = '" & newDesc & "' " & _
          "WHERE IIf(Nz([NewAXItemCode], '') = '', " & _
          "[ExistingAXItemCode], [NewAXItemCode]) = '" & AXCode & "';"

    db.Execute sql, dbFailOnError

    Set db = Nothing

End Sub

