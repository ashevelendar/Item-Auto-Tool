Attribute VB_Name = "GetUserName_Mod"
Option Compare Database


'Split string'
Public Function String_Split(sInput As String, _
    lIndex As Long, _
    Optional sDelim As String = " ") As String
    On Error GoTo Error_Handler
 
    String_Split = Split(sInput, sDelim)(lIndex)
 
Error_Handler_Exit:
    On Error Resume Next
    Exit Function
 
Error_Handler:
    If Err.Number = 9 Then
        mySplit = ""
    Else
        MsgBox "The following error has occured" & vbCrLf & vbCrLf & _
               "Error Number: " & Err.Number & vbCrLf & _
               "Error Source: String_Split" & vbCrLf & _
               "Error Description: " & Err.Description & _
               Switch(Erl = 0, "", Erl <> 0, vbCrLf & "Line No: " & Erl) _
               , vbOKOnly + vbCritical, "An Error has Occured!"
    End If
    Resume Error_Handler_Exit
End Function

'Grab Current User ID'
Public Function GetUserName() As String
    GetUserName = CreateObject("WScript.Network").UserName
End Function


