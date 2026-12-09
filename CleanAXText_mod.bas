Attribute VB_Name = "CleanAXText_mod"

Option Compare Database
Option Explicit

Public Function CleanAXText(ByVal inputValue As Variant) As String

    Dim sourceText As String
    Dim resultText As String
    Dim currentChar As String
    Dim charCode As Long
    Dim i As Long

    If IsNull(inputValue) Or IsEmpty(inputValue) Then
        CleanAXText = vbNullString
        Exit Function
    End If

    sourceText = CStr(inputValue)

    For i = 1 To Len(sourceText)

        currentChar = Mid$(sourceText, i, 1)
        charCode = AscW(currentChar)

        If charCode < 0 Then charCode = charCode + 65536

        Select Case charCode

            ' Non-breaking spaces and Unicode space characters.
            Case 160, 8192 To 8202, 8239, 8287, 12288
                resultText = resultText & " "

            ' Tabs and line breaks become ordinary spaces.
            Case 9, 10, 11, 12, 13, 133
                resultText = resultText & " "

            ' Remove ASCII control characters and C1 controls.
            Case 0 To 8, 14 To 31, 127 To 159

            ' Remove soft hyphens and invisible formatting characters.
            Case 173, 6158, 8203 To 8207, 8234 To 8238, _
                 8288 To 8297, 65279

            ' Remove Unicode noncharacters.
            Case 64976 To 65007, 65534, 65535

 ' Remove currency symbols.
Case 36, 163, 8364, 165, 8361, 8377, 8381, 8382, 8353 To 8363

' Preserve everything else, including accented letters.
Case Else
    resultText = resultText & currentChar

        End Select

    Next i

    ' Remove leading/trailing spaces.
    resultText = Trim$(resultText)

    ' Collapse repeated ordinary spaces.
    Do While InStr(resultText, "  ") > 0
        resultText = Replace(resultText, "  ", " ")
    Loop

    CleanAXText = resultText

End Function


