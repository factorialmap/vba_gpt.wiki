```
'from
'1234
'1313
'3211

'to 1234,1313,3211

'if office 2016 or 365 use textjoin
=TEXTJOIN(delimiter;ignore_blanks?;value_to_be_joined)

=TEXTJOIN(",", TRUE,A1:A28)


'VBA
Sub long_to_wide() 

Dim i As Integer
Dim s As String

'start at line 8
i = 8

Do Until Cells(i, 1).Value = ""
    If (s = "") Then
        s = Trim(Cells(i, 1).Value)
    Else
        s = s & "," & Trim(Cells(i, 1).Value)
    End If
    i = i + 1 
Loop
    
Cells(7, 2).Value = s

End Sub

```