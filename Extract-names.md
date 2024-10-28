```
Sub extrair_nomes()

Dim planilha As Worksheet
Dim strDirectory As String, strFile As String
Dim i As Integer: i = 3

Set planilha = Worksheets("Sheet1")
'"C:\Users\Usuario\OneDrive\Documents\teste\*"
strDirectory = ActiveSheet.Range("A1").Value '
strFile = Dir(strDirectory, vbNormal)

ActiveSheet.Range("A3:G128").ClearContents

Do While strFile <> ""
    With planilha
        .Cells(i, 1) = strFile
        .Cells(i, 2) = strDirectory + strFile
    If InStr(strFile, "-") > 0 Then
        .Cells(i, 3) = Left(strFile, InStr(strFile, "-") - 1)
    Else
        .Cells(i, 3) = ""
    End If
    End With
    'returns the next file or directory in the path
    strFile = Dir()
    i = i + 1
Loop

End Sub

```
![image](https://github.com/user-attachments/assets/33198fd9-6657-44ef-bf59-d4f57e7c5b9b)
