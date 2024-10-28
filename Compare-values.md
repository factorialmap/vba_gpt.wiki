- Checks the column ID vs the file name in the folder and compares whether is has it or not. If there is, insert results in column B, if it doesn't have it, insert results in column C to inform that needs to fix it the base.

```
Sub CompararNomesArquivos()
    Dim pasta As String
    Dim arquivo As String
    Dim nomeExtraido As String
    Dim celula As Range
    Dim encontrado As Boolean
    Dim linhaC As Long
    
    ' Define o caminho da pasta onde os arquivos estão localizados
    pasta = "C:\Users\Usuario\OneDrive\Documents\teste\*" ' Altere o caminho conforme necessário
    
    ' Verifica se a pasta existe
    If Dir(pasta, vbDirectory) = "" Then
        MsgBox "A pasta especificada não existe."
        Exit Sub
    End If
    
    ' Limpa as colunas B e C antes de inserir novos valores
    Range("B2:B28").ClearContents
    Range("C2:C28").ClearContents
    linhaC = 2 ' Linha inicial para a coluna C
    
    ' Percorre todos os arquivos na pasta especificada
    arquivo = Dir(pasta & "*.*")
    Do While arquivo <> ""
        ' Extrai o nome antes do traço
        If InStr(arquivo, "-") > 0 Then
            nomeExtraido = Left(arquivo, InStr(arquivo, "-") - 1)
            
            ' Inicializa a variável de verificação
            encontrado = False
            
            ' Compara com a lista na coluna A (de A2 a A28)
            For Each celula In Range("A2:A28")
                If StrComp(Trim(celula.Value), nomeExtraido, vbTextCompare) = 0 Then
                    ' Insere o nome extraído na coluna B ao lado do nome correspondente na coluna A
                    celula.Offset(0, 1).Value = nomeExtraido
                    encontrado = True
                    Exit For
                End If
            Next celula
            
            ' Se o nome não foi encontrado, insere-o na próxima linha disponível da coluna C
            If Not encontrado Then
                Cells(linhaC, 3).Value = nomeExtraido
                linhaC = linhaC + 1
            End If
        End If
        
        ' Próximo arquivo
        arquivo = Dir
    Loop
    
    MsgBox "Processo concluído!"
End Sub

```