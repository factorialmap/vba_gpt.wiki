```
Sub CompararEEnviarEmail()

    Dim Pasta As String
    Dim Arquivo As String
    Dim NomeExtraido As String
    Dim UltimaLinha As Long
    Dim i As Long
    Dim Encontrado As Boolean
    Dim Anexos As Collection
    Dim OutlookApp As Object
    Dim OutlookEmail As Object
    Dim Destinatario As String
    Dim Assunto As String
    Dim CorpoEmail As String

    ' Defina o caminho da pasta
    Pasta = "C:\Meus Documentos\"
    
    ' Inicializar a coleção para armazenar os caminhos dos anexos
    Set Anexos = New Collection
    
    ' Identifique a última linha com dados na coluna A (onde estão os nomes da lista)
    UltimaLinha = Sheets("Planilha1").Cells(Rows.Count, 1).End(xlUp).Row
    
    ' Obter o primeiro arquivo da pasta
    Arquivo = Dir(Pasta & "*.*")
    
    ' Loop para percorrer todos os arquivos na pasta
    Do While Arquivo <> ""
        
        ' Extrair o nome antes do traço
        If InStr(Arquivo, "-") > 0 Then
            NomeExtraido = Left(Arquivo, InStr(Arquivo, "-") - 1)
        Else
            NomeExtraido = Arquivo ' Caso não haja traço, usa o nome completo
        End If
        
        ' Comparar o nome extraído com a lista de itens na coluna A
        Encontrado = False
        For i = 1 To UltimaLinha
            If StrComp(Sheets("Planilha1").Cells(i, 1).Value, NomeExtraido, vbTextCompare) = 0 Then
                Encontrado = True
                Exit For
            End If
        Next i
        
        ' Se o item for encontrado, adicionar o caminho completo do arquivo à lista de anexos
        If Encontrado Then
            Anexos.Add Pasta & Arquivo
        End If
        
        ' Ir para o próximo arquivo
        Arquivo = Dir
    Loop
    
    ' Verifica se existem anexos para enviar
    If Anexos.Count > 0 Then
        ' Configurar os detalhes do e-mail
        Destinatario = "email@exemplo.com"  ' Defina o destinatário
        Assunto = "Itens Correspondentes Encontrados"
        CorpoEmail = "Segue em anexo os arquivos correspondentes aos itens da lista."
        
        ' Iniciar o Outlook
        Set OutlookApp = CreateObject("Outlook.Application")
        Set OutlookEmail = OutlookApp.CreateItem(0)
        
        ' Configurar e-mail
        With OutlookEmail
            .To = Destinatario
            .Subject = Assunto
            .Body = CorpoEmail
            
            ' Anexar os arquivos encontrados
            For Each Anexo In Anexos
                .Attachments.Add Anexo
            Next Anexo
            
            ' Enviar o e-mail (ou use .Display para visualizar antes de enviar)
            .Send
        End With
        
        MsgBox "E-mail enviado com sucesso!", vbInformation
    Else
        MsgBox "Nenhum arquivo correspondente foi encontrado.", vbExclamation
    End If
    
    ' Limpeza
    Set Anexos = Nothing
    Set OutlookEmail = Nothing
    Set OutlookApp = Nothing
    
End Sub
```