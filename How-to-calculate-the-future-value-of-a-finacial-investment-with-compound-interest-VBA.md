```
Sub CalculaValorFuturo()
    
    ' Declarar variáveis
    Dim valorInicial As Double
    Dim taxaMensal As Double
    Dim dias As Integer
    Dim valorFuturo As Double
    
    ' Definir valores
    valorInicial = ActiveSheet.Range("B3").Value
    taxaMensal = ActiveSheet.Range("B4").Value
    dias = ActiveSheet.Range("B5").Value
    
    ' Calcula valor futuro
    valorFuturo = valorInicial * (1 + taxaMensal) ^ (dias / 30)
    
    ' Exibe resultado
    MsgBox "Valor futuro: R$ " & Format(valorFuturo, "#,##0.00"), vbInformation, "Resultado"
    
End Sub

```

![image](https://github.com/user-attachments/assets/002c5375-ec1e-45ad-88dc-59f733ee7a16)
