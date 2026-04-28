Dim minimo, maximo, qtd, i, numeroSorteado
Dim objDic, resultado, chave
Set objDic = CreateObject("Scripting.Dictionary")

minimo = CInt(InputBox("Digite o valor minimo do intervalo: "))
maximo = CInt(InputBox("Digite o valor maximo do intervalo: "))
qtd = CInt(InputBox("Quantos numeros quer sortear? "))

Randomize

For i = 1 To qtd
    numeroSorteado = Int((maximo - minimo + 1) * Rnd + minimo)
    chave = "Sorteio " & i
    objDic.Add chave, numeroSorteado
Next

resultado = "RESULTADOS DO DICIONARIO:" & vbCrLf & "----------------------------" & vbCrLf

For Each chave In objDic.Keys
    resultado = resultado & chave & ": " & objDic(chave) & vbCrLf
Next

MsgBox resultado

Set objDic = Nothing