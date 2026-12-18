Attribute VB_Name = "ImportarTicketsOCR"
' =====================================================================
'  IMPORTAÇÃO DE TICKETS DE PESAGEM POR FOTO (OCR do Windows)
'  - Lê todas as fotos de C:\FOTOS em UMA única execução do PowerShell
'  - Todas as fotos são excluídas após a importação
'  - Células com "Não lido" ficam destacadas em amarelo e o nome da
'    foto fica num comentário na coluna A
'  - Motorista em CAIXA ALTA e sem acentos
' =====================================================================

Private Const PASTA_FOTOS As String = "C:\FOTOS\"
Private Const NAO_LIDO As String = "Não lido"
Private Const MINUTOS_SEM_PROGRESSO As Long = 3
' Fotos lidas ao mesmo tempo (o PC tem 2 núcleos; mais que 2 não ficou mais rápido)
Private Const OCR_PROCESSOS As Long = 2

Private mRegEx As Object

Sub ExtrairDadosFotosOCR_Forcado()
    Dim ws As Worksheet, fso As Object, wsh As Object
    Dim listaArquivos As New Collection
    Dim arquivo As String, caminho As String, nomeFoto As String
    Dim pastaTemp As String, psScriptPath As String, listaPath As String
    Dim textoExtraido As String, cmd As String
    Dim i As Long, linha As Long, ultimaLinha As Long
    Dim feitos As Long, ultimoProgresso As Date
    Dim nCompletas As Long, nRevisar As Long
    Dim valores As Variant, colunas As Variant, j As Long
    Dim temFalha As Boolean

    Set ws = ActiveSheet
    Set fso = CreateObject("Scripting.FileSystemObject")

    If Not fso.FolderExists(PASTA_FOTOS) Then
        MsgBox "A pasta " & PASTA_FOTOS & " não foi encontrada!", vbCritical, "Erro"
        Exit Sub
    End If

    ' 1. Coleta as fotos (somente a pasta principal)
    arquivo = Dir(PASTA_FOTOS & "*.*")
    Do While arquivo <> ""
        Select Case LCase$(fso.GetExtensionName(arquivo))
            Case "jpg", "jpeg", "png", "bmp", "tif", "tiff"
                listaArquivos.Add PASTA_FOTOS & arquivo
        End Select
        arquivo = Dir
    Loop

    If listaArquivos.Count = 0 Then
        MsgBox "Nenhuma foto encontrada em " & PASTA_FOTOS, vbExclamation, "Aviso"
        Exit Sub
    End If

    'If MsgBox(listaArquivos.Count & " foto(s) encontrada(s)." & vbCrLf & vbCrLf & _
              "Os dados atuais da planilha (linha 2 em diante) serão apagados. Continuar?", _
              vbYesNo + vbQuestion, "Importar fotos") = vbNo Then Exit Sub

    On Error GoTo Falha
    Application.ScreenUpdating = False
    Application.Cursor = xlWait

    ' 2. Limpa os dados anteriores
    LimparDestaquesAnteriores ws
    ws.Rows("2:" & ws.Rows.Count).ClearContents
    ws.Range("A2:N" & ws.Rows.Count).ClearComments

    ws.Range("A1").Value = "Data"
    ws.Range("B1").Value = "Entrada"
    ws.Range("C1").Value = "1"
    ws.Range("D1").Value = "MTR"
    ws.Range("K1").Value = "Peso"
    ws.Range("L1").Value = "Placa"
    ws.Range("N1").Value = "Motorista"

    ' 3. Prepara pasta temporária, lista de fotos e script
    pastaTemp = Environ("TEMP") & "\ocr_lote_" & Format(Now, "yyyymmdd_hhnnss")   ' sem "\" no final (quebraria as aspas na linha de comando)
    fso.CreateFolder pastaTemp
    listaPath = pastaTemp & "\lista.txt"
    psScriptPath = pastaTemp & "\ocr_lote.ps1"

    Dim conteudoLista As String
    For i = 1 To listaArquivos.Count
        conteudoLista = conteudoLista & listaArquivos(i) & vbCrLf
    Next i
    SalvarTextoUTF8 listaPath, conteudoLista
    SalvarTextoUTF8 psScriptPath, MontarScriptPowerShell()

    ' 4. Executa o OCR de todas as fotos de uma vez, acompanhando o progresso
    '    Rapidez: as fotos são divididas entre OCR_PROCESSOS processos do PowerShell
    Dim nProc As Long, k As Long, nFeitos As Long, todosFim As Boolean
    nProc = OCR_PROCESSOS
    If nProc > listaArquivos.Count Then nProc = listaArquivos.Count
    Set wsh = CreateObject("WScript.Shell")
    For k = 0 To nProc - 1
        cmd = "powershell.exe -NoProfile -ExecutionPolicy Bypass -File """ & psScriptPath & _
              """ -listPath """ & listaPath & """ -outDir """ & pastaTemp & """ -worker " & k & " -workers " & nProc
        wsh.Run cmd, 0, False
    Next k

    feitos = 0
    ultimoProgresso = Now
    Do
        todosFim = True
        For k = 0 To nProc - 1
            If Not fso.FileExists(pastaTemp & "\_fim" & k & ".txt") Then todosFim = False
        Next k
        If todosFim Then Exit Do
        nFeitos = 0
        For i = 1 To listaArquivos.Count
            If fso.FileExists(pastaTemp & "\" & i & ".txt") Then nFeitos = nFeitos + 1
        Next i
        If nFeitos > feitos Then
            feitos = nFeitos
            ultimoProgresso = Now
        End If
        Application.StatusBar = "Lendo fotos com OCR: " & feitos & " de " & listaArquivos.Count & "..."
        If Now - ultimoProgresso > TimeSerial(0, MINUTOS_SEM_PROGRESSO, 0) Then
            Err.Raise vbObjectError + 513, , "O OCR ficou mais de " & MINUTOS_SEM_PROGRESSO & _
                      " minutos sem progresso. Nenhuma foto foi excluída."
        End If
        DoEvents
        Application.Wait Now + TimeSerial(0, 0, 1)
    Loop

    ' 5. Interpreta o texto de cada foto e preenche a planilha
    colunas = Array("A", "B", "D", "K", "L", "N")
    linha = 2
    For i = 1 To listaArquivos.Count
        caminho = listaArquivos(i)
        nomeFoto = fso.GetFileName(caminho)
        Application.StatusBar = "Interpretando " & i & " de " & listaArquivos.Count & ": " & nomeFoto

        textoExtraido = LerTextoUTF8(pastaTemp & "\" & i & ".txt")

        valores = Array(ExtrairData(textoExtraido), ExtrairHoraEntrada(textoExtraido), _
                        ExtrairMTR(textoExtraido), ExtrairPesoLiquido(textoExtraido), _
                        ExtrairPlaca(textoExtraido), ExtrairMotorista(textoExtraido))

        ws.Cells(linha, "A").NumberFormat = "dd/mm/yyyy"
        ws.Cells(linha, "B").NumberFormat = "hh:mm"
        ws.Cells(linha, "D").NumberFormat = "0"
        ws.Cells(linha, "K").NumberFormat = "0"
        ws.Cells(linha, "L").NumberFormat = "@"
        ws.Cells(linha, "N").NumberFormat = "@"
        ws.Cells(linha, "C").Value = 1

        temFalha = False
        For j = 0 To UBound(colunas)
            ws.Cells(linha, colunas(j)).Value = valores(j)
            If VarType(valores(j)) = vbString Then
                If valores(j) = NAO_LIDO Then
                    ws.Cells(linha, colunas(j)).Interior.Color = CorRevisar()
                    temFalha = True
                End If
            End If
        Next j

        If temFalha Then
            ' Anota o nome da foto na célula A para ajudar na conferência
            If Left$(textoExtraido, 9) = "ERRO_OCR:" Then
                ws.Cells(linha, "A").AddComment "Foto: " & nomeFoto & vbLf & textoExtraido
            Else
                ws.Cells(linha, "A").AddComment "Foto: " & nomeFoto
            End If
            nRevisar = nRevisar + 1
        Else
            nCompletas = nCompletas + 1
        End If

        ' Exclui a foto após importar (mesmo com campo "Não lido")
        On Error Resume Next
        SetAttr caminho, vbNormal
        Kill caminho
        On Error GoTo Falha

        linha = linha + 1
    Next i

    ' 6. Ordena pelo horário de Entrada (coluna B)
    ultimaLinha = linha - 1
    If ultimaLinha >= 3 Then
        With ws.Sort
            .SortFields.Clear
            .SortFields.Add Key:=ws.Range("B2:B" & ultimaLinha), _
                SortOn:=xlSortOnValues, Order:=xlAscending, DataOption:=xlSortNormal
            .SetRange ws.Range("A1:N" & ultimaLinha)
            .Header = xlYes
            .MatchCase = False
            .Orientation = xlTopToBottom
            .Apply
        End With
    End If

    RestaurarAmbiente fso, pastaTemp

    If nRevisar = 0 Then
        MsgBox listaArquivos.Count & " foto(s) importada(s), ordenada(s) por horário e excluída(s)!", _
               vbInformation, "Concluído"
    Else
        MsgBox listaArquivos.Count & " foto(s) importada(s), ordenada(s) por horário e excluída(s)." & vbCrLf & vbCrLf & _
               "• " & nCompletas & " lida(s) por completo" & vbCrLf & _
               "• " & nRevisar & " com campo(s) """ & NAO_LIDO & """ (em amarelo;" & vbCrLf & _
               "   o nome da foto está no comentário da coluna A).", _
               vbExclamation, "Concluído com pendências"
    End If
    Exit Sub

Falha:
    Dim msgErro As String
    msgErro = Err.Description
    On Error Resume Next
    RestaurarAmbiente fso, pastaTemp
    MsgBox "Erro durante a importação:" & vbCrLf & vbCrLf & msgErro, vbCritical, "Erro"
End Sub

' =====================================================================
'  EXTRATORES
' =====================================================================

' 1. DATA (formato brasileiro DD/MM/AAAA, sem inversão)
Function ExtrairData(ByVal t As String) As Variant
    Dim padroes As Variant, p As Variant, m As Object
    Dim d As Long, mes As Long, a As Long

    padroes = Array( _
        "(?:D[aá]t[aá]|Oata)\s*[:;.\-]?\s*([0-3O]\d)\s*[/\-\.\s1Il]\s*([01O]\d)\s*[/\-\.\s1Il]\s*(202\d|2[5-9])\b", _
        "\b([0-3O]\d)\s*[/\-\.]\s*([01O]\d)\s*[/\-\.]\s*(202\d)\b", _
        "\b([0-3O]\d)\s*[/\-\.]\s*([01O]\d)\s*[/\-\.]\s*(2[5-9])\b")

    For Each p In padroes
        For Each m In Casamentos(t, CStr(p))
            d = Val(LimparDigitosOCR(m.SubMatches(0)))
            mes = Val(LimparDigitosOCR(m.SubMatches(1)))
            a = Val(LimparDigitosOCR(m.SubMatches(2)))
            If a < 100 Then a = 2000 + a
            If DataPlausivel(d, mes, a) Then
                ExtrairData = DateSerial(a, mes, d)
                Exit Function
            End If
        Next m
    Next p

    ExtrairData = NAO_LIDO
End Function

' Rejeita 31/02, 30/02 etc. (DateSerial "rolaria" para março) e datas no futuro
Private Function DataPlausivel(ByVal d As Long, ByVal mes As Long, ByVal a As Long) As Boolean
    If a < 2020 Or a > 2099 Or mes < 1 Or mes > 12 Or d < 1 Or d > 31 Then Exit Function
    If Day(DateSerial(a, mes, d)) <> d Then Exit Function
    DataPlausivel = (DateSerial(a, mes, d) <= Date + 1)
End Function

' 2. HORA DE ENTRADA (TimeSerial para ordenar corretamente)
Function ExtrairHoraEntrada(ByVal t As String) As Variant
    Dim m As Object, h As Long, mn As Long

    ' Camada 1: logo após "Entrada"/"Entr"
    For Each m In Casamentos(t, "Entr[a-z]*\s*[:;.\-]?\s*([0-2O]\d)\s*[:;.\-\s]?\s*([0-5O]\d)\b")
        h = Val(LimparDigitosOCR(m.SubMatches(0)))
        mn = Val(LimparDigitosOCR(m.SubMatches(1)))
        If h <= 23 And mn <= 59 Then
            ExtrairHoraEntrada = TimeSerial(h, mn, 0)
            Exit Function
        End If
    Next m

    ' Camada 2: primeiro HH:MM com dois-pontos
    For Each m In Casamentos(t, "\b([01]\d|2[0-3])\s*:\s*([0-5]\d)\b")
        ExtrairHoraEntrada = TimeSerial(Val(m.SubMatches(0)), Val(m.SubMatches(1)), 0)
        Exit Function
    Next m

    ' Camada 3: HH.MM, desde que não seja pedaço de data (ex.: 23.11.2026)
    For Each m In Casamentos(t, "(?:^|[^\d\./\-])([01]\d|2[0-3])\.([0-5]\d)(?![\d\./\-])")
        ExtrairHoraEntrada = TimeSerial(Val(m.SubMatches(0)), Val(m.SubMatches(1)), 0)
        Exit Function
    Next m

    ExtrairHoraEntrada = NAO_LIDO
End Function

' 3. MTR (10 dígitos começando pelo ano: 25, 26 ou 27)
'    O OCR do Windows costuma perder sequências de "1" (ex.: 2611112804) ou
'    trocar o 1 por I, l, L, |, !, ]. Por isso:
'    - a linha do MTR também é lida pelo Tesseract (seção ===MTR_TESS===),
'      em várias versões da imagem, aceitando só dígitos;
'    - todas as leituras (Tesseract + Windows) votam e o número final é
'      decidido dígito a dígito pela maioria.
Function ExtrairMTR(ByVal t As String) As String
    Const c As String = "0-9OoQDdIiLl|!\]\[SsZzBbGgq"
    Dim votos As Object, m As Object
    Dim tWin As String, tTess As String, p As Long

    Set votos = CreateObject("Scripting.Dictionary")
    p = InStr(1, t, "===MTR_TESS===", vbBinaryCompare)
    If p > 0 Then
        tWin = Left$(t, p - 1)
        tTess = Mid$(t, p)
    Else
        tWin = t
    End If

    ' a) Tesseract (somente dígitos)
    For Each m In Casamentos(tTess, "MTR_TESS:\s*(2[5-7]\d{8})")
        votos(m.SubMatches(0)) = votos(m.SubMatches(0)) + 1
    Next m
    ' a2) Tesseract no recorte justo da linha do MTR, ampliado: é a leitura
    '     mais confiável (não troca 8 por 6), por isso vale 2 votos
    For Each m In Casamentos(tTess, "MTR_TESS2:\s*(2[5-7]\d{8})")
        votos(m.SubMatches(0)) = votos(m.SubMatches(0)) + 2
    Next m

    ' b) OCR do Windows, logo após o rótulo "MTR". O mesmo texto aparece
    '    repetido em cada passada (linhas remontadas + texto bruto), então
    '    cada número vale no máximo 1 voto por passada (normal/contraste 1/2)
    Dim secoes() As String, sec As Variant, votosSec As Object, k As Variant, votosWin As Long
    secoes = Split(tWin, "===CONTRASTE")
    For Each sec In secoes
        Set votosSec = CreateObject("Scripting.Dictionary")
        For Each m In Casamentos(CStr(sec), "M\s?T\s?R[^\d\r\n]{0,20}?([" & c & "](?:[" & c & "]|[ \.\-](?=[" & c & "])){8,20})")
            VotarMTR votosSec, m.SubMatches(0), False
        Next m
        For Each k In votosSec.Keys
            votos(k) = votos(k) + 1
            votosWin = votosWin + 1
        Next k
    Next sec

    ' c) O Windows não leu o rótulo "MTR" (ex.: juntou com o texto da folha
    '    de trás): número de 10 dígitos com ano (25-27) e mês plausível,
    '    também no máximo 1 voto por passada
    If votosWin = 0 Then
        For Each sec In secoes
            Set votosSec = CreateObject("Scripting.Dictionary")
            For Each m In Casamentos(CStr(sec), "(?:^|[^0-9A-Za-z|!\]\[])([" & c & "]{10,12})(?![0-9A-Za-z|!\]\[])")
                If ContarDigitos(m.SubMatches(0)) >= 6 Then VotarMTR votosSec, m.SubMatches(0), True
            Next m
            For Each k In votosSec.Keys
                votos(k) = votos(k) + 1
            Next k
        Next sec
    End If

    If votos.Count = 0 Then
        ExtrairMTR = NAO_LIDO
    Else
        ExtrairMTR = VotacaoPorDigito(votos)
    End If
End Function

' Converte o trecho lido em dígitos e registra 1 voto para o MTR encontrado nele
Private Sub VotarMTR(ByVal votos As Object, ByVal trecho As String, ByVal exigirMes As Boolean)
    Dim s As String, i As Long, cand As String
    s = LimparDigitosMTR(trecho)
    For i = 1 To Len(s) - 9
        cand = Mid$(s, i, 10)
        Select Case Left$(cand, 2)
            Case "25", "26", "27"
                If exigirMes Then
                    If Mid$(cand, 3, 1) <> "0" And Mid$(cand, 3, 1) <> "1" Then Exit Sub
                End If
                votos(cand) = votos(cand) + 1
                Exit Sub
        End Select
    Next i
End Sub

' Escolhe, posição por posição, o dígito com mais votos
' (empate: fica o dígito do candidato mais votado)
Private Function VotacaoPorDigito(ByVal votos As Object) As String
    Dim k As Variant, pos As Long, d As Long, dig As Long
    Dim cont(0 To 9) As Double, maxV As Double
    Dim melhor As String, res As String

    For Each k In votos.Keys
        If votos(k) > maxV Then maxV = votos(k): melhor = k
    Next k
    For pos = 1 To 10
        Erase cont
        For Each k In votos.Keys
            d = CLng(Mid$(k, pos, 1))
            cont(d) = cont(d) + votos(k)
        Next k
        dig = CLng(Mid$(melhor, pos, 1))
        For d = 0 To 9
            If cont(d) > cont(dig) Then dig = d
        Next d
        res = res & CStr(dig)
    Next pos
    VotacaoPorDigito = res
End Function

' Igual à LimparDigitosOCR, mas com todas as formas que o OCR usa para o "1"
Private Function LimparDigitosMTR(ByVal s As String) As String
    Dim i As Long, c As String, res As String
    For i = 1 To Len(s)
        c = Mid$(s, i, 1)
        Select Case c
            Case "O", "o", "Q", "D", "d": c = "0"
            Case "I", "i", "l", "L", "|", "!", "]", "[": c = "1"
            Case "Z", "z": c = "2"
            Case "S", "s": c = "5"
            Case "G", "b": c = "6"
            Case "B": c = "8"
            Case "g", "q": c = "9"
        End Select
        If c Like "#" Then res = res & c
    Next i
    LimparDigitosMTR = res
End Function

' 4. PESO LÍQUIDO: o valor vem SOMENTE do campo "Peso Líquido (Kg)".
' Bruto e Tara servem apenas para conferir e nunca são devolvidos.
' Na dúvida devolve NAO_LIDO, para revisão manual.
Function ExtrairPesoLiquido(ByVal t As String) As Variant
    Const ROT_LIQ As String = "L[ií1lI!|]qu[ií1lI!|]d[o0]"
    Dim tLimpo As String, trio As String, partes As Variant
    Dim votos As Object, chave As Variant
    Dim pesoBruto As Long, pesoTara As Long, v As Long
    Dim melhor As Long, melhorVotos As Long, confere As Boolean, aceita As Boolean

    tLimpo = LimparNumerosNaoPeso(Replace(Replace(t, vbCrLf, vbLf), vbCr, vbLf))
    Set votos = VotosPeso(tLimpo, ROT_LIQ, True)
    pesoBruto = MaisVotado(VotosPeso(tLimpo, "Brut[o0]", False))
    pesoTara = MaisVotado(VotosPeso(tLimpo, "\b[TR]a[rt]a\b", False))

    ' Os três números em sequência vertical: Bruto, Tara, Líquido (nesta ordem)
    trio = TrioVertical(tLimpo)
    If trio <> "" Then
        partes = Split(trio, "|")
        pesoBruto = CLng(partes(0))
        pesoTara = CLng(partes(1))
        votos("" & partes(2)) = votos("" & partes(2)) + 2
    End If

    confere = (pesoTara > 0 And pesoBruto > pesoTara)
    For Each chave In votos.Keys
        v = CLng(chave)
        If confere Then
            aceita = (Abs((pesoBruto - pesoTara) - v) <= 20)
        Else
            aceita = (v <> pesoTara And v <> pesoBruto)
        End If
        If aceita And votos(chave) > melhorVotos Then
            melhor = v
            melhorVotos = votos(chave)
        End If
    Next

    ' Bruto ou Tara mal lidos: só aceita o campo Líquido se várias leituras concordarem
    If melhor = 0 And confere And trio = "" Then
        For Each chave In votos.Keys
            v = CLng(chave)
            If v <> pesoTara And v <> pesoBruto And votos(chave) >= 3 And votos(chave) > melhorVotos Then
                melhor = v
                melhorVotos = votos(chave)
            End If
        Next
    End If

    ' O OCR às vezes lê o ponto do milhar como um dígito (10.310 -> 100310).
    ' Tira esse dígito e só aceita se bater com Bruto - Tara (o valor continua
    ' vindo do campo Líquido; Bruto e Tara só conferem)
    If melhor = 0 And confere Then
        Dim lns As Variant, k As Long, sN As String, cN As Long
        lns = Split(tLimpo, vbLf)
        For k = 0 To UBound(lns)
            If PodeTerRotulo(lns(k), ROT_LIQ) Then
                sN = BuscarRegExSub(lns(k), ROT_LIQ & "[^\d]{0,40}(\d{5,6})(?!\d)")
                If sN <> "" Then
                    cN = CLng(Left$(sN, Len(sN) - 4) & Right$(sN, 3))
                    If cN >= 300 And Abs((pesoBruto - pesoTara) - cN) <= 20 Then
                        melhor = cN
                        Exit For
                    End If
                End If
            End If
        Next k
    End If

    If melhor > 0 Then
        ExtrairPesoLiquido = melhor
    Else
        ExtrairPesoLiquido = NAO_LIDO
    End If
End Function

' Conta, em todas as leituras do OCR, o número escrito ao lado do rótulo.
' olharLinhaSeguinte: se a linha do rótulo não tem número, usa a linha de baixo
' (menos nos blocos RAW, em que os números vêm em outra ordem).
Private Function VotosPeso(ByVal tLimpo As String, ByVal rotulo As String, ByVal olharLinhaSeguinte As Boolean) As Object
    Dim d As Object, linhas As Variant, i As Long, s As String, emRaw As Boolean
    Dim mc As Object, v As Long

    Set d = CreateObject("Scripting.Dictionary")
    linhas = Split(tLimpo, vbLf)
    For i = 0 To UBound(linhas)
        If Left(linhas(i), 3) = "===" Then emRaw = (InStr(linhas(i), "RAW") > 0)
        If PodeTerRotulo(linhas(i), rotulo) Then
            ' Rótulo + número numa busca só (se casar, o rótulo está na linha);
            ' o rótulo sozinho só é testado quando é preciso olhar a linha de baixo
            v = 0
            s = BuscarRegExSub(linhas(i), rotulo & "[^\d]{0,40}([1-5]?\d[\.,\s]?\d{3})(?!\d)")
            If s <> "" Then
                v = CLng(SomenteDigitos(s))
            ElseIf olharLinhaSeguinte And Not emRaw And i < UBound(linhas) Then
                If Casamentos(linhas(i), rotulo).Count > 0 Then
                    If Casamentos(linhas(i + 1), "Brut[o0]|\b[TR]a[rt]a\b").Count = 0 Then
                        Set mc = Casamentos(linhas(i + 1), "(?:^|\s)([1-5]?\d[\.,]\d{3})(?!\d)")
                        If mc.Count > 0 Then v = CLng(SomenteDigitos(mc(mc.Count - 1).SubMatches(0)))
                    End If
                End If
            End If
            If v >= 300 And v <= 55000 Then d("" & v) = d("" & v) + 1
        End If
    Next
    Set VotosPeso = d
End Function

' Filtro rápido (só VBA, sem RegExp): a linha só pode ter o rótulo se tiver
' estas letras. Não muda o resultado, só evita testar o RegExp à toa.
Private Function PodeTerRotulo(ByVal linha As String, ByVal rotulo As String) As Boolean
    Dim p As Long, l As String
    Select Case rotulo
        Case "Brut[o0]"
            PodeTerRotulo = (InStr(1, linha, "bruto", vbTextCompare) > 0) Or (InStr(1, linha, "brut0", vbTextCompare) > 0)
        Case "\b[TR]a[rt]a\b"
            PodeTerRotulo = (InStr(1, linha, "tara", vbTextCompare) > 0) Or (InStr(1, linha, "tata", vbTextCompare) > 0) Or _
                            (InStr(1, linha, "rara", vbTextCompare) > 0) Or (InStr(1, linha, "rata", vbTextCompare) > 0)
        Case Else
            If InStr(1, rotulo, "qu", vbBinaryCompare) > 0 Then
                ' Líquido: precisa de L ? qu ? d (com qualquer letra no lugar dos "i")
                l = LCase$(linha)
                p = InStr(1, l, "qu", vbBinaryCompare)
                Do While p > 0
                    If p >= 3 Then
                        If Mid$(l, p - 2, 1) = "l" And Mid$(l, p + 3, 1) = "d" Then PodeTerRotulo = True: Exit Function
                    End If
                    p = InStr(p + 1, l, "qu", vbBinaryCompare)
                Loop
            Else
                PodeTerRotulo = True
            End If
    End Select
End Function

Private Function MaisVotado(ByVal d As Object) As Long
    Dim chave As Variant, n As Long
    For Each chave In d.Keys
        If d(chave) > n Then
            n = d(chave)
            MaisVotado = CLng(chave)
        End If
    Next
End Function

' Três linhas seguidas só com número em que a 1ª menos a 2ª dá a 3ª (tolerância 20 kg).
' A ordem no papel é Bruto, Tara, Líquido. Devolve "bruto|tara|liquido" ou "".
Private Function TrioVertical(ByVal tLimpo As String) As String
    Const NUM As String = "[ \t]*([1-5]?\d[\.,]\d{3})[ \t]*"
    Dim m As Object, d As Object, a As Long, b As Long, c As Long
    Dim chave As Variant, n As Long

    Set d = CreateObject("Scripting.Dictionary")
    For Each m In Casamentos(tLimpo, "^" & NUM & "\n" & NUM & "\n" & NUM & "$")
        a = CLng(SomenteDigitos(m.SubMatches(0)))
        b = CLng(SomenteDigitos(m.SubMatches(1)))
        c = CLng(SomenteDigitos(m.SubMatches(2)))
        If a > b And c >= 300 And Abs((a - b) - c) <= 20 Then
            d(a & "|" & b & "|" & c) = d(a & "|" & b & "|" & c) + 1
        End If
    Next
    For Each chave In d.Keys
        If d(chave) > n Then
            n = d(chave)
            TrioVertical = chave
        End If
    Next
End Function

Private Function LimparNumerosNaoPeso(ByVal t As String) As String
    ' Dica: acrescente aqui (separados por |) números fixos do SEU ticket que
    ' possam ser confundidos com peso, como código do resíduo ou do contrato.
    With RegExConfigurado("\d{2}[\.\s]?\d{3}[\.\s]?\d{3}[/\s]?\d{4}[\-\s]?\d{2}|\b2[5-7]\d{8}\b|\b01\d{6}\b|\b\d{4}\-\d{4}\b|O\.?\s*S\.?\s*\d+")
        LimparNumerosNaoPeso = .Replace(t, " ")
    End With
End Function

' 5. PLACA
Function ExtrairPlaca(ByVal t As String) As String
    Dim m As Object, cand As String, pCorrigida As String

    ' Aceita espaço/hífen entre os caracteres (o OCR costuma ler "ABC1D23" como "ABCI D23")
    For Each m In Casamentos(t, "(?:P[l1iI]aca|laca)(?!\s*d[o0])\s*[:;.\-]?\s*([A-Z0-9](?:[ \-]?[A-Z0-9]){6})\b")
        cand = UCase$(Replace(Replace(m.SubMatches(0), " ", ""), "-", ""))
        pCorrigida = CorrigirFormatoPlaca(cand)
        If ValidarPlacaPadrao(pCorrigida) Then
            ExtrairPlaca = pCorrigida
            Exit Function
        End If
    Next m

    For Each m In Casamentos(t, "\b([A-Z]{2}[A-Z0-9][ \-]?[0-9OISD] ?[A-Z0-9][0-9OISB]{2})\b")
        cand = UCase$(Replace(Replace(m.SubMatches(0), " ", ""), "-", ""))
        If Not (cand Like "RESIDU*" Or _
                cand Like "ROLLON*" Or cand Like "MANIF*") Then
            pCorrigida = CorrigirFormatoPlaca(cand)
            If ValidarPlacaPadrao(pCorrigida) And ContarDigitos(cand) >= 2 Then
                ExtrairPlaca = pCorrigida
                Exit Function
            End If
        End If
    Next m

    ExtrairPlaca = NAO_LIDO
End Function

' 6. MOTORISTA (primeiro nome em CAIXA ALTA e sem acentos)
Function ExtrairMotorista(ByVal t As String) As String
    Dim m As Object, cand As String, tMot As String, p As Long

    ' A seção MOT_TESS (Tesseract na linha do motorista) é tratada à parte
    p = InStr(1, t, "===MOT_TESS===", vbBinaryCompare)
    If p > 0 Then tMot = Mid$(t, p): t = Left$(t, p - 1)

    ' Tesseract na linha do motorista (só existe quando o Windows não leu o rótulo
    ' inteiro): vale primeiro, se 2 ou mais leituras concordarem
    If tMot <> "" Then
        cand = MotoristaTesseract(tMot)
        If cand <> "" Then
            ExtrairMotorista = cand
            Exit Function
        End If
    End If

    For Each m In Casamentos(t, "(?:M[o0]t[o0]r[i1lI]sta|t[o0]r[i1lI]sta|M[o0]t[o0]r[i1lI]s)\s*[:;.\-]?\s*([A-Za-zÀ-ÿ]{3,})")
        cand = UCase$(RemoverAcentos(Trim$(m.SubMatches(0))))
        Select Case cand
            Case "TRANSPORTADOR", "TRANSPORTADORA", "EQUIPAMENTO", "PLACA", "CPF", "RG", "CNH", "NOME", "ASSINATURA"
            Case Else
                ExtrairMotorista = cand
                Exit Function
        End Select
    Next m

    For Each m In Casamentos(t, "\b([A-Za-zÀ-ÿ]{3,15})\s+[A-Za-zÀ-ÿ\s]{3,35}[\r\n]+\s*Transportador")
        cand = UCase$(RemoverAcentos(Trim$(m.SubMatches(0))))
        Select Case cand
            Case "PESO", "TARA", "LIQUIDO", "BRUTO"
            Case Else
                ExtrairMotorista = cand
                Exit Function
        End Select
    Next m

    ExtrairMotorista = NAO_LIDO
End Function

' Lê as linhas "MOT_TESS: ..." (só VBA, sem objetos externos). Em cada linha o
' nome é a palavra depois do rótulo (reconhecido por "tori": Motorista, sjotorista,
' Dotorista...) ou, sem rótulo, a primeira palavra só de letras. Um nome que começa
' com outro (JUA -> JUAN) soma os votos dele. Precisa de 2 votos e sem empate.
Private Function MotoristaTesseract(ByVal tMot As String) As String
    Dim linhas As Variant, i As Long, j As Long, w As Variant, ini As Long
    Dim nomes() As String, nv As Long, a As Long, b As Long
    Dim pont() As Long, melhor As Long, empate As Boolean, cand As String

    linhas = Split(Replace(tMot, vbCr, ""), vbLf)
    ReDim nomes(0 To UBound(linhas) + 1)
    For i = 0 To UBound(linhas)
        If Left$(linhas(i), 9) = "MOT_TESS:" Then
            w = Split(Trim$(Mid$(linhas(i), 10)), " ")
            ini = 0
            For j = 0 To UBound(w)
                If InStr(1, w(j), "tori", vbTextCompare) > 0 Then ini = j + 1: Exit For
            Next j
            cand = ""
            For j = ini To UBound(w)
                cand = SoLetrasPontas(w(j))
                If Len(cand) >= 3 And EhSoLetras(cand) Then Exit For
                cand = ""
            Next j
            cand = UCase$(RemoverAcentos(cand))
            Select Case cand
                Case "", "TRANSPORTADOR", "TRANSPORTADORA", "EQUIPAMENTO", "PLACA", "CPF", "RG", "CNH", "NOME", "ASSINATURA"
                Case Else
                    nomes(nv) = cand: nv = nv + 1
            End Select
        End If
    Next i
    If nv = 0 Then Exit Function

    ReDim pont(0 To nv - 1)
    For a = 0 To nv - 1
        For b = 0 To nv - 1
            If Left$(nomes(a), Len(nomes(b))) = nomes(b) Then pont(a) = pont(a) + 1
        Next b
    Next a
    melhor = 0
    For a = 1 To nv - 1
        If pont(a) > pont(melhor) Then melhor = a
    Next a
    For a = 0 To nv - 1
        If nomes(a) <> nomes(melhor) And pont(a) = pont(melhor) Then empate = True
    Next a
    If pont(melhor) >= 2 And Not empate Then MotoristaTesseract = nomes(melhor)
End Function

' Tira pontuação e símbolos das pontas da palavra
Private Function SoLetrasPontas(ByVal s As String) As String
    Do While Len(s) > 0
        If EhSoLetras(Left$(s, 1)) Then Exit Do
        s = Mid$(s, 2)
    Loop
    Do While Len(s) > 0
        If EhSoLetras(Right$(s, 1)) Then Exit Do
        s = Left$(s, Len(s) - 1)
    Loop
    SoLetrasPontas = s
End Function

Private Function EhSoLetras(ByVal s As String) As Boolean
    Dim i As Long
    If Len(s) = 0 Then Exit Function
    For i = 1 To Len(s)
        If Not (Mid$(s, i, 1) Like "[A-Za-zÀ-ÖØ-öø-ÿ]") Then Exit Function
    Next i
    EhSoLetras = True
End Function

' =====================================================================
'  AUXILIARES
' =====================================================================

' Um único objeto RegExp reaproveitado (antes era criado um por chamada)
' Rapidez: cada acesso a um objeto externo (RegExp) é lento no Excel do usuário.
' Por isso cada padrão ganha o seu próprio objeto, criado uma vez e reaproveitado
' (a busca na lista é só VBA, sem trocar o .Pattern a cada linha)
Private Function RegExConfigurado(ByVal padrao As String, Optional ByVal ignorarCaixa As Boolean = True) As Object
    Static padroes() As String, caixas() As Boolean, objs() As Object, n As Long
    Dim i As Long, re As Object
    For i = 1 To n
        If caixas(i) = ignorarCaixa Then
            If StrComp(padroes(i), padrao, vbBinaryCompare) = 0 Then
                Set RegExConfigurado = objs(i)
                Exit Function
            End If
        End If
    Next i
    Set re = CreateObject("VBScript.RegExp")
    re.Pattern = padrao
    re.IgnoreCase = ignorarCaixa
    re.Global = True
    re.MultiLine = True
    n = n + 1
    ReDim Preserve padroes(1 To n): ReDim Preserve caixas(1 To n): ReDim Preserve objs(1 To n)
    padroes(n) = padrao: caixas(n) = ignorarCaixa: Set objs(n) = re
    Set RegExConfigurado = re
End Function

' Retorna todos os casamentos (coleção vazia se não houver nenhum)
Private Function Casamentos(ByVal texto As String, ByVal padrao As String) As Object
    Set Casamentos = RegExConfigurado(padrao).Execute(texto)
End Function

' Primeiro grupo do primeiro casamento (ou "" se não casar)
Private Function BuscarRegExSub(ByVal texto As String, ByVal padrao As String) As String
    Dim mc As Object
    Set mc = Casamentos(texto, padrao)
    If mc.Count = 0 Then Exit Function
    If mc(0).SubMatches.Count > 0 Then
        BuscarRegExSub = Trim$(mc(0).SubMatches(0))
    Else
        BuscarRegExSub = Trim$(mc(0).Value)
    End If
End Function

' Troca letras acentuadas pela letra simples (JOÃO -> JOAO, José -> Jose)
Private Function RemoverAcentos(ByVal s As String) As String
    Const COM_ACENTO As String = "ÀÁÂÃÄÅÇÈÉÊËÌÍÎÏÑÒÓÔÕÖÙÚÛÜÝàáâãäåçèéêëìíîïñòóôõöùúûüýÿ"
    Const SEM_ACENTO As String = "AAAAAACEEEEIIIINOOOOOUUUUYaaaaaaceeeeiiiinooooouuuuyy"
    Dim i As Long, pos As Long, c As String
    For i = 1 To Len(s)
        c = Mid$(s, i, 1)
        pos = InStr(1, COM_ACENTO, c, vbBinaryCompare)
        If pos > 0 Then c = Mid$(SEM_ACENTO, pos, 1)
        RemoverAcentos = RemoverAcentos & c
    Next i
End Function

Private Function SomenteDigitos(ByVal s As String) As String
    Dim i As Long, c As String
    For i = 1 To Len(s)
        c = Mid$(s, i, 1)
        If c Like "#" Then SomenteDigitos = SomenteDigitos & c
    Next i
End Function

Private Function LimparDigitosOCR(ByVal s As String) As String
    Dim i As Long, c As String, res As String
    For i = 1 To Len(s)
        c = Mid$(s, i, 1)
        Select Case c
            Case "O", "o", "Q": c = "0"
            Case "I", "l", "|": c = "1"
            Case "Z", "z": c = "2"
            Case "S", "s": c = "5"
            Case "G": c = "6"
            Case "B": c = "8"
        End Select
        If c Like "#" Then res = res & c
    Next i
    LimparDigitosOCR = res
End Function

Private Function CorrigirFormatoPlaca(ByVal p As String) As String
    Dim i As Long, c As String, res As String
    If Len(p) <> 7 Then CorrigirFormatoPlaca = p: Exit Function
    For i = 1 To 7
        c = Mid$(p, i, 1)
        If i <= 3 Then                       ' letras
            Select Case c
                Case "0": c = "O"
                Case "1": c = "I"
                Case "2": c = "Z"
                Case "5": c = "S"
                Case "8": c = "B"
            End Select
        ElseIf i = 4 Or i >= 6 Then          ' números (a 5ª posição pode ser letra no Mercosul)
            Select Case c
                Case "O", "Q", "D": c = "0"
                Case "I", "L": c = "1"
                Case "Z": c = "2"
                Case "S": c = "5"
                Case "T": c = "7"
                Case "B": c = "8"
            End Select
        End If
        res = res & c
    Next i
    CorrigirFormatoPlaca = res
End Function

Private Function ValidarPlacaPadrao(ByVal p As String) As Boolean
    ValidarPlacaPadrao = RegExConfigurado("^[A-Z]{3}[0-9][A-Z0-9][0-9]{2}$", False).Test(p)
End Function

Private Function ContarDigitos(ByVal s As String) As Long
    ContarDigitos = Len(SomenteDigitos(s))
End Function

Private Function CorRevisar() As Long
    CorRevisar = RGB(255, 235, 156)
End Function

' Remove apenas o amarelo colocado pela macro (preserva outras formatações)
Private Sub LimparDestaquesAnteriores(ByVal ws As Worksheet)
    Dim rng As Range, c As Range
    Set rng = Intersect(ws.UsedRange, ws.Range("A2:N" & ws.Rows.Count))
    If rng Is Nothing Then Exit Sub
    For Each c In rng.Cells
        If c.Interior.Color = CorRevisar() Then c.Interior.Pattern = xlNone
    Next c
End Sub

Private Sub RestaurarAmbiente(ByVal fso As Object, ByVal pastaTemp As String)
    On Error Resume Next
    If pastaTemp <> "" Then
        If fso.FolderExists(pastaTemp) Then fso.DeleteFolder pastaTemp, True
    End If
    Application.StatusBar = False
    Application.Cursor = xlDefault
    Application.ScreenUpdating = True
End Sub

Private Function LerTextoUTF8(ByVal caminho As String) As String
    On Error Resume Next
    With CreateObject("ADODB.Stream")
        .Type = 2
        .Charset = "utf-8"
        .Open
        .LoadFromFile caminho
        LerTextoUTF8 = .ReadText
        .Close
    End With
End Function

Private Sub SalvarTextoUTF8(ByVal caminho As String, ByVal texto As String)
    With CreateObject("ADODB.Stream")
        .Type = 2
        .Charset = "utf-8"
        .Open
        .WriteText texto
        .SaveToFile caminho, 2
        .Close
    End With
End Sub

' =====================================================================
'  SCRIPT POWERSHELL (OCR do Windows) - processa TODAS as fotos de uma vez
'  Gera <outDir>\1.txt, 2.txt ... na ordem da lista e, ao final, _fim.txt
'  (O script não usa aspas duplas, para não precisar escapar nada aqui.)
' =====================================================================
Private Function MontarScriptPowerShell() As String
    Dim s As String
    s = s & "param([string]$listPath, [string]$outDir, [int]$worker = 0, [int]$workers = 1)" & vbCrLf
    s = s & "$NL = [Environment]::NewLine" & vbCrLf
    s = s & "$env:OMP_THREAD_LIMIT = '1'" & vbCrLf
    s = s & "try {" & vbCrLf
    s = s & "Add-Type -AssemblyName System.Drawing" & vbCrLf
    s = s & "Add-Type -AssemblyName System.Runtime.WindowsRuntime" & vbCrLf
    s = s & "$asTaskGeneric = ([System.WindowsRuntimeSystemExtensions].GetMethods() | Where-Object { $_.Name -eq 'AsTask' -and $_.GetParameters().Count -eq 1 -and $_.GetParameters()[0].ParameterType.Name -eq 'IAsyncOperation`1' })[0]" & vbCrLf
    s = s & "Function Await($WinRtTask, $ResultType) {" & vbCrLf
    s = s & "    $netTask = $asTaskGeneric.MakeGenericMethod($ResultType).Invoke($null, @($WinRtTask))" & vbCrLf
    s = s & "    $netTask.Wait(-1) | Out-Null" & vbCrLf
    s = s & "    $netTask.Result" & vbCrLf
    s = s & "}" & vbCrLf
    s = s & "[Windows.Storage.StorageFile,Windows.Storage,ContentType=WindowsRuntime] | Out-Null" & vbCrLf
    s = s & "[Windows.Media.Ocr.OcrEngine,Windows.Foundation,ContentType=WindowsRuntime] | Out-Null" & vbCrLf
    s = s & "[Windows.Graphics.Imaging.BitmapDecoder,Windows.Foundation,ContentType=WindowsRuntime] | Out-Null" & vbCrLf
    s = s & "$engine = [Windows.Media.Ocr.OcrEngine]::TryCreateFromUserProfileLanguages()" & vbCrLf
    s = s & "$maxDim = [Math]::Min(2500, [int][Windows.Media.Ocr.OcrEngine]::MaxImageDimension)" & vbCrLf
    s = s & "if ($maxDim -le 0) { $maxDim = 2500 }" & vbCrLf
    s = s & "$fmtBmp = [System.Drawing.Imaging.ImageFormat]::Bmp" & vbCrLf
    s = s & "Function Build-ProcessedImage($srcPath, $rot, $mode, $destPath) {" & vbCrLf
    s = s & "    $img = [System.Drawing.Image]::FromFile($srcPath)" & vbCrLf
    s = s & "    if ($img.PropertyIdList -contains 274) {" & vbCrLf
    s = s & "        $v = $img.GetPropertyItem(274).Value; $o = [int]$v[0]; if ($o -eq 0) { $o = [int]$v[1] }" & vbCrLf
    s = s & "        if ($o -eq 3) { $img.RotateFlip([System.Drawing.RotateFlipType]::Rotate180FlipNone) }" & vbCrLf
    s = s & "        elseif ($o -eq 6) { $img.RotateFlip([System.Drawing.RotateFlipType]::Rotate90FlipNone) }" & vbCrLf
    s = s & "        elseif ($o -eq 8) { $img.RotateFlip([System.Drawing.RotateFlipType]::Rotate270FlipNone) }" & vbCrLf
    s = s & "    }" & vbCrLf
    s = s & "    if ($rot -eq 270) { $img.RotateFlip([System.Drawing.RotateFlipType]::Rotate270FlipNone) }" & vbCrLf
    s = s & "    elseif ($rot -eq 90) { $img.RotateFlip([System.Drawing.RotateFlipType]::Rotate90FlipNone) }" & vbCrLf
    s = s & "    elseif ($rot -eq 180) { $img.RotateFlip([System.Drawing.RotateFlipType]::Rotate180FlipNone) }" & vbCrLf
    s = s & "    $scale = $maxDim / [Math]::Max($img.Width, $img.Height)" & vbCrLf
    s = s & "    $newW = [int]($img.Width * $scale); $newH = [int]($img.Height * $scale)" & vbCrLf
    s = s & "    $bmp = New-Object System.Drawing.Bitmap($newW, $newH)" & vbCrLf
    s = s & "    $g = [System.Drawing.Graphics]::FromImage($bmp)" & vbCrLf
    s = s & "    $g.InterpolationMode = [System.Drawing.Drawing2D.InterpolationMode]::HighQualityBicubic" & vbCrLf
    s = s & "    $rect = New-Object System.Drawing.Rectangle(0, 0, $newW, $newH)" & vbCrLf
    s = s & "    if ($mode -eq 0) {" & vbCrLf
    s = s & "        $g.DrawImage($img, $rect)" & vbCrLf
    s = s & "    } else {" & vbCrLf
    s = s & "        $ia = New-Object System.Drawing.Imaging.ImageAttributes" & vbCrLf
    s = s & "        $cm = New-Object System.Drawing.Imaging.ColorMatrix" & vbCrLf
    s = s & "        $c = if ($mode -eq 1) { 1.85 } else { 2.65 }" & vbCrLf
    s = s & "        $b = if ($mode -eq 1) { -0.42 } else { -0.82 }" & vbCrLf
    s = s & "        $cm.Matrix00 = 0.30 * $c; $cm.Matrix01 = 0.30 * $c; $cm.Matrix02 = 0.30 * $c" & vbCrLf
    s = s & "        $cm.Matrix10 = 0.59 * $c; $cm.Matrix11 = 0.59 * $c; $cm.Matrix12 = 0.59 * $c" & vbCrLf
    s = s & "        $cm.Matrix20 = 0.11 * $c; $cm.Matrix21 = 0.11 * $c; $cm.Matrix22 = 0.11 * $c" & vbCrLf
    s = s & "        $cm.Matrix40 = $b; $cm.Matrix41 = $b; $cm.Matrix42 = $b" & vbCrLf
    s = s & "        $ia.SetColorMatrix($cm)" & vbCrLf
    s = s & "        $g.DrawImage($img, $rect, 0, 0, $img.Width, $img.Height, [System.Drawing.GraphicsUnit]::Pixel, $ia)" & vbCrLf
    s = s & "        $ia.Dispose()" & vbCrLf
    s = s & "    }" & vbCrLf
    s = s & "    $g.Dispose(); $img.Dispose()" & vbCrLf
    s = s & "    $bmp.Save($destPath, $fmtBmp)" & vbCrLf
    s = s & "    $bmp.Dispose()" & vbCrLf
    s = s & "}" & vbCrLf
    s = s & "Function Run-OcrEngine($path) {" & vbCrLf
    s = s & "    $file = Await ([Windows.Storage.StorageFile]::GetFileFromPathAsync($path)) ([Windows.Storage.StorageFile])" & vbCrLf
    s = s & "    $stream = Await ($file.OpenAsync([Windows.Storage.FileAccessMode]::Read)) ([Windows.Storage.Streams.IRandomAccessStream])" & vbCrLf
    s = s & "    $decoder = Await ([Windows.Graphics.Imaging.BitmapDecoder]::CreateAsync($stream)) ([Windows.Graphics.Imaging.BitmapDecoder])" & vbCrLf
    s = s & "    $bitmap = Await ($decoder.GetSoftwareBitmapAsync()) ([Windows.Graphics.Imaging.SoftwareBitmap])" & vbCrLf
    s = s & "    $result = Await ($engine.RecognizeAsync($bitmap)) ([Windows.Media.Ocr.OcrResult])" & vbCrLf
    s = s & "    $bitmap.Dispose(); $stream.Dispose()" & vbCrLf
    s = s & "    $script:lastResult = $result" & vbCrLf
    s = s & "    $words = New-Object System.Collections.ArrayList" & vbCrLf
    s = s & "    foreach ($line in $result.Lines) { foreach ($w in $line.Words) {" & vbCrLf
    s = s & "        [void]$words.Add([PSCustomObject]@{ Text = $w.Text; X = $w.BoundingRect.X; Y = $w.BoundingRect.Y; H = $w.BoundingRect.Height })" & vbCrLf
    s = s & "    } }" & vbCrLf
    s = s & "    $outText = ''" & vbCrLf
    s = s & "    foreach ($mult in @(0.75, 1.45)) {" & vbCrLf
    s = s & "        $rows = New-Object System.Collections.ArrayList" & vbCrLf
    s = s & "        foreach ($w in ($words | Sort-Object Y)) {" & vbCrLf
    s = s & "            $placed = $false" & vbCrLf
    s = s & "            foreach ($r in $rows) {" & vbCrLf
    s = s & "                if ([Math]::Abs($w.Y - $r.Y) -le ([Math]::Max($r.H, $w.H) * $mult)) { [void]$r.Words.Add($w); $placed = $true; break }" & vbCrLf
    s = s & "            }" & vbCrLf
    s = s & "            if (-not $placed) { $lst = New-Object System.Collections.ArrayList; [void]$lst.Add($w); [void]$rows.Add([PSCustomObject]@{ Y = $w.Y; H = $w.H; Words = $lst }) }" & vbCrLf
    s = s & "        }" & vbCrLf
    s = s & "        $sp = foreach ($r in ($rows | Sort-Object Y)) { (($r.Words | Sort-Object X) | ForEach-Object { $_.Text }) -join ' ' }" & vbCrLf
    s = s & "        $outText += ($sp -join $NL) + $NL" & vbCrLf
    s = s & "    }" & vbCrLf
    s = s & "    $raw = $result.Lines | ForEach-Object { $_.Text }" & vbCrLf
    s = s & "    return $outText + $NL + '===RAW===' + $NL + ($raw -join $NL)" & vbCrLf
    s = s & "}" & vbCrLf
    s = s & "$tess = Join-Path $env:ProgramFiles 'Tesseract-OCR\tesseract.exe'" & vbCrLf
    s = s & "$temTess = Test-Path -LiteralPath $tess" & vbCrLf
    s = s & "$Q = [string][char]34" & vbCrLf
    s = s & "Function Save-MtrCrop($src, $cx, $cy, $w, $h, $ang, $sc, $k, $b, $thr, $dest) {" & vbCrLf
    s = s & "    $pad = 0" & vbCrLf
    s = s & "    $W = [int]($w * $sc); $H = [int]($h * $sc)" & vbCrLf
    s = s & "    $tmp = New-Object System.Drawing.Bitmap($W, $H)" & vbCrLf
    s = s & "    $g = [System.Drawing.Graphics]::FromImage($tmp); $g.Clear([System.Drawing.Color]::White)" & vbCrLf
    s = s & "    $g.InterpolationMode = [System.Drawing.Drawing2D.InterpolationMode]::HighQualityBicubic" & vbCrLf
    s = s & "    $rr = [Math]::Sqrt($W * $W + $H * $H) / (2 * $sc) + 16" & vbCrLf
    s = s & "    $sx = [Math]::Max(0, [int][Math]::Floor($cx - $rr)); $sy = [Math]::Max(0, [int][Math]::Floor($cy - $rr))" & vbCrLf
    s = s & "    $ex = [Math]::Min($src.Width, [int][Math]::Ceiling($cx + $rr)); $ey = [Math]::Min($src.Height, [int][Math]::Ceiling($cy + $rr))" & vbCrLf
    s = s & "    if ((($ex - $sx) -lt 2) -or (($ey - $sy) -lt 2)) { $sx = 0; $sy = 0; $ex = $src.Width; $ey = $src.Height }" & vbCrLf
    s = s & "    $piece = $src.Clone((New-Object System.Drawing.Rectangle($sx, $sy, ($ex - $sx), ($ey - $sy))), $src.PixelFormat)" & vbCrLf
    s = s & "    $g.TranslateTransform($W / 2, $H / 2); $g.ScaleTransform($sc, $sc); $g.RotateTransform(-$ang); $g.TranslateTransform((-$cx + $sx), (-$cy + $sy))" & vbCrLf
    s = s & "    $g.DrawImage($piece, 0, 0, $piece.Width, $piece.Height); $g.Dispose(); $piece.Dispose()" & vbCrLf
    s = s & "    $bmp = New-Object System.Drawing.Bitmap(($W + 2 * $pad), ($H + 2 * $pad))" & vbCrLf
    s = s & "    $g = [System.Drawing.Graphics]::FromImage($bmp); $g.Clear([System.Drawing.Color]::White)" & vbCrLf
    s = s & "    $ia = New-Object System.Drawing.Imaging.ImageAttributes" & vbCrLf
    s = s & "    $cm = New-Object System.Drawing.Imaging.ColorMatrix" & vbCrLf
    s = s & "    $cm.Matrix00 = 0.30 * $k; $cm.Matrix01 = 0.30 * $k; $cm.Matrix02 = 0.30 * $k" & vbCrLf
    s = s & "    $cm.Matrix10 = 0.59 * $k; $cm.Matrix11 = 0.59 * $k; $cm.Matrix12 = 0.59 * $k" & vbCrLf
    s = s & "    $cm.Matrix20 = 0.11 * $k; $cm.Matrix21 = 0.11 * $k; $cm.Matrix22 = 0.11 * $k" & vbCrLf
    s = s & "    $cm.Matrix40 = $b; $cm.Matrix41 = $b; $cm.Matrix42 = $b" & vbCrLf
    s = s & "    $ia.SetColorMatrix($cm)" & vbCrLf
    s = s & "    if ($thr -gt 0) { $ia.SetThreshold($thr) }" & vbCrLf
    s = s & "    $g.DrawImage($tmp, (New-Object System.Drawing.Rectangle($pad, $pad, $W, $H)), 0, 0, $W, $H, [System.Drawing.GraphicsUnit]::Pixel, $ia)" & vbCrLf
    s = s & "    $ia.Dispose(); $g.Dispose(); $tmp.Dispose()" & vbCrLf
    s = s & "    $bmp.Save($dest, $fmtBmp); $bmp.Dispose()" & vbCrLf
    s = s & "}" & vbCrLf
    s = s & "# Rapidez: cada recorte vira um processo do Tesseract, todos rodando ao mesmo tempo" & vbCrLf
    s = s & "Function Start-Tess($img, $outBase) {" & vbCrLf
    s = s & "    $psi = New-Object System.Diagnostics.ProcessStartInfo" & vbCrLf
    s = s & "    $psi.FileName = $tess" & vbCrLf
    s = s & "    $psi.Arguments = $Q + $img + $Q + ' ' + $Q + $outBase + $Q + ' --psm 7 -l eng -c tessedit_char_whitelist=0123456789MTR: quiet'" & vbCrLf
    s = s & "    $psi.UseShellExecute = $false; $psi.CreateNoWindow = $true" & vbCrLf
    s = s & "    return [System.Diagnostics.Process]::Start($psi)" & vbCrLf
    s = s & "}" & vbCrLf
    s = s & "Function Wait-Tess($jobs, $rotulo) {" & vbCrLf
    s = s & "    $saida = New-Object System.Collections.ArrayList" & vbCrLf
    s = s & "    foreach ($jb in $jobs) {" & vbCrLf
    s = s & "        [void]$jb.P.WaitForExit(60000)" & vbCrLf
    s = s & "        $txt = ''" & vbCrLf
    s = s & "        if (Test-Path -LiteralPath ($jb.O + '.txt')) { $txt = (Get-Content -LiteralPath ($jb.O + '.txt') -Raw) }" & vbCrLf
    s = s & "        $mm = [regex]::Match(([string]$txt -replace '\s', ''), '2[5-7]\d{8}')" & vbCrLf
    s = s & "        if ($mm.Success) { [void]$saida.Add($rotulo + $mm.Value) }" & vbCrLf
    s = s & "    }" & vbCrLf
    s = s & "    return ,$saida" & vbCrLf
    s = s & "}" & vbCrLf
    s = s & "# Parte 1: localiza a linha do MTR pelo resultado do OCR do Windows (já feito na" & vbCrLf
    s = s & "# melhor rotação, sem ler a foto de novo) e dispara os Tesseract do recorte justo" & vbCrLf
    s = s & "Function Start-MtrTesseract($basePath, $res, $workDir, $tag) {" & vbCrLf
    s = s & "    if (-not $temTess) { return $null }" & vbCrLf
    s = s & "    $mtr = $null; $dep = $null; $tec = $null" & vbCrLf
    s = s & "    foreach ($ln in $res.Lines) {" & vbCrLf
    s = s & "        $ws = @($ln.Words | ForEach-Object { $_.BoundingRect })" & vbCrLf
    s = s & "        if ($ws.Count -eq 0) { continue }" & vbCrLf
    s = s & "        if (($mtr -eq $null) -and ($ln.Text -match '^\W*M\W?T\W?R')) { $mtr = $ws }" & vbCrLf
    s = s & "        if (($dep -eq $null) -and ($ln.Text -match 'Dep[o0a]s')) { $dep = $ws }" & vbCrLf
    s = s & "        if (($tec -eq $null) -and ($ln.Text -match 'TECN')) { $tec = $ws }" & vbCrLf
    s = s & "    }" & vbCrLf
    s = s & "    $ref = if ($tec -ne $null) { $tec } elseif ($dep -ne $null) { $dep } else { $mtr }" & vbCrLf
    s = s & "    if ($ref -eq $null) { return $null }" & vbCrLf
    s = s & "    $ang = 0" & vbCrLf
    s = s & "    if ($ref.Count -ge 2) {" & vbCrLf
    s = s & "        $a = $ref[0]; $z = $ref[$ref.Count - 1]" & vbCrLf
    s = s & "        $ang = [Math]::Atan2(($z.Y + $z.Height) - ($a.Y + $a.Height), ($z.X + $z.Width) - $a.X) * 180 / [Math]::PI" & vbCrLf
    s = s & "        if ([Math]::Abs($ang) -gt 8) { $ang = 0 }" & vbCrLf
    s = s & "    }" & vbCrLf
    s = s & "    if (($dep -ne $null) -and ($tec -ne $null) -and ($tec[0].Y -gt $dep[0].Y)) {" & vbCrLf
    s = s & "        $hL = $dep[0].Height; $cy = (($dep[0].Y + $dep[0].Height) + $tec[0].Y) / 2; $x0 = ($dep[0].X + $tec[0].X) / 2" & vbCrLf
    s = s & "    } elseif ($mtr -ne $null) {" & vbCrLf
    s = s & "        $hL = $mtr[0].Height; $cy = $mtr[0].Y + $mtr[0].Height / 2; $x0 = $mtr[0].X" & vbCrLf
    s = s & "    } else { return $null }" & vbCrLf
    s = s & "    $w = 13 * $hL; $h = 2.2 * $hL" & vbCrLf
    s = s & "    $cx = $x0 - 0.5 * $hL + $w / 2" & vbCrLf
    s = s & "    $cy = $cy + [Math]::Tan($ang * [Math]::PI / 180) * ($cx - $x0)" & vbCrLf
    s = s & "    $jw = $null" & vbCrLf
    s = s & "    foreach ($ln in $res.Lines) {" & vbCrLf
    s = s & "        $wl = @($ln.Words)" & vbCrLf
    s = s & "        for ($i = 0; $i -lt $wl.Count; $i++) {" & vbCrLf
    s = s & "            if ($wl[$i].Text -match '^\W*M\W?T\W?R') {" & vbCrLf
    s = s & "                $r0 = $wl[$i].BoundingRect; $x1 = $r0.X + $r0.Width; $j = $i; $okNum = $false" & vbCrLf
    s = s & "                while ($j -lt $wl.Count -and $j -le $i + 3) {" & vbCrLf
    s = s & "                    $rj = $wl[$j].BoundingRect" & vbCrLf
    s = s & "                    if (($rj.X - $x1) -gt (2 * $r0.Height)) { break }" & vbCrLf
    s = s & "                    $x1 = $rj.X + $rj.Width" & vbCrLf
    s = s & "                    if (($wl[$j].Text -replace '\D', '').Length -ge 8) { $okNum = $true; break }" & vbCrLf
    s = s & "                    $j++" & vbCrLf
    s = s & "                }" & vbCrLf
    s = s & "                if ($okNum) { $jw = @($r0.X, $r0.Y, $x1, $r0.Height) }" & vbCrLf
    s = s & "                break" & vbCrLf
    s = s & "            }" & vbCrLf
    s = s & "        }" & vbCrLf
    s = s & "        if ($jw -ne $null) { break }" & vbCrLf
    s = s & "    }" & vbCrLf
    s = s & "    if ($jw -eq $null) {" & vbCrLf
    s = s & "        foreach ($ln in $res.Lines) { foreach ($wd in $ln.Words) {" & vbCrLf
    s = s & "            if (($jw -eq $null) -and ($wd.Text -match '^\W*2[5-7][0-9Il|]{8}\W*$')) { $r0 = $wd.BoundingRect; $jw = @(($r0.X - 0.3 * $r0.Height), $r0.Y, ($r0.X + $r0.Width), $r0.Height) }" & vbCrLf
    s = s & "        } }" & vbCrLf
    s = s & "    }" & vbCrLf
    s = s & "    $jobs = New-Object System.Collections.ArrayList" & vbCrLf
    s = s & "    if ($jw -ne $null) {" & vbCrLf
    s = s & "        $src = [System.Drawing.Bitmap]::FromFile($basePath)" & vbCrLf
    s = s & "        $jcx = ($jw[0] + $jw[2]) / 2; $jcy = $jw[1] + $jw[3] / 2" & vbCrLf
    s = s & "        $jLarg = ($jw[2] - $jw[0]) + 2 * $jw[3]; $jAlt = 2.2 * $jw[3]" & vbCrLf
    s = s & "        $n = 0" & vbCrLf
    s = s & "        foreach ($sc in @(2, 3, 4)) { foreach ($kk in @(1, 1.6)) {" & vbCrLf
    s = s & "            $n++; $bb = 0; if ($kk -gt 1) { $bb = -0.35 }" & vbCrLf
    s = s & "            $crop = Join-Path $workDir ($tag + '_j' + $n + '.bmp')" & vbCrLf
    s = s & "            Save-MtrCrop $src $jcx $jcy $jLarg $jAlt $ang $sc $kk $bb 0 $crop" & vbCrLf
    s = s & "            $ob = Join-Path $workDir ($tag + '_j' + $n)" & vbCrLf
    s = s & "            [void]$jobs.Add([PSCustomObject]@{ P = (Start-Tess $crop $ob); O = $ob })" & vbCrLf
    s = s & "        } }" & vbCrLf
    s = s & "        $src.Dispose()" & vbCrLf
    s = s & "    }" & vbCrLf
    s = s & "    return [PSCustomObject]@{ Jobs = $jobs; Base = $basePath; Dir = $workDir; Tag = $tag; Cx = $cx; Cy = $cy; W = $w; H = $h; Ang = $ang }" & vbCrLf
    s = s & "}" & vbCrLf
    s = s & "# Parte 2: recolhe as leituras; só se o recorte justo não leu nada, usa o" & vbCrLf
    s = s & "# recorte antigo (faixa entre Deposito e TECNO) como reserva" & vbCrLf
    s = s & "Function Finish-MtrTesseract($st) {" & vbCrLf
    s = s & "    if ($st -eq $null) { return '' }" & vbCrLf
    s = s & "    $saida = New-Object System.Collections.ArrayList" & vbCrLf
    s = s & "    if ($st.Jobs.Count -gt 0) { $saida = Wait-Tess $st.Jobs 'MTR_TESS2: ' }" & vbCrLf
    s = s & "    if ($saida.Count -eq 0) {" & vbCrLf
    s = s & "        $src = [System.Drawing.Bitmap]::FromFile($st.Base)" & vbCrLf
    s = s & "        $cx = $st.Cx; $cy = $st.Cy; $w = $st.W; $h = $st.H; $ang = $st.Ang" & vbCrLf
    s = s & "        # Estica o contraste: papel (percentil 60) -> branco, tinta (percentil 2) -> preto" & vbCrLf
    s = s & "        $probe = Join-Path $st.Dir ($st.Tag + '_probe.bmp')" & vbCrLf
    s = s & "        Save-MtrCrop $src $cx $cy $w $h $ang 1 1 0 0 $probe" & vbCrLf
    s = s & "        $pb = [System.Drawing.Bitmap]::FromFile($probe)" & vbCrLf
    s = s & "        $hist = New-Object int[] 256; $tot = 0" & vbCrLf
    s = s & "        for ($yy = 0; $yy -lt $pb.Height; $yy += 2) { for ($xx = 0; $xx -lt $pb.Width; $xx += 2) {" & vbCrLf
    s = s & "            $c = $pb.GetPixel($xx, $yy); $hist[[int](0.30 * $c.R + 0.59 * $c.G + 0.11 * $c.B)]++; $tot++ } }" & vbCrLf
    s = s & "        $pb.Dispose()" & vbCrLf
    s = s & "        $acc = 0; $lo = 0; $hi = 255" & vbCrLf
    s = s & "        for ($q = 0; $q -lt 256; $q++) { $acc += $hist[$q]; if ($acc -lt 0.02 * $tot) { $lo = $q }; if ($acc -lt 0.60 * $tot) { $hi = $q } }" & vbCrLf
    s = s & "        if ($hi -le $lo + 10) { $hi = $lo + 10 }" & vbCrLf
    s = s & "        $k = 255 / ($hi - $lo); $b = -$lo / ($hi - $lo)" & vbCrLf
    s = s & "        $jobs = New-Object System.Collections.ArrayList; $n = 0" & vbCrLf
    s = s & "        foreach ($sc in @(1, 1.4, 2)) { foreach ($thr in @(0, 0.43, 0.59)) {" & vbCrLf
    s = s & "            $n++" & vbCrLf
    s = s & "            $crop = Join-Path $st.Dir ($st.Tag + '_r' + $n + '.bmp')" & vbCrLf
    s = s & "            Save-MtrCrop $src $cx $cy $w $h $ang $sc $k $b $thr $crop" & vbCrLf
    s = s & "            $ob = Join-Path $st.Dir ($st.Tag + '_r' + $n)" & vbCrLf
    s = s & "            [void]$jobs.Add([PSCustomObject]@{ P = (Start-Tess $crop $ob); O = $ob })" & vbCrLf
    s = s & "        } }" & vbCrLf
    s = s & "        $src.Dispose()" & vbCrLf
    s = s & "        $saida = Wait-Tess $jobs 'MTR_TESS: '" & vbCrLf
    s = s & "    }" & vbCrLf
    s = s & "    return ($saida -join $NL)" & vbCrLf
    s = s & "}" & vbCrLf
    s = s & "# Motorista: quando o Windows não achou o rótulo Motorista (letra cinza e pequena)," & vbCrLf
    s = s & "# o Tesseract lê um recorte da linha logo abaixo do Peso Líquido" & vbCrLf
    s = s & "Function Start-MotTesseract($basePath, $res, $workDir, $tag) {" & vbCrLf
    s = s & "    if (-not $temTess) { return $null }" & vbCrLf
    s = s & "    foreach ($ln in $res.Lines) { if ($ln.Text -match 'M[o0]t[o0]r[i1lI]st') { return $null } }" & vbCrLf
    s = s & "    $liq = $null" & vbCrLf
    s = s & "    foreach ($ln in $res.Lines) { if (($liq -eq $null) -and ($ln.Text -match 'L\S?qu\S?d')) { $liq = @($ln.Words | ForEach-Object { $_.BoundingRect }) } }" & vbCrLf
    s = s & "    if (($liq -eq $null) -or ($liq.Count -eq 0)) { return $null }" & vbCrLf
    s = s & "    $a = $liq[0]; $z = $liq[$liq.Count - 1]; $hL = $a.Height" & vbCrLf
    s = s & "    $ang = 0" & vbCrLf
    s = s & "    if ($liq.Count -ge 2) {" & vbCrLf
    s = s & "        $ang = [Math]::Atan2(($z.Y + $z.Height) - ($a.Y + $a.Height), ($z.X + $z.Width) - $a.X) * 180 / [Math]::PI" & vbCrLf
    s = s & "        if ([Math]::Abs($ang) -gt 8) { $ang = 0 }" & vbCrLf
    s = s & "    }" & vbCrLf
    s = s & "    $x0 = $a.X - 1.2 * $hL; $x1 = [Math]::Max(($z.X + $z.Width + 0.5 * $hL), ($a.X + 13 * $hL))" & vbCrLf
    s = s & "    $cx = ($x0 + $x1) / 2" & vbCrLf
    s = s & "    $cy = $a.Y + 0.5 * $hL + 1.7 * $hL + [Math]::Tan($ang * [Math]::PI / 180) * ($cx - $a.X)" & vbCrLf
    s = s & "    $src = [System.Drawing.Bitmap]::FromFile($basePath)" & vbCrLf
    s = s & "    $jobs = New-Object System.Collections.ArrayList; $n = 0" & vbCrLf
    s = s & "    foreach ($sc in @(2, 3)) { foreach ($kk in @(1, 1.6)) {" & vbCrLf
    s = s & "        $n++; $bb = 0; if ($kk -gt 1) { $bb = -0.35 }" & vbCrLf
    s = s & "        $crop = Join-Path $workDir ($tag + '_m' + $n + '.bmp')" & vbCrLf
    s = s & "        Save-MtrCrop $src $cx $cy ($x1 - $x0) (1.7 * $hL) $ang $sc $kk $bb 0 $crop" & vbCrLf
    s = s & "        $ob = Join-Path $workDir ($tag + '_m' + $n)" & vbCrLf
    s = s & "        $psi = New-Object System.Diagnostics.ProcessStartInfo" & vbCrLf
    s = s & "        $psi.FileName = $tess" & vbCrLf
    s = s & "        $psi.Arguments = $Q + $crop + $Q + ' ' + $Q + $ob + $Q + ' --psm 7 -l eng quiet'" & vbCrLf
    s = s & "        $psi.UseShellExecute = $false; $psi.CreateNoWindow = $true" & vbCrLf
    s = s & "        [void]$jobs.Add([PSCustomObject]@{ P = [System.Diagnostics.Process]::Start($psi); O = $ob })" & vbCrLf
    s = s & "    } }" & vbCrLf
    s = s & "    $src.Dispose()" & vbCrLf
    s = s & "    return $jobs" & vbCrLf
    s = s & "}" & vbCrLf
    s = s & "Function Finish-MotTesseract($jobs) {" & vbCrLf
    s = s & "    if ($jobs -eq $null) { return '' }" & vbCrLf
    s = s & "    $saida = New-Object System.Collections.ArrayList" & vbCrLf
    s = s & "    foreach ($jb in $jobs) {" & vbCrLf
    s = s & "        [void]$jb.P.WaitForExit(60000)" & vbCrLf
    s = s & "        if (Test-Path -LiteralPath ($jb.O + '.txt')) {" & vbCrLf
    s = s & "            $txt = ((Get-Content -LiteralPath ($jb.O + '.txt') -Raw -Encoding UTF8) -replace '\s+', ' ').Trim()" & vbCrLf
    s = s & "            if ($txt -ne '') { [void]$saida.Add('MOT_TESS: ' + $txt) }" & vbCrLf
    s = s & "        }" & vbCrLf
    s = s & "    }" & vbCrLf
    s = s & "    return ($saida -join $NL)" & vbCrLf
    s = s & "}" & vbCrLf
    s = s & "Function Score-Text($t) {" & vbCrLf
    s = s & "    $s = 0" & vbCrLf
    s = s & "    foreach ($k in @('MTR','Placa','Motorista','Entrada','Tara','Bruto','Ticket','Contrato','Residuo')) { if ($t -match $k) { $s++ } }" & vbCrLf
    s = s & "    return $s" & vbCrLf
    s = s & "}" & vbCrLf
    s = s & "$lista = @(Get-Content -LiteralPath $listPath -Encoding UTF8)" & vbCrLf
    s = s & "$idx = 0" & vbCrLf
    s = s & "foreach ($imagePath in $lista) {" & vbCrLf
    s = s & "    if ([string]::IsNullOrWhiteSpace($imagePath)) { continue }" & vbCrLf
    s = s & "    $idx++" & vbCrLf
    s = s & "    # Com vários processos, cada um lê só a sua parte das fotos" & vbCrLf
    s = s & "    if ((($idx - 1) % $workers) -ne $worker) { continue }" & vbCrLf
    s = s & "    $outFile = Join-Path $outDir ([string]$idx + '.txt')" & vbCrLf
    s = s & "    $tag = '_f' + $idx" & vbCrLf
    s = s & "    try {" & vbCrLf
    s = s & "        if ($engine -eq $null) { throw 'Nenhum idioma de OCR instalado no Windows.' }" & vbCrLf
    s = s & "        $bestRot = 0; $bestScore = -1; $combined = ''; $bestImg = $null; $bestRes = $null" & vbCrLf
    s = s & "        foreach ($rot in @(0, 90, 270, 180)) {" & vbCrLf
    s = s & "            $img = Join-Path $outDir ($tag + '_rot' + $rot + '.bmp')" & vbCrLf
    s = s & "            Build-ProcessedImage $imagePath $rot 0 $img" & vbCrLf
    s = s & "            $t = Run-OcrEngine $img" & vbCrLf
    s = s & "            $sc = Score-Text $t" & vbCrLf
    s = s & "            if ($sc -gt $bestScore) { $bestScore = $sc; $bestRot = $rot; $combined = $t; $bestImg = $img; $bestRes = $script:lastResult }" & vbCrLf
    s = s & "            if ($sc -ge 7) { break }" & vbCrLf
    s = s & "        }" & vbCrLf
    s = s & "        # Os Tesseract do MTR rodam enquanto o Windows lê as versões com contraste" & vbCrLf
    s = s & "        $st = $null" & vbCrLf
    s = s & "        try { $st = Start-MtrTesseract $bestImg $bestRes $outDir $tag } catch { $st = $null }" & vbCrLf
    s = s & "        $mot = $null" & vbCrLf
    s = s & "        try { $mot = Start-MotTesseract $bestImg $bestRes $outDir $tag } catch { $mot = $null }" & vbCrLf
    s = s & "        $tempImg = Join-Path $outDir ($tag + '_proc.bmp')" & vbCrLf
    s = s & "        Build-ProcessedImage $imagePath $bestRot 1 $tempImg" & vbCrLf
    s = s & "        $combined += $NL + '===CONTRASTE1===' + $NL + (Run-OcrEngine $tempImg)" & vbCrLf
    s = s & "        Build-ProcessedImage $imagePath $bestRot 2 $tempImg" & vbCrLf
    s = s & "        $combined += $NL + '===CONTRASTE2===' + $NL + (Run-OcrEngine $tempImg)" & vbCrLf
    s = s & "        $mtrTxt = ''" & vbCrLf
    s = s & "        try { $mtrTxt = Finish-MtrTesseract $st } catch { }" & vbCrLf
    s = s & "        $combined += $NL + '===MTR_TESS===' + $NL + $mtrTxt" & vbCrLf
    s = s & "        $motTxt = ''" & vbCrLf
    s = s & "        try { $motTxt = Finish-MotTesseract $mot } catch { }" & vbCrLf
    s = s & "        if ($motTxt -ne '') { $combined += $NL + '===MOT_TESS===' + $NL + $motTxt }" & vbCrLf
    s = s & "        $combined | Out-File -LiteralPath $outFile -Encoding utf8" & vbCrLf
    s = s & "    } catch {" & vbCrLf
    s = s & "        ('ERRO_OCR: ' + $_.Exception.Message) | Out-File -LiteralPath $outFile -Encoding utf8" & vbCrLf
    s = s & "    }" & vbCrLf
    s = s & "    Get-ChildItem -LiteralPath $outDir -Filter ($tag + '_*') -ErrorAction SilentlyContinue | Remove-Item -Force -ErrorAction SilentlyContinue" & vbCrLf
    s = s & "}" & vbCrLf
    s = s & "} finally {" & vbCrLf
    s = s & "    'ok' | Out-File -LiteralPath (Join-Path $outDir ('_fim' + $worker + '.txt')) -Encoding utf8" & vbCrLf
    s = s & "}" & vbCrLf
    s = s & "" & vbCrLf
    s = s & "" & vbCrLf
    s = s & "" & vbCrLf
    MontarScriptPowerShell = s
End Function
