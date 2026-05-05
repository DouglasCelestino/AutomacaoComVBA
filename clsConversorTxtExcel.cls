Option Explicit

'==============================================================================
'  Classe:    clsConversorTxtExcel
'  Projeto:   Conversor TXT Posicional <-> Excel
'  Etapa 4:   Importacao de TXT posicional para a aba Dados
'
'  Responsabilidade unica: ler um arquivo TXT posicional, aplicar um
'  clsLayout sobre cada linha e gravar os dados extraidos na aba Dados.
'
'  Esta classe NAO usa Logger, NAO usa UserForm, NAO faz Preview.
'  Linhas com tamanho diferente do esperado sao avisadas via Debug.Print
'  e simplesmente puladas - a importacao nao trava.
'
'  Como usar:
'      Dim conv As clsConversorTxtExcel
'      Set conv = New clsConversorTxtExcel
'      conv.Executar caminhoArquivo, layout
'==============================================================================


'------------------------------------------------------------------------------
'  Constantes
'------------------------------------------------------------------------------
Private Const ABA_DADOS As String = "Dados"

Private Const ERR_ARG_INVALIDO        As Long = vbObjectError + 2001
Private Const ERR_ABA_NAO_ENCONTRADA  As Long = vbObjectError + 2002


'==============================================================================
'  METODO PUBLICO PRINCIPAL
'==============================================================================

' Executa a importacao completa: le o arquivo, aplica o layout, grava
' o resultado na aba Dados e mostra MsgBox com o resumo final.
Public Sub Executar(ByVal caminhoArquivo As String, ByVal layout As clsLayout)
    Dim ws              As Worksheet
    Dim linhasArquivo   As Collection
    Dim linha           As String
    Dim campo           As clsCampoLayout
    Dim numLinhaOrigem  As Long
    Dim numLinhaDestino As Long
    Dim importadas      As Long
    Dim ignoradas       As Long
    Dim i               As Long

    ValidarArgumentos caminhoArquivo, layout

    ' 1. Le todas as linhas em memoria
    Set linhasArquivo = LerArquivo(caminhoArquivo)

    ' 2. Prepara a aba Dados (limpa + cabecalho)
    Set ws = ObterAbaDados()
    LimparAbaDados ws
    EscreverCabecalho ws, layout

    ' 3. Processa linha a linha
    importadas = 0
    ignoradas = 0
    numLinhaDestino = 2     ' linha 1 = cabecalho

    For numLinhaOrigem = 1 To linhasArquivo.Count
        linha = linhasArquivo(numLinhaOrigem)

        If Len(linha) = 0 Then
            ' Linha em branco (tipico no fim de arquivo): ignora silenciosamente.
        ElseIf Len(linha) <> layout.TamanhoTotal Then
            Debug.Print "[clsConversorTxtExcel] Linha " & numLinhaOrigem & _
                        " ignorada: tamanho " & Len(linha) & _
                        " (esperado " & layout.TamanhoTotal & ")"
            ignoradas = ignoradas + 1
        Else
            For i = 1 To layout.QuantidadeDeCampos
                Set campo = layout.ObterCampoPorIndice(i)
                ws.Cells(numLinhaDestino, i).Value = ExtrairValor(linha, campo)
            Next i
            numLinhaDestino = numLinhaDestino + 1
            importadas = importadas + 1
        End If
    Next numLinhaOrigem

    ' 4. Formatacao final (datas, decimais, autofit)
    AplicarFormatacao ws, layout, importadas
    ws.Columns.AutoFit

    ' 5. Resumo para o usuario
    MsgBox "Importacao concluida!" & vbCrLf & vbCrLf & _
           "Arquivo: " & caminhoArquivo & vbCrLf & _
           "Layout:  " & layout.LayoutID & " - " & layout.NomeLayout & vbCrLf & _
           "Linhas importadas: " & importadas & vbCrLf & _
           "Linhas ignoradas:  " & ignoradas, _
           vbInformation, "Importacao TXT -> Excel"
End Sub


'==============================================================================
'  EXTRACAO DE VALORES
'==============================================================================

' Extrai o valor de UM campo a partir da linha do TXT, ja com o tipo
' apropriado para gravar na celula do Excel.
'
' Regras:
'   TEXTO   -> Trim do trecho cru
'   NUMERO  -> CDbl se numerico, senao texto
'   DECIMAL -> divide por 10^casas (Formato indica as casas; ex: "2")
'   DATA    -> conforme Formato (yyyymmdd, ddmmyyyy, ou CDate como fallback)
Private Function ExtrairValor(ByVal linha As String, ByVal campo As clsCampoLayout) As Variant
    Dim raw     As String
    Dim trimmed As String
    Dim casas   As Long

    raw = Mid$(linha, campo.Inicio, campo.Tamanho)
    trimmed = Trim$(raw)

    Select Case campo.Tipo

        Case "TEXTO"
            ExtrairValor = trimmed

        Case "NUMERO"
            If Len(trimmed) > 0 And IsNumeric(trimmed) Then
                ExtrairValor = CDbl(trimmed)
            Else
                ExtrairValor = trimmed
            End If

        Case "DECIMAL"
            casas = CLng(Val(campo.Formato))
            If Len(trimmed) > 0 And IsNumeric(trimmed) Then
                If casas > 0 Then
                    ExtrairValor = CDbl(trimmed) / (10 ^ casas)
                Else
                    ExtrairValor = CDbl(trimmed)
                End If
            Else
                ExtrairValor = trimmed
            End If

        Case "DATA"
            ExtrairValor = ConverterData(trimmed, campo.Formato)

        Case Else
            ' Tipo desconhecido: nao explode, devolve o texto cru.
            ExtrairValor = trimmed

    End Select
End Function

' Converte uma string para Date conforme o formato do layout.
'   - vazio ou "00000000" -> "" (data nula)
'   - se a conversao falhar, devolve a string crua para o usuario ver
Private Function ConverterData(ByVal raw As String, ByVal formato As String) As Variant
    Dim ano As Integer
    Dim mes As Integer
    Dim dia As Integer
    Dim fmt As String

    If Len(raw) = 0 Then
        ConverterData = ""
        Exit Function
    End If

    ' "00000000" e "vazio" tipico em arquivos posicionais
    If raw = String(Len(raw), "0") Then
        ConverterData = ""
        Exit Function
    End If

    fmt = LCase$(Trim$(formato))

    On Error GoTo Falha

    Select Case fmt
        Case "yyyymmdd"
            If Len(raw) <> 8 Then GoTo Falha
            ano = CInt(Mid$(raw, 1, 4))
            mes = CInt(Mid$(raw, 5, 2))
            dia = CInt(Mid$(raw, 7, 2))
            ConverterData = DateSerial(ano, mes, dia)

        Case "ddmmyyyy"
            If Len(raw) <> 8 Then GoTo Falha
            dia = CInt(Mid$(raw, 1, 2))
            mes = CInt(Mid$(raw, 3, 2))
            ano = CInt(Mid$(raw, 5, 4))
            ConverterData = DateSerial(ano, mes, dia)

        Case Else
            ConverterData = CDate(raw)    ' fallback liberal
    End Select
    Exit Function

Falha:
    ConverterData = raw
End Function


'==============================================================================
'  HELPERS DE I/O E ABA
'==============================================================================

Private Sub ValidarArgumentos(ByVal caminhoArquivo As String, ByVal layout As clsLayout)
    If layout Is Nothing Then
        Err.Raise ERR_ARG_INVALIDO, "clsConversorTxtExcel.Executar", _
                  "Layout nao pode ser Nothing."
    End If
    If layout.QuantidadeDeCampos = 0 Then
        Err.Raise ERR_ARG_INVALIDO, "clsConversorTxtExcel.Executar", _
                  "Layout '" & layout.LayoutID & "' nao possui campos cadastrados."
    End If
    If Len(Trim$(caminhoArquivo)) = 0 Then
        Err.Raise ERR_ARG_INVALIDO, "clsConversorTxtExcel.Executar", _
                  "Caminho do arquivo nao pode ser vazio."
    End If
    If Dir(caminhoArquivo) = "" Then
        Err.Raise ERR_ARG_INVALIDO, "clsConversorTxtExcel.Executar", _
                  "Arquivo nao encontrado: " & caminhoArquivo
    End If
End Sub

' Le todas as linhas do arquivo (uma por item da Collection).
' Arquivos posicionais raramente passam de algumas dezenas de milhares de
' linhas, entao carregar tudo em memoria nao e problema aqui.
Private Function LerArquivo(ByVal caminho As String) As Collection
    Dim numeroArquivo As Integer
    Dim linhaTexto    As String
    Dim resultado     As Collection

    Set resultado = New Collection
    numeroArquivo = FreeFile

    Open caminho For Input As #numeroArquivo
    Do While Not EOF(numeroArquivo)
        Line Input #numeroArquivo, linhaTexto
        resultado.Add linhaTexto
    Loop
    Close #numeroArquivo

    Set LerArquivo = resultado
End Function

' Retorna a aba Dados ou gera erro claro se nao existir.
Private Function ObterAbaDados() As Worksheet
    Dim ws As Worksheet

    On Error Resume Next
    Set ws = ThisWorkbook.Worksheets(ABA_DADOS)
    On Error GoTo 0

    If ws Is Nothing Then
        Err.Raise ERR_ABA_NAO_ENCONTRADA, "clsConversorTxtExcel", _
                  "Aba '" & ABA_DADOS & "' nao encontrada. " & _
                  "Execute modSetup.ConfigurarPlanilhaInicial primeiro."
    End If

    Set ObterAbaDados = ws
End Function

' Apaga conteudo e formatacao da aba Dados.
Private Sub LimparAbaDados(ByVal ws As Worksheet)
    ws.Cells.Clear
End Sub

' Escreve a linha 1 com os nomes dos campos, em negrito e fundo azul claro.
Private Sub EscreverCabecalho(ByVal ws As Worksheet, ByVal layout As clsLayout)
    Dim i     As Long
    Dim campo As clsCampoLayout
    Dim ult   As Long

    ult = layout.QuantidadeDeCampos

    For i = 1 To ult
        Set campo = layout.ObterCampoPorIndice(i)
        ws.Cells(1, i).Value = campo.NomeCampo
    Next i

    With ws.Range(ws.Cells(1, 1), ws.Cells(1, ult))
        .Font.Bold = True
        .Interior.Color = RGB(217, 226, 243)
    End With
End Sub

' Aplica formato visual nas colunas:
'   DATA    -> dd/mm/yyyy
'   DECIMAL -> #,##0.00 (numero de casas conforme campo.Formato)
Private Sub AplicarFormatacao(ByVal ws As Worksheet, _
                              ByVal layout As clsLayout, _
                              ByVal qtdLinhas As Long)
    Dim i      As Long
    Dim campo  As clsCampoLayout
    Dim coluna As Range
    Dim casas  As Long

    If qtdLinhas = 0 Then Exit Sub

    For i = 1 To layout.QuantidadeDeCampos
        Set campo = layout.ObterCampoPorIndice(i)
        Set coluna = ws.Range(ws.Cells(2, i), ws.Cells(qtdLinhas + 1, i))

        Select Case campo.Tipo
            Case "DATA"
                coluna.NumberFormat = "dd/mm/yyyy"
            Case "DECIMAL"
                casas = CLng(Val(campo.Formato))
                If casas > 0 Then
                    coluna.NumberFormat = "#,##0." & String(casas, "0")
                End If
        End Select
    Next i
End Sub
