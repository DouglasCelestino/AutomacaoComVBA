Option Explicit

'==============================================================================
'  Classe:    clsConversorExcelTxt
'  Projeto:   Conversor TXT Posicional <-> Excel
'  Etapa 5:   Exportacao da aba Dados para TXT posicional
'
'  Responsabilidade unica: ler a aba Dados, comparar suas colunas com os
'  campos do layout e gerar um arquivo TXT posicional com tamanho fixo
'  por campo.
'
'  Esta classe NAO usa Logger, NAO usa UserForm, NAO faz Preview.
'  Avisos vao para o Immediate (Ctrl+G no VBE):
'   - campo do layout nao encontrado na aba Dados
'   - coluna duplicada no cabecalho
'   - valor que excede o tamanho do campo (e truncado)
'
'  Como usar:
'      Dim conv As clsConversorExcelTxt
'      Set conv = New clsConversorExcelTxt
'      conv.Executar caminhoArquivo, layout
'==============================================================================


'------------------------------------------------------------------------------
'  Constantes
'------------------------------------------------------------------------------
Private Const ABA_DADOS As String = "Dados"

Private Const ERR_ARG_INVALIDO        As Long = vbObjectError + 3001
Private Const ERR_ABA_NAO_ENCONTRADA  As Long = vbObjectError + 3002
Private Const ERR_SEM_REGISTROS       As Long = vbObjectError + 3003


'==============================================================================
'  METODO PUBLICO PRINCIPAL
'==============================================================================

' Executa a exportacao completa: le a aba Dados, gera as linhas posicionais,
' grava o arquivo e mostra MsgBox com o resumo final.
Public Sub Executar(ByVal caminhoArquivo As String, ByVal layout As clsLayout)
    Dim ws         As Worksheet
    Dim mapaCols   As Collection
    Dim ultLinha   As Long
    Dim numLinha   As Long
    Dim linhaTxt   As String
    Dim numFile    As Integer
    Dim exportadas As Long
    Dim avisos     As Long

    ValidarArgumentos caminhoArquivo, layout

    ' 1. Acessa a aba Dados
    Set ws = ObterAbaDados()

    ' 2. Mapeia o cabecalho (NomeCampo -> coluna)
    Set mapaCols = MapearColunas(ws)

    ' 3. Avisa quais campos do layout nao foram encontrados na aba
    VerificarMapeamento layout, mapaCols

    ' 4. Localiza a ultima linha de dados (com base na coluna A)
    ultLinha = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row

    If ultLinha < 2 Then
        Err.Raise ERR_SEM_REGISTROS, "clsConversorExcelTxt.Executar", _
                  "A aba '" & ABA_DADOS & "' nao possui registros para exportar " & _
                  "(somente o cabecalho)."
    End If

    ' 5. Abre o arquivo de saida e grava linha por linha
    numFile = FreeFile
    Open caminhoArquivo For Output As #numFile

    exportadas = 0
    avisos = 0

    For numLinha = 2 To ultLinha
        linhaTxt = GerarLinha(ws, numLinha, layout, mapaCols, avisos)
        Print #numFile, linhaTxt
        exportadas = exportadas + 1
    Next numLinha

    Close #numFile

    ' 6. Resumo
    MsgBox "Exportacao concluida!" & vbCrLf & vbCrLf & _
           "Arquivo: " & caminhoArquivo & vbCrLf & _
           "Layout:  " & layout.LayoutID & " - " & layout.NomeLayout & vbCrLf & _
           "Linhas exportadas: " & exportadas & vbCrLf & _
           "Avisos: " & avisos, _
           vbInformation, "Exportacao Excel -> TXT"
End Sub


'==============================================================================
'  GERACAO DA LINHA E FORMATACAO POR TIPO
'==============================================================================

' Monta UMA linha do TXT a partir de uma linha da aba Dados.
Private Function GerarLinha(ByVal ws As Worksheet, _
                            ByVal numLinha As Long, _
                            ByVal layout As clsLayout, _
                            ByVal mapaCols As Collection, _
                            ByRef avisos As Long) As String
    Dim sb     As String
    Dim i      As Long
    Dim campo  As clsCampoLayout
    Dim coluna As Long
    Dim valor  As Variant

    For i = 1 To layout.QuantidadeDeCampos
        Set campo = layout.ObterCampoPorIndice(i)
        coluna = ObterColuna(mapaCols, campo.NomeCampo)

        If coluna = 0 Then
            valor = Empty                  ' campo faltante na aba: vai virar tudo de preenchimento
        Else
            valor = ws.Cells(numLinha, coluna).Value
        End If

        sb = sb & FormatarCampo(valor, campo, numLinha, avisos)
    Next i

    GerarLinha = sb
End Function

' Formata UM valor segundo as regras do campo. Cuida de:
'   - converter o valor cru segundo o Tipo (TEXTO/NUMERO/DECIMAL/DATA)
'   - avisar quando excede campo.Tamanho
'   - alinhar e preencher ate atingir exatamente campo.Tamanho
Private Function FormatarCampo(ByVal valor As Variant, _
                               ByVal campo As clsCampoLayout, _
                               ByVal numLinha As Long, _
                               ByRef avisos As Long) As String
    Dim raw     As String
    Dim charPad As String

    raw = ConverterValor(valor, campo)
    charPad = CharPreenchimento(campo.Preenchimento)

    If Len(raw) > campo.Tamanho Then
        Debug.Print "[clsConversorExcelTxt] Linha " & numLinha & _
                    " campo '" & campo.NomeCampo & "': valor '" & raw & "' (" & _
                    Len(raw) & " chars) excede tamanho " & campo.Tamanho & ". Truncado."
        avisos = avisos + 1
    End If

    FormatarCampo = Alinhar(raw, campo.Tamanho, campo.Alinhamento, charPad)
End Function

' Converte o valor da celula em string crua (sem padding), conforme o tipo.
Private Function ConverterValor(ByVal valor As Variant, ByVal campo As clsCampoLayout) As String
    Dim casas        As Long
    Dim multiplicado As Double

    ' Vazio: deixamos como string vazia. O Alinhar fara o padding completo
    ' com o caractere de preenchimento (espacos, zeros, etc.).
    If IsEmpty(valor) Or IsNull(valor) Then
        ConverterValor = ""
        Exit Function
    End If
    If VarType(valor) = vbString Then
        If Len(CStr(valor)) = 0 Then
            ConverterValor = ""
            Exit Function
        End If
    End If

    Select Case campo.Tipo

        Case "TEXTO"
            ConverterValor = CStr(valor)

        Case "NUMERO"
            If IsNumeric(valor) Then
                ' Parte inteira; usamos Format para evitar overflow do CLng.
                ConverterValor = Format$(Int(CDbl(valor)), "0")
            Else
                ConverterValor = CStr(valor)
            End If

        Case "DECIMAL"
            casas = CLng(Val(campo.Formato))
            If IsNumeric(valor) Then
                multiplicado = CDbl(valor) * (10 ^ casas)
                ' Round corrige flutuacao tipica (ex: 12,13 * 100 = 1212.999...)
                ConverterValor = Format$(Round(multiplicado, 0), "0")
            Else
                ConverterValor = CStr(valor)
            End If

        Case "DATA"
            ConverterValor = ConverterDataParaTexto(valor, campo.Formato)

        Case Else
            ' Tipo desconhecido: nao explode, devolve texto cru.
            ConverterValor = CStr(valor)

    End Select
End Function

' Converte um valor de data para texto segundo o formato do layout.
Private Function ConverterDataParaTexto(ByVal valor As Variant, ByVal formato As String) As String
    Dim fmt As String
    Dim d   As Date

    fmt = LCase$(Trim$(formato))

    If IsDate(valor) Then
        d = CDate(valor)
        Select Case fmt
            Case "yyyymmdd"
                ConverterDataParaTexto = Format$(d, "yyyymmdd")
            Case "ddmmyyyy"
                ConverterDataParaTexto = Format$(d, "ddmmyyyy")
            Case "yyyy-mm-dd"
                ConverterDataParaTexto = Format$(d, "yyyy-mm-dd")
            Case Else
                ' Tenta usar o formato cru como mascara do Format
                ConverterDataParaTexto = Format$(d, fmt)
        End Select
    Else
        ConverterDataParaTexto = CStr(valor)
    End If
End Function


'==============================================================================
'  ALINHAMENTO E PREENCHIMENTO
'==============================================================================

' Devolve o caractere de preenchimento conforme o codigo cadastrado.
'   ESPACO -> " "
'   ZERO   -> "0"
'   outros -> primeiro caractere do valor (ex: "*" -> "*")
Private Function CharPreenchimento(ByVal preenchimento As String) As String
    Select Case preenchimento
        Case "ESPACO"
            CharPreenchimento = " "
        Case "ZERO"
            CharPreenchimento = "0"
        Case Else
            If Len(preenchimento) > 0 Then
                CharPreenchimento = Left$(preenchimento, 1)
            Else
                CharPreenchimento = " "
            End If
    End Select
End Function

' Alinha e preenche o valor para que ocupe exatamente "tamanho" caracteres.
' Quando o valor excede, trunca preservando o lado mais relevante segundo
' o alinhamento (DIREITA mantem o final, ESQUERDA mantem o inicio).
Private Function Alinhar(ByVal valor As String, _
                         ByVal tamanho As Long, _
                         ByVal alinhamento As String, _
                         ByVal charPad As String) As String
    Dim atual As Long
    atual = Len(valor)

    If atual = tamanho Then
        Alinhar = valor
    ElseIf atual > tamanho Then
        ' Truncamento. O caller ja emitiu o aviso.
        If alinhamento = "DIREITA" Then
            Alinhar = Right$(valor, tamanho)
        Else
            Alinhar = Left$(valor, tamanho)
        End If
    Else
        ' Padding ate atingir o tamanho.
        If alinhamento = "DIREITA" Then
            Alinhar = String(tamanho - atual, charPad) & valor
        Else
            Alinhar = valor & String(tamanho - atual, charPad)
        End If
    End If
End Function


'==============================================================================
'  MAPEAMENTO DE COLUNAS DA ABA DADOS
'==============================================================================

' Le a linha 1 da aba Dados e devolve uma Collection com chave = NomeCampo
' (em maiusculas) e valor = numero da coluna.
Private Function MapearColunas(ByVal ws As Worksheet) As Collection
    Dim mapa As Collection
    Dim ult  As Long
    Dim col  As Long
    Dim nome As String

    Set mapa = New Collection
    ult = ws.Cells(1, ws.Columns.Count).End(xlToLeft).Column

    For col = 1 To ult
        nome = Trim$(CStr(ws.Cells(1, col).Value))
        If Len(nome) > 0 Then
            On Error Resume Next
            mapa.Add col, UCase$(nome)
            If Err.Number <> 0 Then
                Debug.Print "[clsConversorExcelTxt] AVISO: coluna '" & nome & _
                            "' aparece duplicada no cabecalho. Usando a primeira ocorrencia."
                Err.Clear
            End If
            On Error GoTo 0
        End If
    Next col

    Set MapearColunas = mapa
End Function

' Devolve o numero da coluna correspondente ao nome (case-insensitive).
' Retorna 0 se nao encontrar.
Private Function ObterColuna(ByVal mapa As Collection, ByVal nomeCampo As String) As Long
    Dim col As Long

    On Error Resume Next
    col = mapa(UCase$(Trim$(nomeCampo)))
    If Err.Number <> 0 Then col = 0
    Err.Clear
    On Error GoTo 0

    ObterColuna = col
End Function

' Avisa, uma unica vez, quais campos do layout nao foram encontrados na aba.
Private Sub VerificarMapeamento(ByVal layout As clsLayout, ByVal mapa As Collection)
    Dim i     As Long
    Dim campo As clsCampoLayout

    For i = 1 To layout.QuantidadeDeCampos
        Set campo = layout.ObterCampoPorIndice(i)
        If ObterColuna(mapa, campo.NomeCampo) = 0 Then
            Debug.Print "[clsConversorExcelTxt] AVISO: campo '" & campo.NomeCampo & _
                        "' do layout nao encontrado na aba '" & ABA_DADOS & _
                        "'. Sera preenchido com o caractere de preenchimento."
        End If
    Next i
End Sub


'==============================================================================
'  HELPERS DE VALIDACAO E ABA
'==============================================================================

Private Sub ValidarArgumentos(ByVal caminhoArquivo As String, ByVal layout As clsLayout)
    If layout Is Nothing Then
        Err.Raise ERR_ARG_INVALIDO, "clsConversorExcelTxt.Executar", _
                  "Layout nao pode ser Nothing."
    End If
    If layout.QuantidadeDeCampos = 0 Then
        Err.Raise ERR_ARG_INVALIDO, "clsConversorExcelTxt.Executar", _
                  "Layout '" & layout.LayoutID & "' nao possui campos cadastrados."
    End If
    If Len(Trim$(caminhoArquivo)) = 0 Then
        Err.Raise ERR_ARG_INVALIDO, "clsConversorExcelTxt.Executar", _
                  "Caminho do arquivo nao pode ser vazio."
    End If
End Sub

Private Function ObterAbaDados() As Worksheet
    Dim ws As Worksheet

    On Error Resume Next
    Set ws = ThisWorkbook.Worksheets(ABA_DADOS)
    On Error GoTo 0

    If ws Is Nothing Then
        Err.Raise ERR_ABA_NAO_ENCONTRADA, "clsConversorExcelTxt", _
                  "Aba '" & ABA_DADOS & "' nao encontrada. " & _
                  "Execute modSetup.ConfigurarPlanilhaInicial primeiro."
    End If

    Set ObterAbaDados = ws
End Function
