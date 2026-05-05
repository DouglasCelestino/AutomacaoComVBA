Attribute VB_Name = "modSetup"
Option Explicit

'==============================================================================
'  Modulo:    modSetup
'  Projeto:   Conversor TXT Posicional <-> Excel
'  Etapa 1:   Estrutura inicial da planilha
'
'  Macro principal: ConfigurarPlanilhaInicial
'
'  O que esta macro faz:
'    1. Cria (se nao existirem) as abas: Instrucoes, Layouts, LayoutCampos,
'       Dados, Preview e Log.
'    2. Limpa e prepara os cabecalhos de cada aba.
'    3. Cadastra um layout de exemplo (CLI001 - Cadastro de Clientes).
'    4. Cadastra os campos do layout CLI001 na aba LayoutCampos.
'    5. Insere dados de exemplo na aba Dados.
'    6. Escreve um guia didatico na aba Instrucoes.
'    7. Aplica formatacao simples (negrito, autofit, congelar 1a linha,
'       cores leves nos cabecalhos).
'==============================================================================

' --- Nomes das abas (centralizados para evitar erros de digitacao) -----------
Private Const ABA_INSTRUCOES   As String = "Instrucoes"
Private Const ABA_LAYOUTS      As String = "Layouts"
Private Const ABA_LAYOUTCAMPOS As String = "LayoutCampos"
Private Const ABA_DADOS        As String = "Dados"
Private Const ABA_PREVIEW      As String = "Preview"
Private Const ABA_LOG          As String = "Log"


'==============================================================================
'  MACRO PRINCIPAL
'==============================================================================
Public Sub ConfigurarPlanilhaInicial()
    Dim wb       As Workbook
    Dim resposta As VbMsgBoxResult

    On Error GoTo TratarErro

    Set wb = ThisWorkbook

    resposta = MsgBox( _
        "Esta macro vai criar/recriar a estrutura das abas do projeto." & vbCrLf & _
        "Conteudos existentes nas abas controladas (Instrucoes, Layouts, " & _
        "LayoutCampos, Dados, Preview e Log) serao APAGADOS." & vbCrLf & vbCrLf & _
        "Deseja continuar?", _
        vbQuestion + vbYesNo, "Configurar Planilha Inicial")
    If resposta <> vbYes Then Exit Sub

    Application.ScreenUpdating = False
    Application.DisplayAlerts = False

    ' Configura cada aba (criando se preciso)
    ConfigurarAbaInstrucoes   ObterOuCriarAba(wb, ABA_INSTRUCOES)
    ConfigurarAbaLayouts      ObterOuCriarAba(wb, ABA_LAYOUTS)
    ConfigurarAbaLayoutCampos ObterOuCriarAba(wb, ABA_LAYOUTCAMPOS)
    ConfigurarAbaDados        ObterOuCriarAba(wb, ABA_DADOS)
    ConfigurarAbaPreview      ObterOuCriarAba(wb, ABA_PREVIEW)
    ConfigurarAbaLog          ObterOuCriarAba(wb, ABA_LOG)

    ' Coloca as abas em uma ordem util para o usuario
    OrdenarAbas wb

    ' Volta para a aba de instrucoes
    wb.Worksheets(ABA_INSTRUCOES).Activate
    wb.Worksheets(ABA_INSTRUCOES).Range("A1").Select

    Application.DisplayAlerts = True
    Application.ScreenUpdating = True

    MsgBox "Planilha configurada com sucesso!" & vbCrLf & _
           "Layout de exemplo cadastrado: CLI001 (Cadastro de Clientes).", _
           vbInformation, "Setup concluido"
    Exit Sub

TratarErro:
    Application.DisplayAlerts = True
    Application.ScreenUpdating = True
    MsgBox "Erro ao configurar planilha:" & vbCrLf & _
           "  Numero: " & Err.Number & vbCrLf & _
           "  Descricao: " & Err.Description, _
           vbCritical, "Erro em ConfigurarPlanilhaInicial"
End Sub


'==============================================================================
'  HELPERS GENERICOS
'==============================================================================

' Devolve a aba pelo nome. Se nao existir, cria no final do workbook.
Private Function ObterOuCriarAba(ByVal wb As Workbook, ByVal nome As String) As Worksheet
    Dim ws As Worksheet

    On Error Resume Next
    Set ws = wb.Worksheets(nome)
    On Error GoTo 0

    If ws Is Nothing Then
        Set ws = wb.Worksheets.Add(After:=wb.Worksheets(wb.Worksheets.Count))
        ws.Name = nome
    End If

    Set ObterOuCriarAba = ws
End Function

' Limpa todo o conteudo, formatacao e mesclagens da aba.
Private Sub LimparAba(ByVal ws As Worksheet)
    ws.Cells.Clear
    ws.Cells.UnMerge
End Sub

' Formatacao padrao do cabecalho: negrito, fundo azul claro, borda inferior.
Private Sub FormatarCabecalho(ByVal intervalo As Range)
    With intervalo
        .Font.Bold = True
        .Interior.Color = RGB(217, 226, 243)   ' azul suave
        .HorizontalAlignment = xlLeft
        .Borders(xlEdgeBottom).LineStyle = xlContinuous
        .Borders(xlEdgeBottom).Weight = xlMedium
    End With
End Sub

' Congela a primeira linha (mantem o cabecalho fixo durante o scroll).
Private Sub CongelarPrimeiraLinha(ByVal ws As Worksheet)
    ws.Activate
    ws.Range("A2").Select
    ActiveWindow.FreezePanes = True
End Sub

' Coloca as abas em uma ordem amigavel para o usuario.
Private Sub OrdenarAbas(ByVal wb As Workbook)
    Dim ordem As Variant
    Dim i     As Long

    ordem = Array(ABA_INSTRUCOES, ABA_LAYOUTS, ABA_LAYOUTCAMPOS, _
                  ABA_DADOS, ABA_PREVIEW, ABA_LOG)

    For i = LBound(ordem) To UBound(ordem)
        wb.Worksheets(ordem(i)).Move After:=wb.Worksheets(wb.Worksheets.Count)
    Next i
End Sub


'==============================================================================
'  CONFIGURACAO DE CADA ABA
'==============================================================================

' --------------------------------------------------------------------------- '
' Aba Layouts: lista os layouts disponiveis para conversao.                   '
' --------------------------------------------------------------------------- '
Private Sub ConfigurarAbaLayouts(ByVal ws As Worksheet)
    LimparAba ws

    ws.Range("A1:C1").Value = Array("LayoutID", "NomeLayout", "Descricao")
    FormatarCabecalho ws.Range("A1:C1")

    ' Layout de exemplo
    ws.Range("A2").Value = "CLI001"
    ws.Range("B2").Value = "Cadastro de Clientes"
    ws.Range("C2").Value = "Layout posicional simples para testes academicos"

    ws.Columns("A:C").AutoFit
    CongelarPrimeiraLinha ws
End Sub

' --------------------------------------------------------------------------- '
' Aba LayoutCampos: define os campos (posicao, tamanho, tipo, etc.) de        '
' cada layout cadastrado.                                                     '
' --------------------------------------------------------------------------- '
Private Sub ConfigurarAbaLayoutCampos(ByVal ws As Worksheet)
    Dim campos As Variant
    Dim i      As Long

    LimparAba ws

    ws.Range("A1:I1").Value = Array("LayoutID", "Ordem", "NomeCampo", "Inicio", _
                                    "Tamanho", "Tipo", "Alinhamento", _
                                    "Preenchimento", "Formato")
    FormatarCabecalho ws.Range("A1:I1")

    ' Campos do layout CLI001
    '  LayoutID, Ordem, NomeCampo,         Inicio, Tamanho, Tipo,     Alinhamento, Preenchimento, Formato
    campos = Array( _
        Array("CLI001", 1, "Codigo",          1,  6, "NUMERO",  "DIREITA",  "ZERO",   ""), _
        Array("CLI001", 2, "Nome",            7, 40, "TEXTO",   "ESQUERDA", "ESPACO", ""), _
        Array("CLI001", 3, "DataNascimento", 47,  8, "DATA",    "DIREITA",  "ZERO",   "yyyymmdd"), _
        Array("CLI001", 4, "Salario",        55, 12, "DECIMAL", "DIREITA",  "ZERO",   "2"), _
        Array("CLI001", 5, "UF",             67,  2, "TEXTO",   "ESQUERDA", "ESPACO", "") _
    )

    For i = LBound(campos) To UBound(campos)
        ws.Range("A" & (i + 2)).Resize(1, 9).Value = campos(i)
    Next i

    ' Centraliza colunas numericas
    ws.Range("B:B,D:D,E:E").HorizontalAlignment = xlCenter

    ws.Columns("A:I").AutoFit
    CongelarPrimeiraLinha ws
End Sub

' --------------------------------------------------------------------------- '
' Aba Dados: cabecalho com os campos do layout de exemplo + algumas linhas.   '
' --------------------------------------------------------------------------- '
Private Sub ConfigurarAbaDados(ByVal ws As Worksheet)
    LimparAba ws

    ws.Range("A1:E1").Value = Array("Codigo", "Nome", "DataNascimento", "Salario", "UF")
    FormatarCabecalho ws.Range("A1:E1")

    ' Linha 2
    ws.Range("A2").Value = 1
    ws.Range("B2").Value = ChrW(74) & ChrW(111) & ChrW(227) & ChrW(111) & " da Silva"   ' Joao
    ws.Range("C2").Value = DateSerial(1990, 5, 15)
    ws.Range("D2").Value = 3500.5
    ws.Range("E2").Value = "SP"

    ' Linha 3
    ws.Range("A3").Value = 2
    ws.Range("B3").Value = "Maria Souza"
    ws.Range("C3").Value = DateSerial(1985, 2, 10)
    ws.Range("D3").Value = 4200#
    ws.Range("E3").Value = "RJ"

    ' Linha 4
    ws.Range("A4").Value = 3
    ws.Range("B4").Value = "Pedro Alves Pereira"
    ws.Range("C4").Value = DateSerial(1978, 9, 30)
    ws.Range("D4").Value = 12755.75
    ws.Range("E4").Value = "MG"

    ' Formatacao das colunas
    ws.Range("C2:C4").NumberFormat = "dd/mm/yyyy"
    ws.Range("D2:D4").NumberFormat = "#,##0.00"
    ws.Range("A2:A4").HorizontalAlignment = xlCenter
    ws.Range("E2:E4").HorizontalAlignment = xlCenter

    ws.Columns("A:E").AutoFit
    CongelarPrimeiraLinha ws
End Sub

' --------------------------------------------------------------------------- '
' Aba Preview: titulo e area reservada. Sera preenchida pelas macros de       '
' importacao/exportacao.                                                      '
' --------------------------------------------------------------------------- '
Private Sub ConfigurarAbaPreview(ByVal ws As Worksheet)
    LimparAba ws

    With ws.Range("A1")
        .Value = "Previa da Operacao"
        .Font.Bold = True
        .Font.Size = 14
        .Font.Color = RGB(31, 73, 125)
    End With

    ws.Range("A3").Value = "Esta aba sera preenchida automaticamente antes de cada importacao ou exportacao."
    ws.Range("A4").Value = "Voce podera revisar o resultado e confirmar (ou cancelar) a operacao."

    With ws.Range("A6")
        .Value = "Status: aguardando operacao"
        .Font.Italic = True
        .Font.Color = RGB(120, 120, 120)
    End With

    ws.Columns("A:H").ColumnWidth = 20
End Sub

' --------------------------------------------------------------------------- '
' Aba Log: registro estruturado de mensagens (INFO, AVISO, ERRO).             '
' --------------------------------------------------------------------------- '
Private Sub ConfigurarAbaLog(ByVal ws As Worksheet)
    LimparAba ws

    ws.Range("A1:F1").Value = Array("Timestamp", "Nivel", "Operacao", _
                                    "Linha", "Campo", "Mensagem")
    FormatarCabecalho ws.Range("A1:F1")

    ' Larguras pensadas para leitura confortavel
    ws.Columns("A").ColumnWidth = 20      ' Timestamp
    ws.Columns("B").ColumnWidth = 10      ' Nivel
    ws.Columns("C").ColumnWidth = 12      ' Operacao
    ws.Columns("D").ColumnWidth = 8       ' Linha
    ws.Columns("E").ColumnWidth = 18      ' Campo
    ws.Columns("F").ColumnWidth = 80      ' Mensagem

    CongelarPrimeiraLinha ws
End Sub

' --------------------------------------------------------------------------- '
' Aba Instrucoes: guia didatico do projeto.                                   '
' --------------------------------------------------------------------------- '
Private Sub ConfigurarAbaInstrucoes(ByVal ws As Worksheet)
    Dim linha As Long

    LimparAba ws
    linha = 1

    ' --- Titulo principal ---
    With ws.Range("A" & linha)
        .Value = "Conversor TXT Posicional <-> Excel"
        .Font.Bold = True
        .Font.Size = 16
        .Font.Color = RGB(31, 73, 125)
        .Interior.Color = RGB(217, 226, 243)
    End With
    linha = linha + 2

    With ws.Range("A" & linha)
        .Value = "Projeto academico de Automacao com VBA - estrutura, conceitos e modo de uso."
        .Font.Italic = True
        .Font.Color = RGB(80, 80, 80)
    End With
    linha = linha + 2

    ' --- 1. O que e arquivo posicional ---
    EscreverTitulo ws, linha, "1. O que e um arquivo posicional?"
    linha = linha + 1
    EscreverParagrafo ws, linha, _
        "Arquivo posicional (ou de largura fixa) e um formato texto onde cada campo " & _
        "ocupa um intervalo de colunas pre-definido na linha. Nao ha separadores como " & _
        "virgula ou ponto-e-virgula: a posicao do caractere e que define a qual campo " & _
        "ele pertence. Esse formato e muito usado por bancos, governo e sistemas legados."
    linha = linha + 2

    ' --- 2. O que o projeto faz ---
    EscreverTitulo ws, linha, "2. O que este projeto faz?"
    linha = linha + 1
    EscreverParagrafo ws, linha, _
        "Esta planilha e uma ferramenta generica e bidirecional para conversao entre " & _
        "arquivos TXT posicionais e dados estruturados em Excel. Voce cadastra o layout " & _
        "do arquivo nas abas Layouts e LayoutCampos e usa as macros para importar e exportar."
    linha = linha + 2

    ' --- 3. Importar TXT para Excel ---
    EscreverTitulo ws, linha, "3. Como importar TXT para Excel"
    linha = linha + 1
    EscreverPasso ws, linha, "Clique no botao 'Importar TXT para Excel' (sera criado em etapa futura)."
    linha = linha + 1
    EscreverPasso ws, linha, "Selecione o arquivo .txt no seu computador."
    linha = linha + 1
    EscreverPasso ws, linha, "Escolha o LayoutID que descreve o arquivo (ex: CLI001)."
    linha = linha + 1
    EscreverPasso ws, linha, "Confira a previa na aba Preview."
    linha = linha + 1
    EscreverPasso ws, linha, "Confirme para gravar na aba Dados, ou cancele para descartar."
    linha = linha + 2

    ' --- 4. Exportar Excel para TXT ---
    EscreverTitulo ws, linha, "4. Como exportar Excel para TXT"
    linha = linha + 1
    EscreverPasso ws, linha, "Preencha a aba Dados com os valores que deseja exportar."
    linha = linha + 1
    EscreverPasso ws, linha, "Clique no botao 'Exportar Excel para TXT'."
    linha = linha + 1
    EscreverPasso ws, linha, "Escolha o layout e o caminho de saida do arquivo .txt."
    linha = linha + 1
    EscreverPasso ws, linha, "Confira a previa: campos, posicoes, avisos e erros."
    linha = linha + 1
    EscreverPasso ws, linha, "Confirme para gerar o arquivo TXT, ou cancele para ajustar."
    linha = linha + 2

    ' --- 5. Cadastrar/alterar layout ---
    EscreverTitulo ws, linha, "5. Como cadastrar ou alterar um layout"
    linha = linha + 1
    EscreverPasso ws, linha, "Aba Layouts: adicione uma linha com LayoutID, NomeLayout e Descricao."
    linha = linha + 1
    EscreverPasso ws, linha, "Aba LayoutCampos: cadastre um campo por linha, na ordem do arquivo."
    linha = linha + 1
    EscreverPasso ws, linha, "Tipos suportados: TEXTO, NUMERO, DECIMAL, DATA."
    linha = linha + 1
    EscreverPasso ws, linha, "Alinhamento: ESQUERDA ou DIREITA."
    linha = linha + 1
    EscreverPasso ws, linha, "Preenchimento: ESPACO, ZERO ou um caractere especifico."
    linha = linha + 1
    EscreverPasso ws, linha, "Formato: 'yyyymmdd' (ou similar) para DATA; numero de casas para DECIMAL (ex: '2')."
    linha = linha + 1
    EscreverPasso ws, linha, "Inicio: 1-based (a primeira coluna do TXT e 1, nao 0)."
    linha = linha + 1
    EscreverPasso ws, linha, "A soma dos Tamanhos deve bater com o tamanho da linha do TXT."
    linha = linha + 2

    ' --- Observacoes finais ---
    EscreverTitulo ws, linha, "Observacoes importantes"
    linha = linha + 1
    EscreverParagrafo ws, linha, _
        "Encoding: arquivos posicionais brasileiros costumam estar em ANSI (CP1252). " & _
        "UTF-8 com BOM pode quebrar a contagem de bytes em campos com acentos."
    linha = linha + 2
    EscreverParagrafo ws, linha, _
        "Nao edite manualmente as abas Preview e Log: elas sao reescritas pelo sistema " & _
        "a cada operacao de importacao ou exportacao."

    ws.Columns("A").ColumnWidth = 110
    ws.Range("A1").Select
End Sub


'==============================================================================
'  HELPERS DE ESCRITA NA ABA INSTRUCOES
'==============================================================================

Private Sub EscreverTitulo(ByVal ws As Worksheet, ByVal linha As Long, ByVal texto As String)
    With ws.Range("A" & linha)
        .Value = texto
        .Font.Bold = True
        .Font.Size = 12
        .Font.Color = RGB(31, 73, 125)
    End With
End Sub

Private Sub EscreverParagrafo(ByVal ws As Worksheet, ByVal linha As Long, ByVal texto As String)
    With ws.Range("A" & linha)
        .Value = texto
        .WrapText = True
        .VerticalAlignment = xlTop
    End With
End Sub

Private Sub EscreverPasso(ByVal ws As Worksheet, ByVal linha As Long, ByVal texto As String)
    ws.Range("A" & linha).Value = "  - " & texto
End Sub
