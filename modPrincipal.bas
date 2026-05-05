Option Explicit

'==============================================================================
'  Modulo:    modPrincipal
'  Projeto:   Conversor TXT Posicional <-> Excel
'  Versao:    2 - Layout ativo agora vem da lista suspensa do Painel,
'             nao mais de uma constante fixa.
'
'  Macro de setup:
'      ConfigurarPainelOperacional   (cria/recria a aba Painel com dropdown)
'
'  Macros publicas (alvos de botoes do Painel):
'      AbrirPainel
'      ImportarTxtPeloPainel
'      ExportarTxtPeloPainel
'      AbrirAbaDados
'      LimparDadosPeloPainel
'      AtualizarInfoLayoutPainel
'
'  Macros expostas para uso por outros modulos (modCadastroLayout):
'      ObterLayoutAtivoPainel
'      DefinirLayoutAtivoPainel
'      AplicarDropdownLayoutAtivo
'==============================================================================


'------------------------------------------------------------------------------
'  Constantes - abas
'------------------------------------------------------------------------------
Private Const ABA_PAINEL  As String = "Painel"
Private Const ABA_LAYOUTS As String = "Layouts"
Private Const ABA_DADOS   As String = "Dados"

'------------------------------------------------------------------------------
'  Constantes - celulas controladas no Painel
'------------------------------------------------------------------------------
Private Const CEL_LAYOUT_ATIVO    As String = "C7"   ' celula com o dropdown
Private Const CEL_NOME_LAYOUT     As String = "D7"   ' info: nome do layout
Private Const CEL_TAMANHO_LAYOUT  As String = "C8"   ' info: tamanho da linha
Private Const CEL_STATUS          As String = "B22"  ' status da ultima operacao

'------------------------------------------------------------------------------
'  Constantes - named range usado pelo dropdown
'  (criado pelo modCadastroLayout.ConfigurarValidacoesLayout)
'------------------------------------------------------------------------------
Private Const NR_LAYOUTIDS As String = "nrLayoutIDs"


'==============================================================================
'  PALETA DE CORES (funcoes - Const nao aceita RGB())
'==============================================================================
Private Function CorTitulo() As Long
    CorTitulo = RGB(31, 73, 125)
End Function

Private Function CorBotaoPrimario() As Long
    CorBotaoPrimario = RGB(46, 117, 182)
End Function

Private Function CorBotaoSecundario() As Long
    CorBotaoSecundario = RGB(91, 155, 213)
End Function

Private Function CorBotaoDestrutivo() As Long
    CorBotaoDestrutivo = RGB(192, 0, 0)
End Function

Private Function CorBotaoCadastro() As Long
    CorBotaoCadastro = RGB(46, 142, 87)
End Function

Private Function CorFundoStatus() As Long
    CorFundoStatus = RGB(245, 245, 245)
End Function

Private Function CorFundoInfo() As Long
    CorFundoInfo = RGB(232, 240, 250)
End Function


'==============================================================================
'  MACROS PUBLICAS - ALVOS DOS BOTOES
'==============================================================================

' Ativa a aba Painel.
Public Sub AbrirPainel()
    Dim ws As Worksheet
    Set ws = AbaSeguro(ABA_PAINEL)
    If ws Is Nothing Then
        MsgBox "Aba '" & ABA_PAINEL & "' nao encontrada." & vbCrLf & _
               "Execute modPrincipal.ConfigurarPainelOperacional primeiro.", _
               vbExclamation, "Painel"
        Exit Sub
    End If
    ws.Activate
    ws.Range("A1").Select
End Sub

' Importa um arquivo TXT posicional usando o LAYOUT ATIVO escolhido no Painel.
Public Sub ImportarTxtPeloPainel()
    Dim caminho   As Variant
    Dim layoutID  As String
    Dim leitor    As clsLeitorLayout
    Dim layout    As clsLayout
    Dim conversor As clsConversorTxtExcel

    On Error GoTo TratarErro

    layoutID = ObterLayoutAtivoPainel()
    If Len(layoutID) = 0 Then
        AtualizarStatus "Nenhum layout selecionado. Escolha um na lista 'Layout ativo'."
        MsgBox "Antes de importar, escolha um layout na lista 'Layout ativo' do Painel." & vbCrLf & vbCrLf & _
               "Se ainda nao houver layouts, use o botao 'Novo Layout' para cadastrar.", _
               vbExclamation, "Layout nao selecionado"
        Exit Sub
    End If

    caminho = Application.GetOpenFilename( _
        FileFilter:="Arquivos texto (*.txt),*.txt,Todos os arquivos (*.*),*.*", _
        Title:="Selecione o arquivo TXT posicional para importar")

    If VarType(caminho) = vbBoolean Then
        AtualizarStatus "Importacao cancelada pelo usuario."
        Exit Sub
    End If

    AtualizarInfoLayoutPainel

    Set leitor = New clsLeitorLayout
    Set layout = leitor.CarregarLayout(layoutID)

    Set conversor = New clsConversorTxtExcel
    conversor.Executar CStr(caminho), layout

    AtualizarStatus "Importacao OK [" & layoutID & "]: " & NomeArquivo(CStr(caminho))
    Exit Sub

TratarErro:
    AtualizarStatus "ERRO na importacao: " & Err.Description
    MsgBox "Erro na importacao:" & vbCrLf & vbCrLf & Err.Description, _
           vbCritical, "Importar TXT"
End Sub

' Exporta a aba Dados usando o LAYOUT ATIVO escolhido no Painel.
Public Sub ExportarTxtPeloPainel()
    Dim caminho   As Variant
    Dim layoutID  As String
    Dim leitor    As clsLeitorLayout
    Dim layout    As clsLayout
    Dim conversor As clsConversorExcelTxt

    On Error GoTo TratarErro

    layoutID = ObterLayoutAtivoPainel()
    If Len(layoutID) = 0 Then
        AtualizarStatus "Nenhum layout selecionado. Escolha um na lista 'Layout ativo'."
        MsgBox "Antes de exportar, escolha um layout na lista 'Layout ativo' do Painel.", _
               vbExclamation, "Layout nao selecionado"
        Exit Sub
    End If

    caminho = Application.GetSaveAsFilename( _
        InitialFileName:="exportado_" & LCase$(layoutID) & ".txt", _
        FileFilter:="Arquivos texto (*.txt),*.txt", _
        Title:="Salvar arquivo TXT posicional")

    If VarType(caminho) = vbBoolean Then
        AtualizarStatus "Exportacao cancelada pelo usuario."
        Exit Sub
    End If

    AtualizarInfoLayoutPainel

    Set leitor = New clsLeitorLayout
    Set layout = leitor.CarregarLayout(layoutID)

    Set conversor = New clsConversorExcelTxt
    conversor.Executar CStr(caminho), layout

    AtualizarStatus "Exportacao OK [" & layoutID & "]: " & NomeArquivo(CStr(caminho))
    Exit Sub

TratarErro:
    AtualizarStatus "ERRO na exportacao: " & Err.Description
    MsgBox "Erro na exportacao:" & vbCrLf & vbCrLf & Err.Description, _
           vbCritical, "Exportar TXT"
End Sub

' Ativa a aba Dados.
Public Sub AbrirAbaDados()
    Dim ws As Worksheet
    Set ws = AbaSeguro(ABA_DADOS)
    If ws Is Nothing Then
        MsgBox "Aba '" & ABA_DADOS & "' nao encontrada.", vbExclamation, "Painel"
        Exit Sub
    End If
    ws.Activate
End Sub

' Limpa os dados da aba Dados, mantendo o cabecalho do LAYOUT ATIVO do painel.
Public Sub LimparDadosPeloPainel()
    Dim resp     As VbMsgBoxResult
    Dim ws       As Worksheet
    Dim layoutID As String
    Dim leitor   As clsLeitorLayout
    Dim layout   As clsLayout
    Dim campo    As clsCampoLayout
    Dim i        As Long

    On Error GoTo TratarErro

    layoutID = ObterLayoutAtivoPainel()
    If Len(layoutID) = 0 Then
        AtualizarStatus "Nenhum layout selecionado para reescrever o cabecalho."
        MsgBox "Antes de limpar, escolha um layout ativo no Painel.", _
               vbExclamation, "Layout nao selecionado"
        Exit Sub
    End If

    resp = MsgBox( _
        "Limpar todos os dados da aba '" & ABA_DADOS & "'?" & vbCrLf & vbCrLf & _
        "O cabecalho do layout '" & layoutID & "' sera mantido.", _
        vbYesNo + vbQuestion, "Limpar Dados")

    If resp <> vbYes Then
        AtualizarStatus "Limpeza de dados cancelada."
        Exit Sub
    End If

    Set ws = AbaSeguro(ABA_DADOS)
    If ws Is Nothing Then
        MsgBox "Aba '" & ABA_DADOS & "' nao encontrada.", vbExclamation, "Painel"
        Exit Sub
    End If

    Set leitor = New clsLeitorLayout
    Set layout = leitor.CarregarLayout(layoutID)

    Application.ScreenUpdating = False

    ws.Cells.Clear

    For i = 1 To layout.QuantidadeDeCampos
        Set campo = layout.ObterCampoPorIndice(i)
        ws.Cells(1, i).Value = campo.NomeCampo
    Next i

    With ws.Range(ws.Cells(1, 1), ws.Cells(1, layout.QuantidadeDeCampos))
        .Font.Bold = True
        .Interior.Color = RGB(217, 226, 243)
    End With

    ws.Columns.AutoFit

    Application.ScreenUpdating = True

    AtualizarStatus "Aba Dados limpa. Cabecalho do layout '" & layoutID & "' mantido."
    MsgBox "Aba Dados limpa com sucesso." & vbCrLf & _
           "Cabecalho do layout '" & layoutID & "' foi mantido.", _
           vbInformation, "Limpar Dados"
    Exit Sub

TratarErro:
    Application.ScreenUpdating = True
    AtualizarStatus "ERRO ao limpar dados: " & Err.Description
    MsgBox "Erro ao limpar dados:" & vbCrLf & vbCrLf & Err.Description, _
           vbCritical, "Limpar Dados"
End Sub

' Le o LayoutID atual do Painel, recarrega o layout e atualiza as celulas
' de informacao (nome e tamanho da linha) ao lado do dropdown.
Public Sub AtualizarInfoLayoutPainel()
    Dim ws       As Worksheet
    Dim layoutID As String
    Dim leitor   As clsLeitorLayout
    Dim layout   As clsLayout

    Set ws = AbaSeguro(ABA_PAINEL)
    If ws Is Nothing Then Exit Sub

    layoutID = ObterLayoutAtivoPainel()

    If Len(layoutID) = 0 Then
        ws.Range(CEL_NOME_LAYOUT).Value = "(selecione um layout na lista ao lado)"
        ws.Range(CEL_TAMANHO_LAYOUT).Value = "-"
        Exit Sub
    End If

    On Error Resume Next
    Set leitor = New clsLeitorLayout
    Set layout = leitor.CarregarLayout(layoutID)
    On Error GoTo 0

    If layout Is Nothing Then
        ws.Range(CEL_NOME_LAYOUT).Value = "(layout '" & layoutID & "' invalido ou sem campos)"
        ws.Range(CEL_TAMANHO_LAYOUT).Value = "-"
    Else
        ws.Range(CEL_NOME_LAYOUT).Value = layout.NomeLayout
        ws.Range(CEL_TAMANHO_LAYOUT).Value = layout.TamanhoTotal & " caracteres por linha"
    End If
End Sub


'==============================================================================
'  MACROS PUBLICAS - PARA USO POR modCadastroLayout
'==============================================================================

' Devolve o LayoutID atualmente selecionado na celula de dropdown do Painel.
Public Function ObterLayoutAtivoPainel() As String
    Dim ws As Worksheet
    Set ws = AbaSeguro(ABA_PAINEL)
    If ws Is Nothing Then
        ObterLayoutAtivoPainel = ""
        Exit Function
    End If
    ObterLayoutAtivoPainel = Trim$(CStr(ws.Range(CEL_LAYOUT_ATIVO).Value))
End Function

' Define o LayoutID ativo no Painel e atualiza a info ao lado.
Public Sub DefinirLayoutAtivoPainel(ByVal layoutID As String)
    Dim ws As Worksheet
    Set ws = AbaSeguro(ABA_PAINEL)
    If ws Is Nothing Then Exit Sub

    ws.Range(CEL_LAYOUT_ATIVO).Value = layoutID
    AtualizarInfoLayoutPainel
End Sub

' Aplica (ou reaplica) o dropdown de Validacao de Dados na celula do Painel.
' Faz nada se o Painel ainda nao existir (cenario inicial).
Public Sub AplicarDropdownLayoutAtivo()
    Dim ws As Worksheet
    Set ws = AbaSeguro(ABA_PAINEL)
    If ws Is Nothing Then Exit Sub

    On Error Resume Next
    ws.Range(CEL_LAYOUT_ATIVO).Validation.Delete
    On Error GoTo 0

    With ws.Range(CEL_LAYOUT_ATIVO).Validation
        .Add Type:=xlValidateList, _
             AlertStyle:=xlValidAlertStop, _
             Operator:=xlBetween, _
             Formula1:="=" & NR_LAYOUTIDS
        .IgnoreBlank = True
        .InCellDropdown = True
        .ShowInput = True
        .InputTitle = "Layout ativo"
        .InputMessage = "Escolha um dos layouts cadastrados. Para criar um novo, " & _
                        "clique em 'Novo Layout' no Painel."
        .ShowError = True
    End With
End Sub


'==============================================================================
'  SETUP DA INTERFACE
'==============================================================================

' Cria (ou recria) a aba Painel: textos, formatacao e botoes.
' Executa tambem ConfigurarValidacoesLayout para garantir o named range
' de LayoutIDs e os dropdowns das abas Layouts/LayoutCampos.
Public Sub ConfigurarPainelOperacional()
    Dim resp As VbMsgBoxResult
    Dim ws   As Worksheet

    resp = MsgBox( _
        "Esta macro vai criar/recriar a aba '" & ABA_PAINEL & "'." & vbCrLf & _
        "O conteudo atual dessa aba sera substituido." & vbCrLf & vbCrLf & _
        "Deseja continuar?", _
        vbQuestion + vbYesNo, "Configurar Painel Operacional")
    If resp <> vbYes Then Exit Sub

    On Error GoTo TratarErro

    Application.ScreenUpdating = False

    ' 1. Garante que validacoes/dropdowns/named range estao prontos
    On Error Resume Next
    Application.Run "modCadastroLayout.ConfigurarValidacoesLayout"
    On Error GoTo 0

    ' 2. Cria/limpa a aba Painel
    Set ws = ObterOuCriarAba(ABA_PAINEL)
    LimparPainel ws
    MontarConteudo ws
    CriarBotoes ws
    AplicarVisualPainel ws

    ' 3. Aplica dropdown e atualiza info
    AplicarDropdownLayoutAtivo
    AtualizarInfoLayoutPainel

    ws.Activate
    ws.Range("A1").Select
    ActiveWindow.DisplayGridlines = False

    Application.ScreenUpdating = True

    MsgBox "Painel pronto!" & vbCrLf & vbCrLf & _
           "Use a lista 'Layout ativo' para escolher o layout." & vbCrLf & _
           "Os botoes operam com base nesse layout selecionado.", _
           vbInformation, "Painel Operacional"
    Exit Sub

TratarErro:
    Application.ScreenUpdating = True
    MsgBox "Erro ao configurar painel: " & Err.Description, vbCritical, "Painel"
End Sub


'==============================================================================
'  MONTAGEM DO CONTEUDO DA ABA PAINEL
'==============================================================================

Private Sub MontarConteudo(ByVal ws As Worksheet)
    Dim leitor    As clsLeitorLayout
    Dim layoutsCol As Collection
    Dim layoutPadrao As String

    ' Tenta determinar um layout padrao para preencher o dropdown
    On Error Resume Next
    Set leitor = New clsLeitorLayout
    Set layoutsCol = leitor.ListarLayouts()
    On Error GoTo 0
    If Not layoutsCol Is Nothing Then
        If layoutsCol.Count > 0 Then layoutPadrao = CStr(layoutsCol(1))
    End If

    ' --- Titulo ---
    With ws.Range("B1")
        .Value = "Conversor TXT Posicional <-> Excel"
        .Font.Bold = True
        .Font.Size = 18
        .Font.Color = CorTitulo()
    End With

    ' --- Subtitulo ---
    With ws.Range("B2")
        .Value = "Painel Operacional"
        .Font.Italic = True
        .Font.Size = 11
        .Font.Color = RGB(100, 100, 100)
    End With

    ' --- Descricao ---
    With ws.Range("B4:K5")
        .Merge
        .Value = "Esta ferramenta converte arquivos TXT posicionais (largura fixa) " & _
                 "para Excel e tambem gera arquivos TXT a partir dos dados da aba '" & ABA_DADOS & "'. " & _
                 "Os layouts sao cadastrados nas abas '" & ABA_LAYOUTS & "' e 'LayoutCampos' " & _
                 "e selecionados aqui no Painel pela lista 'Layout ativo'."
        .WrapText = True
        .VerticalAlignment = xlTop
        .Font.Size = 11
    End With

    ' --- Linha do Layout ativo (dropdown + nome) ---
    With ws.Range("B7")
        .Value = "Layout ativo:"
        .Font.Bold = True
    End With

    ' Dropdown vai em C7 (a validacao e aplicada por AplicarDropdownLayoutAtivo)
    If Len(layoutPadrao) > 0 Then
        ws.Range(CEL_LAYOUT_ATIVO).Value = layoutPadrao
    End If
    With ws.Range(CEL_LAYOUT_ATIVO)
        .Font.Bold = True
        .Interior.Color = CorFundoInfo()
        .HorizontalAlignment = xlCenter
        .Borders.LineStyle = xlContinuous
        .Borders.Color = RGB(180, 180, 180)
    End With

    ' Nome do layout em D7:K7
    With ws.Range(CEL_NOME_LAYOUT & ":K7")
        .Merge
        .Font.Italic = True
        .Font.Color = RGB(80, 80, 80)
        .HorizontalAlignment = xlLeft
    End With

    ' --- Linha do Tamanho ---
    With ws.Range("B8")
        .Value = "Tamanho da linha:"
        .Font.Bold = True
    End With
    With ws.Range(CEL_TAMANHO_LAYOUT & ":K8")
        .Merge
        .Font.Color = RGB(80, 80, 80)
        .HorizontalAlignment = xlLeft
    End With

    ' --- Como usar ---
    With ws.Range("B10")
        .Value = "Como usar:"
        .Font.Bold = True
        .Font.Color = CorTitulo()
    End With
    ws.Range("B11").Value = "  1. Escolha o 'Layout ativo' na lista (ou clique em 'Novo Layout')."
    ws.Range("B12").Value = "  2. Para importar TXT: clique em 'Importar TXT' e selecione o arquivo."
    ws.Range("B13").Value = "  3. Para gerar TXT: preencha a aba '" & ABA_DADOS & "' e clique 'Exportar TXT'."

    ' --- Status ---
    With ws.Range("B21")
        .Value = "Status da ultima operacao:"
        .Font.Bold = True
    End With
    With ws.Range(CEL_STATUS & ":K22")
        .Merge
        .Value = "(nenhuma operacao executada ainda)"
        .Font.Italic = True
        .Font.Color = RGB(120, 120, 120)
        .Interior.Color = CorFundoStatus()
        .VerticalAlignment = xlCenter
    End With
End Sub

' Aplica o visual geral da aba Painel.
Private Sub AplicarVisualPainel(ByVal ws As Worksheet)
    ' Margem esquerda + colunas largas o suficiente
    ws.Columns("A").ColumnWidth = 2
    ws.Columns("B").ColumnWidth = 18
    ws.Columns("C").ColumnWidth = 14
    ws.Columns("D:K").ColumnWidth = 11

    ' Alturas de linha
    ws.Rows("1").RowHeight = 28
    ws.Rows("2").RowHeight = 18
    ws.Rows("3").RowHeight = 8
    ws.Rows("4:5").RowHeight = 18
    ws.Rows("6").RowHeight = 8
    ws.Rows("7").RowHeight = 24
    ws.Rows("8").RowHeight = 22
    ws.Rows("9").RowHeight = 8
    ws.Rows("10:13").RowHeight = 18
    ws.Rows("14").RowHeight = 8
    ws.Rows("15:16").RowHeight = 24    ' BOTOES linha 1
    ws.Rows("17").RowHeight = 6
    ws.Rows("18:19").RowHeight = 24    ' BOTOES linha 2
    ws.Rows("20").RowHeight = 8
    ws.Rows("21").RowHeight = 18
    ws.Rows("22").RowHeight = 26

    ' Borda inferior fina embaixo do subtitulo
    With ws.Range("B2:K2").Borders(xlEdgeBottom)
        .LineStyle = xlContinuous
        .Color = RGB(200, 200, 200)
        .Weight = xlThin
    End With
End Sub

' Apaga conteudo, mesclagens, validacao da celula de dropdown e shapes.
Private Sub LimparPainel(ByVal ws As Worksheet)
    Dim i As Long

    ws.Cells.Clear
    ws.Cells.UnMerge

    On Error Resume Next
    ws.Range(CEL_LAYOUT_ATIVO).Validation.Delete
    On Error GoTo 0

    For i = ws.Shapes.Count To 1 Step -1
        ws.Shapes(i).Delete
    Next i
End Sub


'==============================================================================
'  CRIACAO DOS BOTOES
'  7 botoes em duas linhas:
'    Linha 1 (operacoes): Importar TXT | Exportar TXT | Limpar Dados | Ver Dados
'    Linha 2 (config):    Novo Layout | Ver Layouts | Cadastrar Campos
'==============================================================================
Private Sub CriarBotoes(ByVal ws As Worksheet)
    Dim topo1 As Single, topo2 As Single
    Dim alt   As Single
    Dim esq0  As Single
    Dim larg  As Single
    Dim esp   As Single

    topo1 = ws.Cells(15, 2).Top
    topo2 = ws.Cells(18, 2).Top
    alt = ws.Cells(15, 2).Top + ws.Cells(15, 2).Height + ws.Cells(16, 2).Height - topo1 - 4
    esq0 = ws.Cells(15, 2).Left
    larg = 130
    esp = 8

    ' --- Linha 1: operacoes ---
    AdicionarBotao ws, esq0 + 0 * (larg + esp), topo1, larg, alt, _
                   "Importar TXT",   "ImportarTxtPeloPainel",   CorBotaoPrimario()
    AdicionarBotao ws, esq0 + 1 * (larg + esp), topo1, larg, alt, _
                   "Exportar TXT",   "ExportarTxtPeloPainel",   CorBotaoPrimario()
    AdicionarBotao ws, esq0 + 2 * (larg + esp), topo1, larg, alt, _
                   "Limpar Dados",   "LimparDadosPeloPainel",   CorBotaoDestrutivo()
    AdicionarBotao ws, esq0 + 3 * (larg + esp), topo1, larg, alt, _
                   "Ver Dados",      "AbrirAbaDados",           CorBotaoSecundario()

    ' --- Linha 2: configuracao de layouts ---
    AdicionarBotao ws, esq0 + 0 * (larg + esp), topo2, larg, alt, _
                   "Novo Layout",       "CriarNovoLayoutPeloPainel", CorBotaoCadastro()
    AdicionarBotao ws, esq0 + 1 * (larg + esp), topo2, larg, alt, _
                   "Ver Layouts",       "AbrirCadastroDeLayouts",    CorBotaoSecundario()
    AdicionarBotao ws, esq0 + 2 * (larg + esp), topo2, larg, alt, _
                   "Cadastrar Campos",  "AbrirCadastroDeCampos",     CorBotaoSecundario()
End Sub

' Cria UM botao (shape arredondado com texto) e associa a macro alvo.
Private Sub AdicionarBotao(ByVal ws As Worksheet, _
                           ByVal esquerda As Single, _
                           ByVal topo As Single, _
                           ByVal largura As Single, _
                           ByVal altura As Single, _
                           ByVal texto As String, _
                           ByVal macroAlvo As String, _
                           ByVal cor As Long)
    Dim shp As Shape

    Set shp = ws.Shapes.AddShape(msoShapeRoundedRectangle, esquerda, topo, largura, altura)
    shp.Name = "btn_" & macroAlvo

    shp.Fill.ForeColor.RGB = cor
    shp.Fill.Transparency = 0
    shp.Line.Visible = msoFalse
    shp.Shadow.Type = msoShadow21
    shp.Shadow.Transparency = 0.7

    With shp.TextFrame2
        .VerticalAnchor = msoAnchorMiddle
        .MarginLeft = 4
        .MarginRight = 4
        .MarginTop = 2
        .MarginBottom = 2
        With .TextRange
            .Text = texto
            .Font.Bold = msoTrue
            .Font.Size = 11
            .Font.Fill.ForeColor.RGB = RGB(255, 255, 255)
            .ParagraphFormat.Alignment = msoAlignCenter
        End With
    End With

    shp.OnAction = macroAlvo
End Sub


'==============================================================================
'  HELPERS GENERICOS
'==============================================================================

' Atualiza a celula de status do Painel (silencioso se a aba nao existir).
Private Sub AtualizarStatus(ByVal mensagem As String)
    Dim ws As Worksheet
    Set ws = AbaSeguro(ABA_PAINEL)
    If ws Is Nothing Then Exit Sub

    On Error Resume Next
    ws.Range(CEL_STATUS).Value = "[" & Format$(Now, "hh:mm:ss") & "] " & mensagem
    ws.Range(CEL_STATUS).Font.Italic = False
    ws.Range(CEL_STATUS).Font.Color = RGB(50, 50, 50)
    On Error GoTo 0
End Sub

' Devolve a aba pelo nome ou Nothing se nao existir (sem gerar erro).
Private Function AbaSeguro(ByVal nome As String) As Worksheet
    On Error Resume Next
    Set AbaSeguro = ThisWorkbook.Worksheets(nome)
    On Error GoTo 0
End Function

' Devolve a aba pelo nome, criando se nao existir (no final do workbook).
Private Function ObterOuCriarAba(ByVal nome As String) As Worksheet
    Dim ws As Worksheet
    Set ws = AbaSeguro(nome)
    If ws Is Nothing Then
        Set ws = ThisWorkbook.Worksheets.Add( _
            After:=ThisWorkbook.Worksheets(ThisWorkbook.Worksheets.Count))
        ws.Name = nome
    End If
    Set ObterOuCriarAba = ws
End Function

' Extrai apenas o nome do arquivo a partir de um caminho completo.
Private Function NomeArquivo(ByVal caminho As String) As String
    Dim pos As Long
    pos = InStrRev(caminho, "\")
    If pos > 0 Then
        NomeArquivo = Mid$(caminho, pos + 1)
    Else
        NomeArquivo = caminho
    End If
End Function
