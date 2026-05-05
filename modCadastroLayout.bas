Option Explicit

'==============================================================================
'  Modulo:    modCadastroLayout
'  Projeto:   Conversor TXT Posicional <-> Excel
'
'  Camada de "cadastro guiado de layouts": validacoes, dropdowns, criacao
'  assistida de layouts e navegacao.
'  Esta camada NAO substitui as classes de dominio nem os conversores;
'  ela apenas torna mais segura e amigavel a edicao das abas Layouts e
'  LayoutCampos para usuarios do operacional.
'
'  Macros publicas:
'      ConfigurarValidacoesLayout    (aplica dropdowns e dicas)
'      CriarNovoLayoutPeloPainel     (criacao guiada via InputBox)
'      AbrirCadastroDeLayouts        (abre aba Layouts com foco)
'      AbrirCadastroDeCampos         (abre aba LayoutCampos com foco)
'==============================================================================


'------------------------------------------------------------------------------
'  Constantes - abas
'------------------------------------------------------------------------------
Private Const ABA_LAYOUTS      As String = "Layouts"
Private Const ABA_LAYOUTCAMPOS As String = "LayoutCampos"

'------------------------------------------------------------------------------
'  Constantes - named range que alimenta os dropdowns de LayoutID
'------------------------------------------------------------------------------
Private Const NR_LAYOUTIDS As String = "nrLayoutIDs"

'------------------------------------------------------------------------------
'  Constantes - colunas das abas (1-based; deve bater com modSetup)
'------------------------------------------------------------------------------
Private Const COL_LAY_LAYOUTID   As Long = 1   ' aba Layouts: A
Private Const COL_LAY_NOMELAYOUT As Long = 2   ' aba Layouts: B
Private Const COL_LAY_DESCRICAO  As Long = 3   ' aba Layouts: C

Private Const COL_LC_LAYOUTID      As Long = 1  ' aba LayoutCampos: A
Private Const COL_LC_ORDEM         As Long = 2  ' B
Private Const COL_LC_NOMECAMPO     As Long = 3  ' C
Private Const COL_LC_INICIO        As Long = 4  ' D
Private Const COL_LC_TAMANHO       As Long = 5  ' E
Private Const COL_LC_TIPO          As Long = 6  ' F
Private Const COL_LC_ALINHAMENTO   As Long = 7  ' G
Private Const COL_LC_PREENCHIMENTO As Long = 8  ' H
Private Const COL_LC_FORMATO       As Long = 9  ' I

' Faixa controlada para validacoes (vai ate a linha 1000 para sobrar espaco)
Private Const ULTIMA_LINHA_VALIDACAO As Long = 1000


'==============================================================================
'  MACRO PUBLICA - SETUP DE VALIDACOES E DICAS VISUAIS
'==============================================================================

' Cria o named range nrLayoutIDs e aplica:
'   - validacoes (listas suspensas, restricoes) nas abas Layouts e LayoutCampos
'   - dicas visuais (mensagens de input) nos cabecalhos
'   - dropdown da celula de Layout ativo no Painel
'
' Pode ser executada quantas vezes precisar - eh idempotente.
Public Sub ConfigurarValidacoesLayout()
    Dim wsL  As Worksheet
    Dim wsLC As Worksheet

    On Error GoTo TratarErro

    Set wsL = AbaSeguro(ABA_LAYOUTS)
    Set wsLC = AbaSeguro(ABA_LAYOUTCAMPOS)

    If wsL Is Nothing Or wsLC Is Nothing Then
        MsgBox "Abas 'Layouts' e/ou 'LayoutCampos' nao foram encontradas." & vbCrLf & _
               "Execute primeiro: modSetup.ConfigurarPlanilhaInicial.", _
               vbExclamation, "Configurar Validacoes"
        Exit Sub
    End If

    Application.ScreenUpdating = False

    CriarOuAtualizarNamedRange
    AplicarValidacoesLayouts wsL
    AplicarValidacoesLayoutCampos wsLC
    AplicarVisualLayouts wsL
    AplicarVisualLayoutCampos wsLC

    ' Atualiza o dropdown do Painel (silencioso se Painel nao existe ainda)
    On Error Resume Next
    Application.Run "modPrincipal.AplicarDropdownLayoutAtivo"
    Application.Run "modPrincipal.AtualizarInfoLayoutPainel"
    On Error GoTo 0

    Application.ScreenUpdating = True

    MsgBox "Validacoes e dicas aplicadas com sucesso." & vbCrLf & vbCrLf & _
           "- Aba Layouts: LayoutID nao pode ser vazio." & vbCrLf & _
           "- Aba LayoutCampos: dropdowns para LayoutID, Tipo, Alinhamento e Preenchimento." & vbCrLf & _
           "- Painel: lista 'Layout ativo' atualizada.", _
           vbInformation, "Configurar Validacoes"
    Exit Sub

TratarErro:
    Application.ScreenUpdating = True
    MsgBox "Erro ao configurar validacoes: " & Err.Description, _
           vbCritical, "Configurar Validacoes"
End Sub


'==============================================================================
'  MACRO PUBLICA - CRIACAO GUIADA DE LAYOUT
'==============================================================================

' Pede LayoutID, NomeLayout e Descricao via InputBox, valida, insere
' o registro na aba Layouts, atualiza o dropdown do Painel e leva o
' usuario para a aba LayoutCampos com instrucoes do que fazer em seguida.
Public Sub CriarNovoLayoutPeloPainel()
    Dim wsL        As Worksheet
    Dim wsLC       As Worksheet
    Dim layoutID   As String
    Dim nomeLayout As String
    Dim descricao  As String
    Dim novaLinha  As Long

    On Error GoTo TratarErro

    Set wsL = AbaSeguro(ABA_LAYOUTS)
    Set wsLC = AbaSeguro(ABA_LAYOUTCAMPOS)
    If wsL Is Nothing Or wsLC Is Nothing Then
        MsgBox "Abas necessarias nao encontradas." & vbCrLf & _
               "Execute modSetup.ConfigurarPlanilhaInicial primeiro.", _
               vbExclamation, "Novo Layout"
        Exit Sub
    End If

    ' --- 1. LayoutID -----------------------------------------------------------
    layoutID = Trim$(InputBox( _
        "Passo 1 de 3" & vbCrLf & vbCrLf & _
        "Informe o LayoutID do novo layout." & vbCrLf & _
        "Use um codigo curto e unico (ex: CLI002, FOR001).", _
        "Novo Layout - Identificador"))
    If Len(layoutID) = 0 Then
        Exit Sub  ' usuario cancelou
    End If

    If LayoutIDJaExiste(wsL, layoutID) Then
        MsgBox "O LayoutID '" & layoutID & "' ja esta cadastrado na aba Layouts." & vbCrLf & _
               "Escolha outro identificador.", _
               vbExclamation, "Novo Layout"
        Exit Sub
    End If

    ' --- 2. NomeLayout --------------------------------------------------------
    nomeLayout = Trim$(InputBox( _
        "Passo 2 de 3" & vbCrLf & vbCrLf & _
        "Informe um nome amigavel para o layout." & vbCrLf & _
        "Ex: 'Cadastro de Clientes', 'Movimento Diario', etc.", _
        "Novo Layout - Nome"))
    If Len(nomeLayout) = 0 Then
        Exit Sub
    End If

    ' --- 3. Descricao ---------------------------------------------------------
    descricao = Trim$(InputBox( _
        "Passo 3 de 3" & vbCrLf & vbCrLf & _
        "Descreva brevemente para que serve este layout." & vbCrLf & _
        "Pode deixar em branco se preferir.", _
        "Novo Layout - Descricao"))

    ' --- 4. Insere na aba Layouts ---------------------------------------------
    novaLinha = wsL.Cells(wsL.Rows.Count, COL_LAY_LAYOUTID).End(xlUp).Row + 1
    If novaLinha < 2 Then novaLinha = 2

    wsL.Cells(novaLinha, COL_LAY_LAYOUTID).Value = layoutID
    wsL.Cells(novaLinha, COL_LAY_NOMELAYOUT).Value = nomeLayout
    wsL.Cells(novaLinha, COL_LAY_DESCRICAO).Value = descricao

    ' --- 5. Atualiza dropdowns e Painel ---------------------------------------
    CriarOuAtualizarNamedRange
    On Error Resume Next
    Application.Run "modPrincipal.DefinirLayoutAtivoPainel", layoutID
    Application.Run "modPrincipal.AplicarDropdownLayoutAtivo"
    On Error GoTo 0

    ' --- 6. Leva o usuario para LayoutCampos ----------------------------------
    wsLC.Activate
    On Error Resume Next
    Dim novaLinhaCampos As Long
    novaLinhaCampos = wsLC.Cells(wsLC.Rows.Count, COL_LC_LAYOUTID).End(xlUp).Row + 1
    If novaLinhaCampos < 2 Then novaLinhaCampos = 2
    wsLC.Cells(novaLinhaCampos, COL_LC_LAYOUTID).Select
    On Error GoTo 0

    MsgBox "Layout '" & layoutID & "' criado com sucesso!" & vbCrLf & vbCrLf & _
           "Agora cadastre os campos deste layout aqui na aba 'LayoutCampos'." & vbCrLf & vbCrLf & _
           "Para cada campo, preencha:" & vbCrLf & _
           "  - LayoutID: " & layoutID & " (use a lista suspensa)" & vbCrLf & _
           "  - Ordem: 1, 2, 3 ... (sequencia logica)" & vbCrLf & _
           "  - NomeCampo: nome amigavel (ex: Codigo, Nome, Salario)" & vbCrLf & _
           "  - Inicio: posicao na linha do TXT (1-based)" & vbCrLf & _
           "  - Tamanho: quantos caracteres ocupa" & vbCrLf & _
           "  - Tipo: TEXTO / NUMERO / DECIMAL / DATA (lista suspensa)" & vbCrLf & _
           "  - Alinhamento: ESQUERDA ou DIREITA (lista suspensa)" & vbCrLf & _
           "  - Preenchimento: ESPACO ou ZERO (lista suspensa)" & vbCrLf & _
           "  - Formato: yyyymmdd para DATA, '2' para DECIMAL com 2 casas, etc.", _
           vbInformation, "Novo Layout - Cadastre os Campos"

    Exit Sub

TratarErro:
    MsgBox "Erro ao criar novo layout: " & Err.Description, vbCritical, "Novo Layout"
End Sub


'==============================================================================
'  MACROS PUBLICAS - NAVEGACAO
'==============================================================================

Public Sub AbrirCadastroDeLayouts()
    Dim ws As Worksheet
    Set ws = AbaSeguro(ABA_LAYOUTS)
    If ws Is Nothing Then
        MsgBox "Aba '" & ABA_LAYOUTS & "' nao encontrada.", vbExclamation, "Layouts"
        Exit Sub
    End If
    ws.Activate
    ws.Range("A2").Select
End Sub

Public Sub AbrirCadastroDeCampos()
    Dim ws As Worksheet
    Set ws = AbaSeguro(ABA_LAYOUTCAMPOS)
    If ws Is Nothing Then
        MsgBox "Aba '" & ABA_LAYOUTCAMPOS & "' nao encontrada.", vbExclamation, "LayoutCampos"
        Exit Sub
    End If
    ws.Activate
    ws.Range("A2").Select
End Sub


'==============================================================================
'  HELPERS - NAMED RANGE E VALIDACOES
'==============================================================================

' Cria (ou atualiza) o named range que alimenta os dropdowns de LayoutID.
' Usa OFFSET+COUNTA para crescer/encolher dinamicamente quando o usuario
' adiciona/remove layouts na aba Layouts.
Private Sub CriarOuAtualizarNamedRange()
    On Error Resume Next
    ThisWorkbook.Names(NR_LAYOUTIDS).Delete
    On Error GoTo 0

    ThisWorkbook.Names.Add _
        Name:=NR_LAYOUTIDS, _
        RefersTo:="=OFFSET('" & ABA_LAYOUTS & "'!$A$2,0,0,MAX(1,COUNTA('" & _
                   ABA_LAYOUTS & "'!$A:$A)-1),1)"
End Sub

' Valida que LayoutID nao seja vazio na aba Layouts e adiciona dicas.
Private Sub AplicarValidacoesLayouts(ByVal ws As Worksheet)
    Dim faixaID   As Range
    Dim faixaNome As Range
    Dim faixaDesc As Range

    Set faixaID = ws.Range(ws.Cells(2, COL_LAY_LAYOUTID), _
                           ws.Cells(ULTIMA_LINHA_VALIDACAO, COL_LAY_LAYOUTID))
    Set faixaNome = ws.Range(ws.Cells(2, COL_LAY_NOMELAYOUT), _
                             ws.Cells(ULTIMA_LINHA_VALIDACAO, COL_LAY_NOMELAYOUT))
    Set faixaDesc = ws.Range(ws.Cells(2, COL_LAY_DESCRICAO), _
                             ws.Cells(ULTIMA_LINHA_VALIDACAO, COL_LAY_DESCRICAO))

    ' LayoutID: obriga texto com pelo menos 1 caractere
    With faixaID.Validation
        On Error Resume Next: .Delete: On Error GoTo 0
        .Add Type:=xlValidateTextLength, AlertStyle:=xlValidAlertStop, _
             Operator:=xlGreater, Formula1:="0"
        .IgnoreBlank = True
        .ShowInput = True
        .InputTitle = "LayoutID"
        .InputMessage = "Codigo curto e unico do layout (ex: CLI001, FOR002)." & vbCrLf & _
                        "Importante: o mesmo LayoutID deve ser usado nas linhas " & _
                        "correspondentes da aba LayoutCampos."
        .ErrorTitle = "LayoutID invalido"
        .ErrorMessage = "LayoutID nao pode ser vazio."
        .ShowError = True
    End With

    ' Apenas dicas (sem regra rigida)
    With faixaNome.Validation
        On Error Resume Next: .Delete: On Error GoTo 0
        .Add Type:=xlValidateInputOnly
        .ShowInput = True
        .InputTitle = "NomeLayout"
        .InputMessage = "Nome amigavel para identificar este layout no Painel."
    End With

    With faixaDesc.Validation
        On Error Resume Next: .Delete: On Error GoTo 0
        .Add Type:=xlValidateInputOnly
        .ShowInput = True
        .InputTitle = "Descricao"
        .InputMessage = "Texto livre. Pode descrever para que serve, qual sistema gera/consome, etc."
    End With
End Sub

' Aplica dropdowns na aba LayoutCampos: LayoutID, Tipo, Alinhamento e Preenchimento.
' Tambem aplica dicas (Input Messages) nas demais colunas.
Private Sub AplicarValidacoesLayoutCampos(ByVal ws As Worksheet)
    Dim r As Range

    ' --- LayoutID: dropdown com layouts cadastrados ---------------------------
    Set r = ws.Range(ws.Cells(2, COL_LC_LAYOUTID), _
                     ws.Cells(ULTIMA_LINHA_VALIDACAO, COL_LC_LAYOUTID))
    With r.Validation
        On Error Resume Next: .Delete: On Error GoTo 0
        .Add Type:=xlValidateList, AlertStyle:=xlValidAlertStop, _
             Operator:=xlBetween, Formula1:="=" & NR_LAYOUTIDS
        .IgnoreBlank = True
        .InCellDropdown = True
        .ShowInput = True
        .InputTitle = "LayoutID"
        .InputMessage = "Escolha um layout cadastrado na aba Layouts."
        .ErrorTitle = "LayoutID invalido"
        .ErrorMessage = "LayoutID deve corresponder a um layout cadastrado na aba Layouts."
        .ShowError = True
    End With

    ' --- Ordem: dica ---------------------------------------------------------
    Set r = ws.Range(ws.Cells(2, COL_LC_ORDEM), _
                     ws.Cells(ULTIMA_LINHA_VALIDACAO, COL_LC_ORDEM))
    With r.Validation
        On Error Resume Next: .Delete: On Error GoTo 0
        .Add Type:=xlValidateWholeNumber, AlertStyle:=xlValidAlertStop, _
             Operator:=xlGreater, Formula1:="0"
        .IgnoreBlank = True
        .ShowInput = True
        .InputTitle = "Ordem"
        .InputMessage = "Numero inteiro maior que zero, indicando a sequencia do campo (1, 2, 3 ...)."
        .ErrorTitle = "Ordem invalida"
        .ErrorMessage = "Ordem deve ser um numero inteiro maior que zero."
        .ShowError = True
    End With

    ' --- NomeCampo: dica -----------------------------------------------------
    Set r = ws.Range(ws.Cells(2, COL_LC_NOMECAMPO), _
                     ws.Cells(ULTIMA_LINHA_VALIDACAO, COL_LC_NOMECAMPO))
    With r.Validation
        On Error Resume Next: .Delete: On Error GoTo 0
        .Add Type:=xlValidateInputOnly
        .ShowInput = True
        .InputTitle = "NomeCampo"
        .InputMessage = "Nome amigavel do campo. Sera o titulo da coluna na aba Dados."
    End With

    ' --- Inicio: validacao numerica ------------------------------------------
    Set r = ws.Range(ws.Cells(2, COL_LC_INICIO), _
                     ws.Cells(ULTIMA_LINHA_VALIDACAO, COL_LC_INICIO))
    With r.Validation
        On Error Resume Next: .Delete: On Error GoTo 0
        .Add Type:=xlValidateWholeNumber, AlertStyle:=xlValidAlertStop, _
             Operator:=xlGreater, Formula1:="0"
        .IgnoreBlank = True
        .ShowInput = True
        .InputTitle = "Inicio"
        .InputMessage = "Posicao do primeiro caractere deste campo na linha do TXT (1-based)."
        .ErrorTitle = "Inicio invalido"
        .ErrorMessage = "Inicio deve ser um numero inteiro maior que zero."
        .ShowError = True
    End With

    ' --- Tamanho: validacao numerica -----------------------------------------
    Set r = ws.Range(ws.Cells(2, COL_LC_TAMANHO), _
                     ws.Cells(ULTIMA_LINHA_VALIDACAO, COL_LC_TAMANHO))
    With r.Validation
        On Error Resume Next: .Delete: On Error GoTo 0
        .Add Type:=xlValidateWholeNumber, AlertStyle:=xlValidAlertStop, _
             Operator:=xlGreater, Formula1:="0"
        .IgnoreBlank = True
        .ShowInput = True
        .InputTitle = "Tamanho"
        .InputMessage = "Quantos caracteres este campo ocupa na linha do TXT."
        .ErrorTitle = "Tamanho invalido"
        .ErrorMessage = "Tamanho deve ser um numero inteiro maior que zero."
        .ShowError = True
    End With

    ' --- Tipo: dropdown TEXTO/NUMERO/DECIMAL/DATA ----------------------------
    Set r = ws.Range(ws.Cells(2, COL_LC_TIPO), _
                     ws.Cells(ULTIMA_LINHA_VALIDACAO, COL_LC_TIPO))
    With r.Validation
        On Error Resume Next: .Delete: On Error GoTo 0
        .Add Type:=xlValidateList, AlertStyle:=xlValidAlertStop, _
             Operator:=xlBetween, Formula1:="TEXTO,NUMERO,DECIMAL,DATA"
        .IgnoreBlank = True
        .InCellDropdown = True
        .ShowInput = True
        .InputTitle = "Tipo"
        .InputMessage = "TEXTO   - texto livre" & vbCrLf & _
                        "NUMERO  - numero inteiro" & vbCrLf & _
                        "DECIMAL - numero com casas decimais (defina em Formato)" & vbCrLf & _
                        "DATA    - data (defina o padrao em Formato, ex: yyyymmdd)"
        .ErrorTitle = "Tipo invalido"
        .ErrorMessage = "Use uma das opcoes: TEXTO, NUMERO, DECIMAL ou DATA."
        .ShowError = True
    End With

    ' --- Alinhamento: dropdown ESQUERDA/DIREITA ------------------------------
    Set r = ws.Range(ws.Cells(2, COL_LC_ALINHAMENTO), _
                     ws.Cells(ULTIMA_LINHA_VALIDACAO, COL_LC_ALINHAMENTO))
    With r.Validation
        On Error Resume Next: .Delete: On Error GoTo 0
        .Add Type:=xlValidateList, AlertStyle:=xlValidAlertStop, _
             Operator:=xlBetween, Formula1:="ESQUERDA,DIREITA"
        .IgnoreBlank = True
        .InCellDropdown = True
        .ShowInput = True
        .InputTitle = "Alinhamento"
        .InputMessage = "ESQUERDA - tipico para TEXTO" & vbCrLf & _
                        "DIREITA  - tipico para NUMERO, DECIMAL e DATA"
        .ErrorTitle = "Alinhamento invalido"
        .ErrorMessage = "Use ESQUERDA ou DIREITA."
        .ShowError = True
    End With

    ' --- Preenchimento: dropdown ESPACO/ZERO ---------------------------------
    Set r = ws.Range(ws.Cells(2, COL_LC_PREENCHIMENTO), _
                     ws.Cells(ULTIMA_LINHA_VALIDACAO, COL_LC_PREENCHIMENTO))
    With r.Validation
        On Error Resume Next: .Delete: On Error GoTo 0
        .Add Type:=xlValidateList, AlertStyle:=xlValidAlertStop, _
             Operator:=xlBetween, Formula1:="ESPACO,ZERO"
        .IgnoreBlank = True
        .InCellDropdown = True
        .ShowInput = True
        .InputTitle = "Preenchimento"
        .InputMessage = "ESPACO - tipico para TEXTO" & vbCrLf & _
                        "ZERO   - tipico para NUMERO, DECIMAL e DATA"
        .ErrorTitle = "Preenchimento invalido"
        .ErrorMessage = "Use ESPACO ou ZERO."
        .ShowError = True
    End With

    ' --- Formato: dica -------------------------------------------------------
    Set r = ws.Range(ws.Cells(2, COL_LC_FORMATO), _
                     ws.Cells(ULTIMA_LINHA_VALIDACAO, COL_LC_FORMATO))
    With r.Validation
        On Error Resume Next: .Delete: On Error GoTo 0
        .Add Type:=xlValidateInputOnly
        .ShowInput = True
        .InputTitle = "Formato"
        .InputMessage = "DATA: padrao ex. yyyymmdd, ddmmyyyy" & vbCrLf & _
                        "DECIMAL: numero de casas decimais (ex: 2)" & vbCrLf & _
                        "TEXTO/NUMERO: deixe em branco"
    End With
End Sub


'==============================================================================
'  HELPERS - VISUAL DAS ABAS DE CADASTRO
'==============================================================================

' Reforca a apresentacao visual da aba Layouts (sem mover dados).
Private Sub AplicarVisualLayouts(ByVal ws As Worksheet)
    ' Cabecalho em negrito + fundo azul claro
    With ws.Range("A1:C1")
        .Font.Bold = True
        .Interior.Color = RGB(217, 226, 243)
        .HorizontalAlignment = xlLeft
        .Borders(xlEdgeBottom).LineStyle = xlContinuous
        .Borders(xlEdgeBottom).Weight = xlMedium
    End With

    ' Caixa de dica a partir de E1 (nao interfere com os dados em A:C)
    With ws.Range("E1")
        .Value = "Dicas para cadastrar layouts"
        .Font.Bold = True
        .Font.Color = RGB(31, 73, 125)
        .Font.Size = 11
    End With
    With ws.Range("E2:E6")
        .Value = ""
    End With
    ws.Range("E2").Value = "- LayoutID e o codigo curto e unico (ex: CLI001)."
    ws.Range("E3").Value = "- Use o mesmo LayoutID na aba LayoutCampos."
    ws.Range("E4").Value = "- Para criar um novo layout, prefira o botao 'Novo Layout' do Painel."
    ws.Range("E5").Value = "- A coluna A nao pode ficar em branco."
    ws.Range("E6").Value = "- Apos cadastrar, abra a aba LayoutCampos para registrar os campos."

    With ws.Range("E1:E6")
        .Interior.Color = RGB(255, 248, 220)
        .Borders.LineStyle = xlContinuous
        .Borders.Color = RGB(220, 200, 150)
    End With

    ws.Columns("A:C").AutoFit
    ws.Columns("E").ColumnWidth = 70

    On Error Resume Next
    ws.Activate
    ws.Range("A2").Select
    ActiveWindow.FreezePanes = False
    ActiveWindow.FreezePanes = True
    On Error GoTo 0
End Sub

' Reforca a apresentacao visual da aba LayoutCampos (sem mover dados).
Private Sub AplicarVisualLayoutCampos(ByVal ws As Worksheet)
    With ws.Range("A1:I1")
        .Font.Bold = True
        .Interior.Color = RGB(217, 226, 243)
        .HorizontalAlignment = xlLeft
        .Borders(xlEdgeBottom).LineStyle = xlContinuous
        .Borders(xlEdgeBottom).Weight = xlMedium
    End With

    ' Caixa de dica a partir de K1
    With ws.Range("K1")
        .Value = "Dicas para cadastrar campos"
        .Font.Bold = True
        .Font.Color = RGB(31, 73, 125)
        .Font.Size = 11
    End With
    ws.Range("K2").Value = "- Cada linha = um campo de UM layout (mesmo LayoutID)."
    ws.Range("K3").Value = "- Inicio e 1-based: a primeira coluna do TXT e 1, nao 0."
    ws.Range("K4").Value = "- Tamanho = quantos caracteres o campo ocupa no TXT."
    ws.Range("K5").Value = "- A SOMA dos Tamanhos define o tamanho da linha."
    ws.Range("K6").Value = "- Tipo, Alinhamento e Preenchimento tem listas suspensas."
    ws.Range("K7").Value = "- Formato: 'yyyymmdd' (DATA), '2' (DECIMAL com 2 casas)."
    ws.Range("K8").Value = "- Texto: tipicamente ESQUERDA + ESPACO."
    ws.Range("K9").Value = "- Numerico/Data: tipicamente DIREITA + ZERO."

    With ws.Range("K1:K9")
        .Interior.Color = RGB(255, 248, 220)
        .Borders.LineStyle = xlContinuous
        .Borders.Color = RGB(220, 200, 150)
    End With

    ' Centraliza colunas numericas
    ws.Range("B:B,D:D,E:E").HorizontalAlignment = xlCenter

    ws.Columns("A:I").AutoFit
    ws.Columns("K").ColumnWidth = 65

    On Error Resume Next
    ws.Activate
    ws.Range("A2").Select
    ActiveWindow.FreezePanes = False
    ActiveWindow.FreezePanes = True
    On Error GoTo 0
End Sub


'==============================================================================
'  HELPERS GENERICOS
'==============================================================================

Private Function AbaSeguro(ByVal nome As String) As Worksheet
    On Error Resume Next
    Set AbaSeguro = ThisWorkbook.Worksheets(nome)
    On Error GoTo 0
End Function

Private Function LayoutIDJaExiste(ByVal wsLayouts As Worksheet, _
                                   ByVal layoutID As String) As Boolean
    Dim ult  As Long
    Dim i    As Long
    Dim alvo As String
    Dim id   As String

    alvo = UCase$(Trim$(layoutID))
    ult = wsLayouts.Cells(wsLayouts.Rows.Count, COL_LAY_LAYOUTID).End(xlUp).Row

    For i = 2 To ult
        id = UCase$(Trim$(CStr(wsLayouts.Cells(i, COL_LAY_LAYOUTID).Value)))
        If id = alvo Then
            LayoutIDJaExiste = True
            Exit Function
        End If
    Next i

    LayoutIDJaExiste = False
End Function
