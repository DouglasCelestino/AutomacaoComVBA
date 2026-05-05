Option Explicit

'==============================================================================
'  Classe:    clsLeitorLayout
'  Projeto:   Conversor TXT Posicional <-> Excel
'  Etapa 3:   Leitura dos layouts cadastrados na planilha
'
'  Responsabilidade unica: ler as abas Layouts e LayoutCampos e devolver
'  objetos clsLayout (com seus clsCampoLayout dentro) prontos para uso.
'
'  Esta classe NAO valida arquivos TXT, NAO converte valores, NAO escreve
'  em Preview ou Log. Ela so traduz "linhas de planilha" em "objetos de
'  dominio".
'
'  Como usar:
'      Dim leitor As clsLeitorLayout
'      Dim layout As clsLayout
'      Set leitor = New clsLeitorLayout
'      Set layout = leitor.CarregarLayout("CLI001")
'==============================================================================


'------------------------------------------------------------------------------
'  Constantes - nomes das abas
'------------------------------------------------------------------------------
Private Const ABA_LAYOUTS      As String = "Layouts"
Private Const ABA_LAYOUTCAMPOS As String = "LayoutCampos"

'------------------------------------------------------------------------------
'  Constantes - colunas da aba Layouts (1-based)
'------------------------------------------------------------------------------
Private Const COL_LAY_LAYOUTID    As Long = 1   ' A
Private Const COL_LAY_NOMELAYOUT  As Long = 2   ' B
Private Const COL_LAY_DESCRICAO   As Long = 3   ' C

'------------------------------------------------------------------------------
'  Constantes - colunas da aba LayoutCampos (1-based)
'------------------------------------------------------------------------------
Private Const COL_LC_LAYOUTID      As Long = 1   ' A
Private Const COL_LC_ORDEM         As Long = 2   ' B
Private Const COL_LC_NOMECAMPO     As Long = 3   ' C
Private Const COL_LC_INICIO        As Long = 4   ' D
Private Const COL_LC_TAMANHO       As Long = 5   ' E
Private Const COL_LC_TIPO          As Long = 6   ' F
Private Const COL_LC_ALINHAMENTO   As Long = 7   ' G
Private Const COL_LC_PREENCHIMENTO As Long = 8   ' H
Private Const COL_LC_FORMATO       As Long = 9   ' I

'------------------------------------------------------------------------------
'  Codigos de erro personalizados (vbObjectError + N)
'------------------------------------------------------------------------------
Private Const ERR_ABA_NAO_ENCONTRADA  As Long = vbObjectError + 1001
Private Const ERR_LAYOUT_NAO_ENCONTRADO As Long = vbObjectError + 1002
Private Const ERR_LAYOUT_SEM_CAMPOS   As Long = vbObjectError + 1003


'==============================================================================
'  METODOS PUBLICOS
'==============================================================================

' Carrega um layout completo a partir das abas Layouts e LayoutCampos.
'
'   Parametros:
'     layoutID - identificador do layout (ex: "CLI001"). Comparacao e
'                case-insensitive e ignora espacos em branco extras.
'
'   Retorno:
'     Um clsLayout populado com seus clsCampoLayout. Nunca retorna Nothing:
'     se algo falhar, gera um Err.Raise com mensagem clara.
Public Function CarregarLayout(ByVal layoutID As String) As clsLayout
    Dim wsLayouts      As Worksheet
    Dim wsLayoutCampos As Worksheet
    Dim layout         As clsLayout
    Dim linhaLayout    As Long
    Dim layoutIDAlvo   As String

    layoutIDAlvo = UCase$(Trim$(layoutID))

    If Len(layoutIDAlvo) = 0 Then
        Err.Raise ERR_LAYOUT_NAO_ENCONTRADO, "clsLeitorLayout.CarregarLayout", _
                  "LayoutID nao pode ser vazio."
    End If

    ' 1. Localiza as abas (gera erro se faltar alguma).
    Set wsLayouts = ObterAba(ABA_LAYOUTS)
    Set wsLayoutCampos = ObterAba(ABA_LAYOUTCAMPOS)

    ' 2. Procura a linha do layout na aba Layouts.
    linhaLayout = LinhaDoLayout(wsLayouts, layoutIDAlvo)
    If linhaLayout = 0 Then
        Err.Raise ERR_LAYOUT_NAO_ENCONTRADO, "clsLeitorLayout.CarregarLayout", _
                  "LayoutID '" & layoutID & "' nao foi encontrado na aba '" & _
                  ABA_LAYOUTS & "'."
    End If

    ' 3. Cria o objeto e preenche os dados-mestres.
    Set layout = New clsLayout
    layout.LayoutID = ValorTexto(wsLayouts.Cells(linhaLayout, COL_LAY_LAYOUTID))
    layout.NomeLayout = ValorTexto(wsLayouts.Cells(linhaLayout, COL_LAY_NOMELAYOUT))
    layout.Descricao = ValorTexto(wsLayouts.Cells(linhaLayout, COL_LAY_DESCRICAO))

    ' 4. Le todos os campos do layout na aba LayoutCampos.
    PreencherCampos wsLayoutCampos, layout, layoutIDAlvo

    ' 5. Garante que o layout tem ao menos um campo.
    If layout.QuantidadeDeCampos = 0 Then
        Err.Raise ERR_LAYOUT_SEM_CAMPOS, "clsLeitorLayout.CarregarLayout", _
                  "Layout '" & layoutID & "' nao possui campos cadastrados na aba '" & _
                  ABA_LAYOUTCAMPOS & "'."
    End If

    Set CarregarLayout = layout
End Function

' Lista os LayoutIDs cadastrados na aba Layouts.
'
'   Retorno:
'     Collection de strings (cada item e um LayoutID). Pode estar vazia
'     se nenhum layout estiver cadastrado.
Public Function ListarLayouts() As Collection
    Dim wsLayouts As Worksheet
    Dim ultima    As Long
    Dim linha     As Long
    Dim id        As String
    Dim resultado As Collection

    Set wsLayouts = ObterAba(ABA_LAYOUTS)
    Set resultado = New Collection

    ultima = UltimaLinha(wsLayouts, COL_LAY_LAYOUTID)

    ' Linha 1 e cabecalho; comecamos em 2.
    For linha = 2 To ultima
        id = ValorTexto(wsLayouts.Cells(linha, COL_LAY_LAYOUTID))
        If Len(id) > 0 Then
            resultado.Add id
        End If
    Next linha

    Set ListarLayouts = resultado
End Function


'==============================================================================
'  HELPERS PRIVADOS
'==============================================================================

' Devolve a aba pelo nome. Se nao existir, gera Err.Raise com mensagem clara.
Private Function ObterAba(ByVal nomeAba As String) As Worksheet
    Dim ws As Worksheet

    On Error Resume Next
    Set ws = ThisWorkbook.Worksheets(nomeAba)
    On Error GoTo 0

    If ws Is Nothing Then
        Err.Raise ERR_ABA_NAO_ENCONTRADA, "clsLeitorLayout.ObterAba", _
                  "Aba '" & nomeAba & "' nao encontrada. " & _
                  "Execute modSetup.ConfigurarPlanilhaInicial primeiro."
    End If

    Set ObterAba = ws
End Function

' Ultima linha preenchida em uma coluna especifica.
Private Function UltimaLinha(ByVal ws As Worksheet, ByVal coluna As Long) As Long
    UltimaLinha = ws.Cells(ws.Rows.Count, coluna).End(xlUp).Row
End Function

' Conversao segura de celula -> String.
'   - celulas vazias / com erro -> ""
'   - aplica Trim para remover espacos acidentais
Private Function ValorTexto(ByVal celula As Range) As String
    Dim v As Variant
    v = celula.Value

    If IsError(v) Then
        ValorTexto = ""
    ElseIf IsNull(v) Or IsEmpty(v) Then
        ValorTexto = ""
    Else
        ValorTexto = Trim$(CStr(v))
    End If
End Function

' Conversao segura de celula -> Long.
'   - celulas vazias / com erro / texto invalido -> 0
'   (a validacao do clsCampoLayout depois detecta valores invalidos)
Private Function ValorLong(ByVal celula As Range) As Long
    Dim v As Variant
    v = celula.Value

    If IsError(v) Then
        ValorLong = 0
    ElseIf IsNumeric(v) Then
        ValorLong = CLng(v)
    Else
        ValorLong = 0
    End If
End Function

' Procura a linha do LayoutID na aba Layouts. Retorna 0 se nao encontrar.
' Comparacao case-insensitive.
Private Function LinhaDoLayout(ByVal ws As Worksheet, ByVal layoutIDAlvo As String) As Long
    Dim ultima As Long
    Dim linha  As Long
    Dim id     As String

    ultima = UltimaLinha(ws, COL_LAY_LAYOUTID)

    For linha = 2 To ultima
        id = UCase$(ValorTexto(ws.Cells(linha, COL_LAY_LAYOUTID)))
        If id = layoutIDAlvo Then
            LinhaDoLayout = linha
            Exit Function
        End If
    Next linha

    LinhaDoLayout = 0
End Function

' Le a aba LayoutCampos e adiciona ao layout todos os campos pertencentes
' ao layoutID informado.
Private Sub PreencherCampos(ByVal ws As Worksheet, _
                            ByVal layout As clsLayout, _
                            ByVal layoutIDAlvo As String)
    Dim ultima As Long
    Dim linha  As Long
    Dim id     As String
    Dim campo  As clsCampoLayout

    ultima = UltimaLinha(ws, COL_LC_LAYOUTID)

    For linha = 2 To ultima
        id = UCase$(ValorTexto(ws.Cells(linha, COL_LC_LAYOUTID)))
        If id = layoutIDAlvo Then
            Set campo = New clsCampoLayout
            campo.LayoutID      = ValorTexto(ws.Cells(linha, COL_LC_LAYOUTID))
            campo.Ordem         = ValorLong(ws.Cells(linha, COL_LC_ORDEM))
            campo.NomeCampo     = ValorTexto(ws.Cells(linha, COL_LC_NOMECAMPO))
            campo.Inicio        = ValorLong(ws.Cells(linha, COL_LC_INICIO))
            campo.Tamanho       = ValorLong(ws.Cells(linha, COL_LC_TAMANHO))
            campo.Tipo          = ValorTexto(ws.Cells(linha, COL_LC_TIPO))
            campo.Alinhamento   = ValorTexto(ws.Cells(linha, COL_LC_ALINHAMENTO))
            campo.Preenchimento = ValorTexto(ws.Cells(linha, COL_LC_PREENCHIMENTO))
            campo.Formato       = ValorTexto(ws.Cells(linha, COL_LC_FORMATO))

            layout.AdicionarCampo campo
        End If
    Next linha
End Sub
