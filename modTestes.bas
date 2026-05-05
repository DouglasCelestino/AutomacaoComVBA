Option Explicit

'==============================================================================
'  Modulo:    modTestes
'  Projeto:   Conversor TXT Posicional <-> Excel
'
'  Reune macros de teste manual para cada etapa do projeto.
'  Os resultados aparecem na janela Immediate (Ctrl+G no VBE).
'==============================================================================


'------------------------------------------------------------------------------
'  Etapa 3 - Teste do clsLeitorLayout
'
'  O que faz:
'    1. Instancia clsLeitorLayout.
'    2. Carrega o layout CLI001 (cadastrado pelo modSetup).
'    3. Imprime no Immediate:
'       - resumo do layout
'       - descricao de todos os campos
'       - mensagem de validacao (se houver) ou "Layout valido"
'    4. Tambem lista todos os LayoutIDs disponiveis na aba Layouts.
'------------------------------------------------------------------------------
Public Sub TestarLeitorLayout()
    Dim leitor          As clsLeitorLayout
    Dim layout          As clsLayout
    Dim layoutsDisponiveis As Collection
    Dim id              As Variant
    Dim i               As Long
    Dim msg             As String

    On Error GoTo TratarErro

    Set leitor = New clsLeitorLayout

    ' --- Listagem dos layouts disponiveis -----------------------------------
    Set layoutsDisponiveis = leitor.ListarLayouts

    Debug.Print String(60, "=")
    Debug.Print "LAYOUTS DISPONIVEIS NA PLANILHA"
    Debug.Print String(60, "=")
    If layoutsDisponiveis.Count = 0 Then
        Debug.Print "(nenhum layout cadastrado)"
    Else
        For Each id In layoutsDisponiveis
            Debug.Print " - " & id
        Next id
    End If
    Debug.Print

    ' --- Carregamento do layout de teste ------------------------------------
    Set layout = leitor.CarregarLayout("CLI001")

    Debug.Print String(60, "=")
    Debug.Print "RESUMO DO LAYOUT"
    Debug.Print String(60, "=")
    Debug.Print layout.ResumoLayout
    Debug.Print

    Debug.Print String(60, "-")
    Debug.Print "DESCRICAO DOS CAMPOS"
    Debug.Print String(60, "-")
    For i = 1 To layout.QuantidadeDeCampos
        Debug.Print " " & i & ". " & layout.ObterCampoPorIndice(i).DescricaoCampo
    Next i
    Debug.Print

    ' --- Validacao -----------------------------------------------------------
    msg = layout.MensagemValidacao
    Debug.Print String(60, "-")
    Debug.Print "VALIDACAO"
    Debug.Print String(60, "-")
    If Len(msg) = 0 Then
        Debug.Print "Layout valido!"
    Else
        Debug.Print msg
    End If
    Debug.Print

    Exit Sub

TratarErro:
    Debug.Print String(60, "!")
    Debug.Print "ERRO no TestarLeitorLayout:"
    Debug.Print "  Numero: " & Err.Number
    Debug.Print "  Origem: " & Err.Source
    Debug.Print "  Mensagem: " & Err.Description
    Debug.Print String(60, "!")
End Sub