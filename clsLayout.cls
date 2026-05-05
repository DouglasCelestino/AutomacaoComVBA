Option Explicit

'==============================================================================
'  Classe:    clsLayout
'  Projeto:   Conversor TXT Posicional <-> Excel
'  Etapa 2:   Classes de dominio
'
'  Representa um LAYOUT POSICIONAL completo, formado por um conjunto de
'  campos (instancias de clsCampoLayout). Conhece seu identificador, seu
'  nome, sua descricao e a colecao de campos que o compoem.
'
'  Esta classe NAO le abas e NAO converte arquivos: ela apenas modela o
'  layout em memoria. A leitura virara depois com clsLeitorLayout.
'==============================================================================


'------------------------------------------------------------------------------
'  Campos privados
'------------------------------------------------------------------------------
Private pLayoutID   As String
Private pNomeLayout As String
Private pDescricao  As String
Private pCampos     As Collection


'==============================================================================
'  CONSTRUCAO
'==============================================================================

' Class_Initialize e chamado automaticamente quando alguem faz "New clsLayout".
' Aqui garantimos que a Collection de campos comeca pronta para uso.
Private Sub Class_Initialize()
    Set pCampos = New Collection
End Sub


'==============================================================================
'  PROPERTIES (Get/Let)
'==============================================================================

' --- LayoutID ---
Public Property Get LayoutID() As String
    LayoutID = pLayoutID
End Property
Public Property Let LayoutID(ByVal valor As String)
    pLayoutID = valor
End Property

' --- NomeLayout ---
Public Property Get NomeLayout() As String
    NomeLayout = pNomeLayout
End Property
Public Property Let NomeLayout(ByVal valor As String)
    pNomeLayout = valor
End Property

' --- Descricao ---
Public Property Get Descricao() As String
    Descricao = pDescricao
End Property
Public Property Let Descricao(ByVal valor As String)
    pDescricao = valor
End Property


'==============================================================================
'  METODOS PUBLICOS
'==============================================================================

' Adiciona um campo ja construido a colecao do layout.
Public Sub AdicionarCampo(ByVal campo As clsCampoLayout)
    pCampos.Add campo
End Sub

' Quantidade de campos atualmente no layout.
Public Function QuantidadeDeCampos() As Long
    QuantidadeDeCampos = pCampos.Count
End Function

' Acesso por indice (1-based, padrao da Collection).
'   Ex: ObterCampoPorIndice(1) -> primeiro campo.
'   Indice fora do intervalo gera erro de Collection (5 ou 9).
Public Function ObterCampoPorIndice(ByVal indice As Long) As clsCampoLayout
    Set ObterCampoPorIndice = pCampos.Item(indice)
End Function

' Procura um campo pelo nome (case-insensitive). Devolve Nothing se nao
' encontrar - quem chama deve testar "Is Nothing" antes de usar.
Public Function ObterCampoPorNome(ByVal nomeCampo As String) As clsCampoLayout
    Dim campo As clsCampoLayout

    For Each campo In pCampos
        If UCase$(Trim$(campo.NomeCampo)) = UCase$(Trim$(nomeCampo)) Then
            Set ObterCampoPorNome = campo
            Exit Function
        End If
    Next campo

    Set ObterCampoPorNome = Nothing
End Function

' Tamanho total da linha do TXT segundo este layout.
' Calculado como a MAIOR PosicaoFinal entre todos os campos.
' Esse criterio e mais robusto que somar Tamanhos: tolera buracos
' e fica certo mesmo se a Ordem nao corresponder a Inicio.
Public Function TamanhoTotal() As Long
    Dim campo As clsCampoLayout
    Dim maior As Long

    maior = 0
    For Each campo In pCampos
        If campo.PosicaoFinal > maior Then
            maior = campo.PosicaoFinal
        End If
    Next campo

    TamanhoTotal = maior
End Function

' True se TODOS os campos sao validos individualmente.
' (Nao garante que o layout como um todo esta ok; veja MensagemValidacao
'  para a validacao completa que tambem verifica LayoutID e quantidade.)
Public Function CamposValidos() As Boolean
    Dim campo As clsCampoLayout

    For Each campo In pCampos
        If Not campo.EhValido Then
            CamposValidos = False
            Exit Function
        End If
    Next campo

    CamposValidos = True
End Function

' Mensagem consolidada com tudo que esta invalido no layout.
' Vazio = layout valido.
Public Function MensagemValidacao() As String
    Dim campo As clsCampoLayout
    Dim msgs  As String
    Dim msg   As String

    ' Validacoes do proprio layout
    If Len(Trim$(pLayoutID)) = 0 Then
        msgs = msgs & "LayoutID nao pode ser vazio." & vbCrLf
    End If

    If pCampos.Count = 0 Then
        msgs = msgs & "Layout deve ter pelo menos um campo." & vbCrLf
    End If

    ' Validacoes campo a campo
    For Each campo In pCampos
        msg = campo.MensagemValidacao
        If Len(msg) > 0 Then
            msgs = msgs & "Campo '" & campo.NomeCampo & "': " & msg & vbCrLf
        End If
    Next campo

    ' Remove o ultimo vbCrLf, se houver
    If Len(msgs) > 0 Then
        If Right$(msgs, 2) = vbCrLf Then
            msgs = Left$(msgs, Len(msgs) - 2)
        End If
    End If

    MensagemValidacao = msgs
End Function

' Resumo amigavel do layout. Util para mostrar na aba Preview e em logs.
Public Function ResumoLayout() As String
    ResumoLayout = "LayoutID: " & pLayoutID & vbCrLf & _
                   "Nome: " & pNomeLayout & vbCrLf & _
                   "Descricao: " & pDescricao & vbCrLf & _
                   "Quantidade de campos: " & QuantidadeDeCampos & vbCrLf & _
                   "Tamanho total da linha: " & TamanhoTotal & " caracteres"
End Function
