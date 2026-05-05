Option Explicit

'==============================================================================
'  Classe:    clsCampoLayout
'  Projeto:   Conversor TXT Posicional <-> Excel
'  Etapa 2:   Classes de dominio
'
'  Representa UM campo de um layout posicional. E o "tijolo" basico do
'  sistema: um campo conhece sua posicao na linha, seu tamanho, seu tipo
'  e como deve ser preenchido.
'
'  Esta classe NAO acessa abas, NAO le arquivos e NAO formata valores
'  ainda. Esses comportamentos virao em etapas futuras.
'==============================================================================


'------------------------------------------------------------------------------
'  Campos privados
'  Convencao: prefixo "p" para diferenciar do nome da Property publica.
'------------------------------------------------------------------------------
Private pLayoutID      As String
Private pOrdem         As Long
Private pNomeCampo     As String
Private pInicio        As Long
Private pTamanho       As Long
Private pTipo          As String
Private pAlinhamento   As String
Private pPreenchimento As String
Private pFormato       As String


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

' --- Ordem ---
Public Property Get Ordem() As Long
    Ordem = pOrdem
End Property
Public Property Let Ordem(ByVal valor As Long)
    pOrdem = valor
End Property

' --- NomeCampo ---
Public Property Get NomeCampo() As String
    NomeCampo = pNomeCampo
End Property
Public Property Let NomeCampo(ByVal valor As String)
    pNomeCampo = valor
End Property

' --- Inicio (1-based, igual ao Excel) ---
Public Property Get Inicio() As Long
    Inicio = pInicio
End Property
Public Property Let Inicio(ByVal valor As Long)
    pInicio = valor
End Property

' --- Tamanho ---
Public Property Get Tamanho() As Long
    Tamanho = pTamanho
End Property
Public Property Let Tamanho(ByVal valor As Long)
    pTamanho = valor
End Property

' --- Tipo: TEXTO, NUMERO, DECIMAL, DATA ---
' Normalizamos para maiusculas no Set para nao depender da forma como
' o usuario digitou na aba LayoutCampos ("Texto", "texto", "TEXTO" -> "TEXTO").
Public Property Get Tipo() As String
    Tipo = pTipo
End Property
Public Property Let Tipo(ByVal valor As String)
    pTipo = UCase$(Trim$(valor))
End Property

' --- Alinhamento: ESQUERDA, DIREITA ---
Public Property Get Alinhamento() As String
    Alinhamento = pAlinhamento
End Property
Public Property Let Alinhamento(ByVal valor As String)
    pAlinhamento = UCase$(Trim$(valor))
End Property

' --- Preenchimento: ESPACO, ZERO ou um caractere ---
Public Property Get Preenchimento() As String
    Preenchimento = pPreenchimento
End Property
Public Property Let Preenchimento(ByVal valor As String)
    pPreenchimento = UCase$(Trim$(valor))
End Property

' --- Formato: usado por DATA (ex: yyyymmdd) e DECIMAL (numero de casas) ---
Public Property Get Formato() As String
    Formato = pFormato
End Property
Public Property Let Formato(ByVal valor As String)
    pFormato = valor
End Property


'==============================================================================
'  METODOS PUBLICOS
'==============================================================================

' Posicao final do campo na linha (inclusiva).
'   Ex: Inicio=7, Tamanho=40 -> PosicaoFinal=46.
Public Function PosicaoFinal() As Long
    PosicaoFinal = pInicio + pTamanho - 1
End Function

' Descricao amigavel do campo, util para logs e prevista.
'   Ex: "Codigo | posicao 1 ate 6 | tamanho 6 | NUMERO | DIREITA | ZERO"
Public Function DescricaoCampo() As String
    DescricaoCampo = pNomeCampo & _
                     " | posicao " & pInicio & " ate " & PosicaoFinal & _
                     " | tamanho " & pTamanho & _
                     " | " & pTipo & _
                     " | " & pAlinhamento & _
                     " | " & pPreenchimento
End Function

' True se o campo passou em todas as regras de validacao.
Public Function EhValido() As Boolean
    EhValido = (Len(MensagemValidacao()) = 0)
End Function

' Mensagem textual descrevendo o que esta invalido. Vazio = tudo ok.
Public Function MensagemValidacao() As String
    Dim msgs As String

    If Len(Trim$(pNomeCampo)) = 0 Then
        msgs = msgs & "NomeCampo nao pode ser vazio. "
    End If

    If pInicio <= 0 Then
        msgs = msgs & "Inicio deve ser maior que zero. "
    End If

    If pTamanho <= 0 Then
        msgs = msgs & "Tamanho deve ser maior que zero. "
    End If

    If Not TipoValido(pTipo) Then
        msgs = msgs & "Tipo invalido (esperado TEXTO, NUMERO, DECIMAL ou DATA). "
    End If

    If Not AlinhamentoValido(pAlinhamento) Then
        msgs = msgs & "Alinhamento invalido (esperado ESQUERDA ou DIREITA). "
    End If

    If Len(Trim$(pPreenchimento)) = 0 Then
        msgs = msgs & "Preenchimento nao pode ser vazio. "
    End If

    MensagemValidacao = Trim$(msgs)
End Function


'==============================================================================
'  HELPERS PRIVADOS
'==============================================================================

Private Function TipoValido(ByVal tipo As String) As Boolean
    Select Case tipo
        Case "TEXTO", "NUMERO", "DECIMAL", "DATA"
            TipoValido = True
        Case Else
            TipoValido = False
    End Select
End Function

Private Function AlinhamentoValido(ByVal alinhamento As String) As Boolean
    Select Case alinhamento
        Case "ESQUERDA", "DIREITA"
            AlinhamentoValido = True
        Case Else
            AlinhamentoValido = False
    End Select
End Function
