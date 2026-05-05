# Conversor TXT Posicional ↔ Excel

> Ferramenta genérica e bidirecional escrita em **VBA** para conversão entre arquivos **TXT posicionais** (largura fixa) e planilhas **Excel** estruturadas.
> Projeto acadêmico desenvolvido para a disciplina de Automação com VBA.

---

## Sobre o projeto

Arquivos posicionais (também chamados de "largura fixa" ou *fixed-width*) ainda são amplamente utilizados em integração entre sistemas: bancos, governo, ERPs e sistemas legados frequentemente entregam ou consomem dados nesse formato. Cada campo ocupa um intervalo pré-definido de colunas na linha, sem separadores.

Esta ferramenta resolve duas necessidades opostas:

- **Importar** arquivos TXT posicionais para uma planilha Excel estruturada.
- **Exportar** dados estruturados em uma planilha Excel para um arquivo TXT posicional.

A grande característica do projeto é que **a ferramenta é genérica**: o layout do arquivo (posições, tamanhos, tipos, alinhamento, preenchimento) é cadastrado em abas próprias da planilha, **não no código VBA**. Isso significa que dar suporte a um novo tipo de arquivo posicional **não exige programação** — basta cadastrar o layout pelo Painel.

---

## Funcionalidades

- Conversão **TXT → Excel** com tipagem automática (TEXTO, NUMERO, DECIMAL, DATA).
- Conversão **Excel → TXT** com formatação posicional rígida e validação de tamanho.
- **Cadastro genérico de layouts** em abas dedicadas — sem hardcoded.
- **Painel operacional** com botões e listas suspensas, para uso por pessoas não-técnicas.
- **Criação assistida** de novos layouts (fluxo guiado por InputBoxes).
- **Validações de dados** nas abas de cadastro (dropdowns para Tipo, Alinhamento, Preenchimento, LayoutID).
- Mensagens de erro claras + log de avisos no Immediate Window.
- Layout de exemplo (`CLI001 - Cadastro de Clientes`) já cadastrado para teste imediato.

---

## Arquitetura

A solução foi construída em camadas, seguindo princípios de separação de responsabilidades:

```
+--------------------------------------------------------------+
|  INTERFACE (sem UserForm)                                    |
|    modPrincipal       - aba Painel + macros operacionais     |
|    modCadastroLayout  - validacoes + criacao guiada          |
+--------------------------------------------------------------+
                             |
+----------------------------v---------------------------------+
|  ORQUESTRACAO                                                |
|    clsConversorTxtExcel - importa TXT -> Excel               |
|    clsConversorExcelTxt - exporta Excel -> TXT               |
+----------------------------+---------------------------------+
                             |
+----------------------------v---------------------------------+
|  DOMINIO                                                     |
|    clsLayout       - representa um layout completo           |
|    clsCampoLayout  - representa UM campo do layout           |
+----------------------------+---------------------------------+
                             |
+----------------------------v---------------------------------+
|  ACESSO A DADOS (planilha)                                   |
|    clsLeitorLayout - le layouts das abas                     |
|    modSetup        - cria a estrutura inicial                |
+--------------------------------------------------------------+
```

### Princípios adotados

- **Layouts são dados, não código.** Adicionar suporte a um novo arquivo não exige editar VBA.
- **Single Responsibility.** Cada classe tem uma responsabilidade clara.
- **Módulos só orquestram.** Eles chamam as classes; não conhecem regras de formatação.
- **Falhar de forma controlada.** Erros geram mensagens claras; avisos vão para o Immediate sem interromper o fluxo.
- **Sem UserForm.** Toda a interface é baseada em planilha — botões são *Shapes* com macros associadas.

---

## Estrutura de arquivos

| Arquivo | Tipo | Descrição |
|---------|------|-----------|
| `Conversor_Posicional.xlsm` | Workbook | Planilha pronta para uso, com módulos e classes já importados |
| `modSetup.bas` | Módulo | Cria a estrutura inicial (abas, layout de exemplo, dados de teste) |
| `modPrincipal.bas` | Módulo | Aba Painel + macros operacionais (Importar, Exportar, Limpar, etc.) |
| `modCadastroLayout.bas` | Módulo | Validações de dados + criação guiada de layouts |
| `modTestes.bas` | Módulo | Macros de teste manual (resultados no Immediate Window) |
| `clsCampoLayout.cls` | Classe | Representa um campo de um layout posicional |
| `clsLayout.cls` | Classe | Representa um layout completo (coleção de campos) |
| `clsLeitorLayout.cls` | Classe | Lê os layouts cadastrados nas abas e retorna objetos `clsLayout` |
| `clsConversorTxtExcel.cls` | Classe | Importa arquivo TXT posicional → aba Dados |
| `clsConversorExcelTxt.cls` | Classe | Exporta aba Dados → arquivo TXT posicional |
| `exemplo_clientes.txt` | Exemplo | Arquivo de teste, 3 linhas × 68 caracteres |

---

## Como instalar

### Opção A — usar a planilha pronta (recomendado)

1. Faça download de `Conversor_Posicional.xlsm`.
2. Abra a planilha no Excel.
3. Habilite as macros quando solicitado (Banner amarelo de segurança).
4. A aba **Painel** já estará pronta para uso.

### Opção B — montar do zero a partir dos módulos

Se preferir montar manualmente em uma planilha nova:

1. Crie uma planilha vazia e salve como `.xlsm`.
2. Abra o editor VBA com `Alt+F11`.
3. Importe os arquivos `.bas` (módulos): **File → Import File** → selecione cada `.bas`.
4. Crie os Class Modules manualmente (Insert → Class Module → renomeie e cole o conteúdo dos `.cls`).
5. No Excel, rode `Alt+F8` → `ConfigurarPlanilhaInicial` → cria as 6 abas base.
6. Rode `ConfigurarPainelOperacional` → cria a aba Painel com botões.

---

## Como usar (operador)

A interface foi desenhada para ser usada por qualquer pessoa do operacional, sem conhecimento de VBA.

### Importar um arquivo TXT

1. Vá para a aba **Painel**.
2. Selecione o **Layout ativo** na lista suspensa (ex: `CLI001`).
3. Clique em **Importar TXT** → selecione o arquivo `.txt`.
4. Aguarde a confirmação (MsgBox + status atualizado).
5. Os dados aparecem na aba **Dados**.

### Exportar para TXT

1. Preencha a aba **Dados** com os registros desejados.
2. Vá para a aba **Painel**.
3. Selecione o **Layout ativo**.
4. Clique em **Exportar TXT** → escolha onde salvar.
5. Confirme o resultado.

### Cadastrar um novo layout

1. Na aba **Painel**, clique em **Novo Layout**.
2. Informe o `LayoutID`, o nome amigável e a descrição (3 InputBoxes).
3. Você é levado automaticamente à aba **LayoutCampos** para cadastrar os campos.
4. Para cada campo, preencha as colunas usando as **listas suspensas** (Tipo, Alinhamento, Preenchimento).
5. Volte ao Painel — o novo layout já aparece na lista suspensa.

---

## Layout de exemplo

| Ordem | NomeCampo | Inicio | Tamanho | Tipo | Alinhamento | Preenchimento | Formato |
|------:|-----------|-------:|--------:|------|-------------|---------------|---------|
| 1 | Codigo | 1 | 6 | NUMERO | DIREITA | ZERO | |
| 2 | Nome | 7 | 40 | TEXTO | ESQUERDA | ESPACO | |
| 3 | DataNascimento | 47 | 8 | DATA | DIREITA | ZERO | yyyymmdd |
| 4 | Salario | 55 | 12 | DECIMAL | DIREITA | ZERO | 2 |
| 5 | UF | 67 | 2 | TEXTO | ESQUERDA | ESPACO | |

**Tamanho total:** 68 caracteres por linha.

Exemplo de uma linha do TXT correspondente:

```
000001JOAO DA SILVA                           19900515000000350050SP
```

---

## Tipos suportados

| Tipo | Descrição | Uso típico de Formato |
|------|-----------|-----------------------|
| `TEXTO` | Texto livre | (vazio) |
| `NUMERO` | Inteiro | (vazio) |
| `DECIMAL` | Número com casas decimais | número de casas (ex: `2`) |
| `DATA` | Data | máscara (ex: `yyyymmdd`, `ddmmyyyy`) |

| Alinhamento | Uso típico |
|-------------|------------|
| `ESQUERDA` | TEXTO |
| `DIREITA` | NUMERO, DECIMAL, DATA |

| Preenchimento | Uso típico |
|---------------|------------|
| `ESPACO` | TEXTO |
| `ZERO` | NUMERO, DECIMAL, DATA |

---

## Roadmap (melhorias futuras)

- Logger estruturado em aba `Log` com níveis (INFO/AVISO/ERRO).
- Tela de **Preview** antes de confirmar a importação/exportação.
- Validação prévia do layout (detectar sobreposição de campos, "buracos" no posicional).
- Suporte a múltiplos formatos de data simultaneamente.
- Importação em lote (vários arquivos de uma vez).
- Auto-update da info no Painel via `Worksheet_Change` (sem precisar clicar).

---

## Tecnologias

- **VBA** (Visual Basic for Applications) — toda a lógica.
- **Excel** — interface, armazenamento de layouts e dados.
- **Programação Orientada a Objetos** via Class Modules.

---

## Estrutura conceitual em camadas

```
Apresentação    → Painel (Shapes + macros)
Orquestração    → Conversores (TXT↔Excel)
Domínio         → Layout, CampoLayout
Acesso a dados  → LeitorLayout, Setup
```

---

## Autor

**Douglas Celestino**

Projeto acadêmico — Automação com VBA
