# Análise Detalhada da Macro VBA - Sistema Legado OI

## Visão Geral
Esta macro VBA automatiza a extração de informações de circuitos de telecomunicações do sistema legado da OI (Oi S.A.) através de um emulador de terminal 3270 (HostExplorer). O código navega pelo sistema mainframe, coleta dados de reparos e circuitos, e organiza essas informações em uma planilha Excel.

## Módulo 1 - Sub circuito() - Função Principal

### Inicialização e Configuração de Objetos

```vba
Sub circuito()
On Error Resume Next
```
- **On Error Resume Next**: Ignora erros e continua a execução (pode mascarar problemas)

```vba
Dim Host As Object '* Host Explorer must be running inorder
Dim HE As Object '* to execute this Macro
Set HE = CreateObject("HostExplorer")
Set Host = HE.CurrentHost
```
- **Host**: Objeto para controlar o terminal 3270
- **HE**: Objeto HostExplorer principal
- **Função**: Conecta com o emulador de terminal que acessa o mainframe

### Declaração de Variáveis

```vba
Dim circuito_charac(1 To 2) As String  ' Array para características do circuito
Dim data_hora(1 To 2) As String        ' Array para armazenar data e hora
Dim mensg(1 To 2) As String           ' Array para mensagens do sistema
Dim POSTO As String                   ' Código do posto/localização
Dim ponte(1 To 2) As String          ' Array para informações de ponte
Dim UF As String                     ' Unidade Federativa (estado)
Dim DP As String                     ' Código do despacho/departamento
Dim M60 As String                    ' Mensagem quando atinge limite de 60 msgs
```

```vba
Set oSession = oSystem.ActiveSession  ' Sessão ativa do terminal
Set OSCREEN = oSession.screen         ' Tela da sessão ativa
```

### Configuração da Planilha e Variáveis de Controle

```vba
Sheets("Plan1").Activate              ' Ativa a planilha Plan1
Range("A3").Select                    ' Seleciona célula A3 como ponto inicial
tempo = 30                           ' Tempo em milissegundos para delays
tempo5 = 80                          ' Tempo maior para operações mais lentas
i = 3                               ' Contador de linhas na planilha
P = 0                               ' Contador de registros processados
Cells(1, 3) = P                     ' Exibe contador na célula C1
```

### Navegação Inicial no Sistema

```vba
Do While (Mid(Host.Row(6), 23, 7) <> "A = ATE" And Mid(Host.Row(6), 22, 7) <> "A = ATE")
 Host.runcmd ("PF3")
Loop
```
- **Função**: Navega até encontrar a tela com "A = ATE" na linha 6
- **PF3**: Tecla de função para voltar/sair de telas

```vba
Host.runcmd ("tab")                  ' Pressiona TAB
Host.Keys ("cba")                    ' Digite "cba" (comando ou código)
Host.runcmd ("Enter")                ' Pressiona ENTER
```

### Configuração de Parâmetros de Busca

```vba
UF = " "                            ' Inicializa UF vazio
DP = " "                            ' Inicializa DP vazio  
POSTO = "PARC"                      ' Define posto como "PARC"
DSPC = " "                          ' Inicializa despacho vazio
M60 = ""                            ' Inicializa mensagem M60 vazia
TAMANHO = 0                         ' Tamanho do campo posto
k = 3                               ' Contador para linha da planilha (UF/DP)
h = 1                               ' Contador auxiliar para loops
```

### Posicionamento no Campo de Posto

```vba
Do While (h < 10)                   ' Navega 9 vezes com TAB
 Host.runcmd ("tab")
 h = h + 1
Loop
Host.Keys (POSTO)                   ' Digite o código do posto
TAMANHO = Len(POSTO)                ' Calcula tamanho do posto
If (TAMANHO < 5) Then               ' Se posto tem menos de 5 caracteres
 Host.runcmd ("tab")                ' Avança um campo adicional
End If
```

### Loop Principal de Processamento por UF/DP

```vba
Do While (k < 38)                   ' Processa até linha 37 da planilha
```

#### Leitura de UF e DP da Planilha

```vba
PROX:
UF = Trim(Cells(k, 27))            ' Lê UF da coluna AA (27)
DP = Trim(Cells(k, 28))            ' Lê DP da coluna AB (28)
Host.Keys (UF)                     ' Digite UF no sistema
Host.Keys (DP)                     ' Digite DP no sistema
```

#### Configuração de Parâmetros de Consulta

```vba
VA:
h = 1
Do While (h < 12)                  ' Navega 11 campos com TAB
 Host.runcmd ("tab")
 h = h + 1
Loop
Host.Keys ("1")                    ' Digite "1" 
Host.Keys ("1")                    ' Digite "1" (parâmetros da consulta)
Host.runcmd ("Enter")              ' Executa a consulta
```

#### Tratamento Especial para RJ MOV

```vba
If (UF = "RJ" And DP = "MOV") Then ' Caso especial para Rio de Janeiro MOV
 Host.Keys ("X")                   ' Digite "X" (comando especial)
 Host.runcmd ("Enter")             ' Confirma comando
End If
```

#### Verificação de Resultados da Consulta

```vba
If Mid(Host.Row(1), 2, 50) = "NENHUM ITEM SELECIONADO COM OS DADOS INFORMADOS" Then
 k = k + 1                         ' Avança para próxima UF/DP
 If (k = 38) Then                  ' Se chegou ao final
  GoTo FIM                         ' Termina processamento
 End If
 
 h = 1
 Do While (h < 11)                 ' Volta aos campos de UF/DP
  Host.runcmd ("tab")
  h = h + 1
 Loop
 GoTo PROX                         ' Próxima UF/DP
```

### Loop de Processamento de Circuitos

```vba
Do While (Mid(Host.Row(1), 2, 4) <> "ULTI" And Mid(Host.Row(1), 2, 50) <> "NENHUM ITEM SELECIONADO COM OS DADOS INFORMADOS")
```
**Continua enquanto não encontrar "ULTI" (última página) e houver dados**

#### Processamento de Cada Linha de Circuito

```vba
Y = 7                              ' Linha inicial dos dados (linha 7 da tela)
h = 1
Do While (Y < 20 And Mid(Host.Row(Y), 66, 1) <> "")  ' Processa até linha 19 ou até linha vazia
```

##### Posicionamento do Cursor

```vba
Cells(i, 1).Select                 ' Seleciona célula atual na planilha
n = 7
Do While (Y <> n)                  ' Posiciona cursor na linha Y
 Host.runcmd ("tab")
 n = n + 2                         ' Avança de 2 em 2 (linhas de dados)
Loop
```

##### Extração de Dados Básicos

```vba
Cells(i, 1) = UF                                      ' Coluna A: UF
Cells(1, 3) = P + 1                                   ' Atualiza contador
Cells(i, 2) = Trim(Mid(Host.Row(Y), 7, 4))          ' Coluna B: LOCAL (4 chars da posição 7)
Cells(i, 3) = Trim(Mid(Host.Row(Y), 20, 8))         ' Coluna C: DESIGNAÇÃO (8 chars da posição 20)
Cells(i, 16) = Cells(i, 2) & " " & Cells(i, 3)      ' Coluna P: LOCAL + DESIGNAÇÃO concatenados
```

##### Consulta de Detalhes do Cliente (Comando F)

```vba
Host.Keys ("F")                    ' Comando para ver detalhes do cliente
Host.runcmd ("Enter")

If Mid(Host.Row(8), 14, 7) = "Atencao" Then
 Cells(i, 5) = "CIRCUITO SENDO ACESSO POR OUTRO USUARIO"  ' Registro em uso
 GoTo Segue
Else
 Do While (Mid(Host.Row(7), 4, 15) <> "Nome do Cliente")  ' Navega até tela de cliente
  Host.runcmd ("PF4")             ' PF4 = Próxima tela
  
  ' Verificações de erro/ocupação
  If Mid(Host.Row(6), 11, 5) = "Posto" Then
   Cells(i, 5) = "CIRCUITO SENDO ACESSADO POR OUTRO USUARIO"
   GoTo Segue
  End If
  If Mid(Host.Row(8), 14, 11) = "Atencao !!!" Then
   Cells(i, 5) = "CIRCUITO SENDO ACESSADO POR OUTRO USUARIO"
   GoTo Segue
  End If
 Loop
```

##### Extração de Dados do Cliente

```vba
If Mid(Host.Row(7), 4, 16) = "Nome do Cliente:" Then
 Cells(i, 4) = Trim(Mid(Host.Row(7), 21, 40))        ' Nome do cliente (posição 21-60)
 ' Monta endereço completo concatenando endereço + bairro + cidade
 Cells(i, 5) = Trim(Mid(Host.Row(10), 27, 58)) & " - BAIRRO: " & Trim(Mid(Host.Row(11), 27, 58)) & " - CIDADE: " & Trim(Mid(Host.Row(13), 27, 58))
Else
 Cells(i, 4) = Trim(Mid(Host.Row(7), 27, 40))        ' Nome em posição alternativa
 Cells(i, 5) = Trim(Mid(Host.Row(10), 27, 58)) & " - BAIRRO: " & Trim(Mid(Host.Row(11), 27, 58)) & " - CIDADE: " & Trim(Mid(Host.Row(13), 27, 58))
End If

Segue:
Host.runcmd ("PF3")                ' Volta à tela anterior
```

##### Extração de Produto e Despacho

```vba
Cells(i, 6) = Trim(Mid(Host.Row(Y), 17, 2))          ' Coluna F: PRODUTO (2 chars da posição 17)
DSPC = Trim(Mid(Host.Row(Y), 39, 7))                 ' DESPACHO (7 chars da posição 39)
If DSPC = "" Then
 Cells(i, 7) = "SEM DESPACHO"
Else
 Cells(i, 7) = DSPC                                  ' Coluna G: DESPACHO
End If
```

##### Consulta de Datas (Comando A)

```vba
Host.Keys ("A")                    ' Comando para ver datas/histórico
Host.runcmd ("ENTER")

If Mid(Host.Row(8), 14, 7) = "Atencao" Then
 Cells(i, 8) = "CIRCUITO SENDO ACESSADO POR OUTRO USUARIO"
 Host.runcmd ("PF3")
Else
 Do While (Mid(Host.Row(18), 3, 9) <> "Data/Hora")   ' Navega até tela de datas
  Host.runcmd ("PF4")
 Loop
 Cells(i, 8) = Trim(Mid(Host.Row(18), 29, 19))       ' Coluna H: Data/hora abertura
 Cells(i, 9) = Trim(Mid(Host.Row(19), 29, 19))       ' Coluna I: Data/hora promessa
 Host.runcmd ("PF4")
End If
```

##### Consulta de Dados do Reclamante

```vba
Host.Keys ("A")                    ' Comando A novamente
Host.runcmd ("ENTER")

If Mid(Host.Row(8), 14, 7) = "Atencao" Then
 Cells(i, 8) = "CIRCUITO SENDO ACESSADO POR OUTRO USUARIO"
 Host.runcmd ("PF3")
Else
 Do While (Mid(Host.Row(6), 3, 11) <> "Designacao:")
  Host.runcmd ("PF4")
 Loop
 ' Monta dados do reclamante: nome + contato
 Cells(i, 11) = "Reclamante: " & Trim(Mid(Host.Row(7), 20, 19)) & " - Contato: " & Trim(Mid(Host.Row(7), 61, 15))
 ' Mensagem de abertura concatenando duas linhas
 Cells(i, 12) = Trim(Mid(Host.Row(19), 3, 79)) & Trim(Mid(Host.Row(20), 3, 79))
 Host.runcmd ("PF3")
End If
```

### Consulta de Mensagens (Comando M)

Esta seção é complexa e extrai o histórico de mensagens:

```vba
Host.Keys ("M")                    ' Comando para ver mensagens
Host.runcmd ("Enter")

If Mid(Host.Row(9), 34, 4) = "NOVA" Then
 Cells(i, 13) = "NA"
 Cells(i, 14) = "REPARO SEM MENSAGEM"
 Host.runcmd ("pf3")
 GoTo Eqpto
End If
```

#### Navegação pelo Histórico de Mensagens

```vba
' Vai para a última página de mensagens
Do While (Mid(Host.Row(17), 5, 1) <> " " And Mid(Host.Row(17), 5, 3) <> "060")
 Host.runcmd ("PF8")              ' PF8 = Próxima página
Loop
```

#### Tratamento de Limite de 60 Mensagens

```vba
If Mid(Host.Row(17), 5, 3) = "060" Then
 M60 = "### ATENÇÃO: ATINGIU A MSG 60 ###"  ' Indica limite máximo atingido
 ' ... código para extrair data/hora da mensagem 60
End If
```

#### Extração da Última Mensagem

```vba
Host.Keys ("v")                    ' Comando para visualizar mensagem
Host.runcmd ("Enter")

' Loop complexo para extrair texto da mensagem
Do While (h <> "0")
 If Mid(Host.Row(l), 3, 1) <> "_" Then  ' Se linha não termina com "_"
  ' Lógica para encontrar fim da linha e extrair texto
  Do While (Mid(Host.Row(l), C, 1) <> "_")
   C = C + 1
   If C = 80 Then Exit Do          ' Proteção contra loop infinito
  Loop
  
  ' Extrai texto da mensagem
  mensg(2) = Mid(Host.Row(l), Colum, (C - 3))
  ' Concatena mensagens com separador "++"
  If l <> 11 Then
   mensg(1) = Join(mensg, " ++ ")
  End If
  
  Cells(i, 14) = Cells(i, 14) & M60 & mensg(1)  ' Adiciona à célula
 End If
Loop
```

### Consulta de Equipamento (Comando S)

```vba
Host.Keys ("S")                    ' Comando para ver equipamento/CPE
Host.runcmd ("ENTER")

' Verifica se encontrou modelo do CPE
If Mid(Host.Row(11), 3, 13) = "Modelo do CPE" Then
 Cells(i, 15) = Trim(Mid(Host.Row(11), 30, 50))      ' Extrai modelo do equipamento
 Host.runcmd ("PF3")
Else
 ' Lógica alternativa para encontrar equipamento
 If Mid(Host.Row(6), 34, 4) = "CIRC" Then
  Host.Keys ("C")                  ' Comando C para circuitos
  ' Navega pelos campos com múltiplos TABs
  Host.Keys ("x")                  ' Seleciona opção
  Host.runcmd ("Enter")
 Else
  Cells(i, 15) = "MODELO DO CPE NÃO ENCONTRADO"
 End If
End If
```

### Consulta de Contato (Comando G)

```vba
Host.Keys ("G")                    ' Comando para ver dados de contato
Host.runcmd ("ENTER")

If Mid(Host.Row(9), 3, 7) = "Usuario" Then
 ' Extrai nome e telefone do contato
 Cells(i, 17) = Trim(Mid(Host.Row(10), 22, 22)) & " " & Trim(Mid(Host.Row(10), 51, 13))
 Host.runcmd ("PF3")
Else
 Cells(i, 17) = "CONTATO NÃO ENCONTRADO"
 Host.runcmd ("PF3")
End If
```

### Controle de Loop e Navegação

```vba
Y = Y + 2                          ' Próxima linha de dados (pula linha intermediária)
i = i + 1                          ' Próxima linha da planilha
P = P + 1                          ' Incrementa contador de registros

' Controle de paginação
If (Mid(Host.Row(Y), 66, 1) = "") Then  ' Se chegou ao fim da página
 Host.runcmd ("PF8")               ' Próxima página
 If Mid(Host.Row(1), 2, 6) = "NENHUM" Then
  GoTo NovaUF                      ' Não há mais dados
 End If
 If Mid(Host.Row(1), 2, 6) = "ULTIMA" Then
  Host.runcmd ("PF3")
  GoTo NovaUF                      ' Última página
 End If
End If
```

### Finalização

```vba
NovaUF:
k = k + 1                          ' Próxima UF/DP da planilha
' Reposiciona nos campos de entrada
h = 1
Do While (h < 11)
 Host.runcmd ("tab")
 h = h + 1
Loop

Loop                               ' Volta ao início do loop principal

FIM:
Cells(1, 9) = "Última atualização: " & Now  ' Timestamp da execução
MsgBox " Oi - Simples Assim ! ! ! "         ' Mensagem de conclusão
End Sub
```

## Módulo 20 - Sub Limpar_Conteúdo()

```vba
Sub Limpar_Conteúdo()
Cells(1, 3) = 0                    ' Zera contador
Cells(1, 9) = ""                   ' Limpa timestamp
Range("A3:I400").Select            ' Seleciona dados principais
Selection.ClearContents            ' Limpa conteúdo
Range("K3:Q1000").Select           ' Seleciona dados estendidos
Selection.ClearContents            ' Limpa conteúdo
ActiveWindow.ScrollColumn = 1      ' Volta ao início
Range("A3").Select                 ' Posiciona em A3
End Sub
```

## Módulo 21 - Sub Rollout()

```vba
Sub Rollout()
' Função para navegar horizontalmente na planilha
ActiveWindow.ScrollColumn = 5      ' Rola para coluna 5
ActiveWindow.ScrollColumn = 4      ' Rola para coluna 4  
ActiveWindow.ScrollColumn = 3      ' Rola para coluna 3
ActiveWindow.ScrollColumn = 2      ' Rola para coluna 2
Range("B3").Select                 ' Seleciona célula B3
End Sub
```

## Módulo 4 - Sub Imagem2_Clique()

```vba
Sub Imagem2_Clique()
End Sub                            ' Procedimento vazio (placeholder)
```

## Estrutura de Dados na Planilha

| Coluna | Conteúdo | Descrição |
|--------|----------|-----------|
| A | UF | Unidade Federativa |
| B | LOCAL | Código do local (4 caracteres) |
| C | DESIGNAÇÃO | Designação do circuito (8 caracteres) |
| D | NOME CLIENTE | Nome do cliente/empresa |
| E | ENDEREÇO | Endereço completo (rua + bairro + cidade) |
| F | PRODUTO | Código do produto (2 caracteres) |
| G | DESPACHO | Código do despacho |
| H | DATA ABERTURA | Data e hora de abertura do reparo |
| I | DATA PROMESSA | Data e hora prometida para reparo |
| K | RECLAMANTE | Dados do reclamante e contato |
| L | MENSAGEM ABERTURA | Mensagem inicial do reparo |
| M | DATA ÚLTIMA MSG | Data da última mensagem |
| N | ÚLTIMA MENSAGEM | Conteúdo da última mensagem |
| O | MODELO CPE | Modelo do equipamento CPE |
| P | LOCAL+DESIGNAÇÃO | Concatenação das colunas B e C |
| Q | CONTATO | Dados de contato do cliente |

## Observações Importantes

1. **Dependências**: Requer HostExplorer rodando e conectado ao mainframe
2. **Configuração**: Usa dados de UF/DP das colunas AA e AB da planilha
3. **Robustez**: Código tem tratamento básico de erros mas pode falhar em situações inesperadas
4. **Performance**: Processo sequencial, pode ser lento para grandes volumes
5. **Manutenção**: Código fortemente acoplado à estrutura das telas do sistema legado

## Melhorias Recomendadas

1. Melhor tratamento de erros
2. Logging das operações
3. Validação de dados de entrada
4. Timeouts para operações
5. Modularização do código
6. Documentação de códigos de erro do sistema