# Documentação da Migração da Macro VBA (Excel) para Script .VBS com HostExplorer

## ✅ Objetivo Geral

Migrar e simular o fluxo da macro original do Excel (chamada `circuito`) para um script externo `.vbs`, mantendo a interação com o terminal TN3270 via HostExplorer. O objetivo é reproduzir fielmente o comportamento da macro, substituindo a dependência do Excel.

---

## 📅 Etapas Implementadas Até Agora

### 1. Conexão com HostExplorer via VBScript

**Script:** `hostexplorer_test.vbs`

```vbscript
Set HE = CreateObject("HostExplorer")
Set Host = HE.CurrentHost
linhaTexto = Host.Row(6)
MsgBox "Linha 6 do terminal: " & linhaTexto
```

**Resultado:** Sucesso. Conectou, leu a linha 6 e exibiu o conteúdo corretamente (`ATENCAO !!!!`).

---

### 2. Navegação básica: Envio de opção "3"

**Script:** `hostexplorer_teste_opcao.vbs`

Fluxo:

* Lê linha 6
* Envia `Tab`
* Digita `3`
* Envia `Enter`
* Lê linhas 1 e 6 novamente

**Problema identificado:** comando `Enter` pode ser executado cedo demais. Ajustado com `Sleep`.

---

### 3. Simulação do início da macro `circuito`

**Script:** `hostexplorer_simular_inicio.vbs`

Fluxo implementado:

1. Repetidamente envia `PF3` até `Host.Row(6)` conter `A = ATE` ou `A = ATENDIMENTO`
2. Envia `Tab`, digita `cba` e `Enter`
3. Verifica se a tela avanaça para a interface onde se insere "PARC", UF, etc.

**Status:** Comando `cba` enviado com sucesso. Tela correta foi alcançada ("ADMINISTRACAO DE SERVICOS E REPAROS").

---

## ⚖️ Comparativo: Excel x .VBS

| Componente       | Macro Excel VBA                | Script .VBS                             |
| ---------------- | ------------------------------ | --------------------------------------- |
| HostExplorer OLE | `CreateObject("HostExplorer")` | Idem                                    |
| Comando de Tela  | `Host.runcmd("PF3")`, `Keys()` | Idem                                    |
| Leitura de Tela  | `Mid(Host.Row(...))`           | Idem                                    |
| Espera           | `tempo = 30` (manual)          | `WScript.Sleep(ms)`                     |
| Entrada Excel    | `Cells(k, col)`                | Substituir por array ou arquivo externo |
| Saída de dados   | `Cells(i, j)`                  | Pode ser `arquivo .csv`                 |

---

## ✅ Próximo Passo Planejado

Implementar o próximo trecho da macro:

* Digitar `PARC` no campo de "Posto"
* Enviar UF e DP (exemplo: `RJ`, `MOV`)
* Pressionar `Enter`
* Validar tela com `Host.Row(1)` ou mensagem `"NENHUM ITEM"`

---

## ⚙ Ferramentas e Requisitos

* HostExplorer instalado e configurado
* Sessão TN3270 conectada
* Scripts `.vbs` executados pelo `wscript.exe`
* Excel não mais necessário (a menos para apoio ou leitura de dados externos)

---

## 📊 Objetivo Final

Reproduzir toda a macro `circuito` original via `.vbs`, com:

* Entrada: lista de UF/DP (manual ou via arquivo externo)
* Saída: arquivo `.csv` com resultados
* Total independência do Excel

---
