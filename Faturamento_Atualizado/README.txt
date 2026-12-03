# Robô de Faturamento — Probus

Automação em Python que fatura no **Probus** os pedidos marcados como **Pendente** na planilha de Expedição (Google Sheets). Ela preenche a transportadora, trata a tela de **Seleção de Adiantamento** e, no fim, marca os pedidos como **Faturado** na planilha.

---

## Como funciona

1. **Lê a planilha** (aba `Expedição`) e separa os pedidos com status `Pendente`.
2. **Valida os IDs** e ignora linhas sem ID numérico ou sem código de transportadora.
3. **Agrupa por transportadora.** Cada execução fatura **só o grupo da transportadora do primeiro pedido pendente**. Os outros grupos ficam `Pendente` para a próxima execução.
4. **No Probus:**
   1. abre *Faturamento p/ Carga* → *Emissão em Lote*;
   2. digita os IDs do grupo separados por vírgula (ex.: `1,2,4,5`) e clica em **Pesquisar**;
   3. clica em **Gerar Docto(s)**;
   4. na tela *Parâmetros para o Faturamento*, desmarca **Usar Transportador do Pedido**, digita o código da transportadora, escolhe a primeira opção dos dois *Resp. Pagto Frete* e clica em **OK**.
5. **Trata as telas de adiantamento**, uma para cada nota gerada. As regras estão mais abaixo.
6. **Clica em OK** na mensagem *Faturamento concluído!* e fecha a *Consulta Processamento de NF-e*.
7. **Atualiza a planilha**: muda o status para `Faturado` e confere se a gravação foi feita.

> A transportadora usada é sempre a **da planilha**. Ela é aplicada a todas as notas do lote e prevalece sobre a que estiver gravada no pedido dentro do Probus.

---

## Arquivos

| Arquivo | Função |
|---|---|
| `faturamento.py` | **Script principal.** Comanda todo o fluxo no Probus. |
| `adiantamento.py` | Trata as telas *Seleção de Adiantamento* e *Datas da Movimentação*: lê os valores por OCR, aplica as regras e clica em Utilizar ou Fechar. |
| `ler_planilhas.py` | Lê os pedidos pendentes e marca os pedidos como Faturado ou ERRO no Google Sheets. |
| `consulta_banco.py` | Consulta opcional dos adiantamentos no Oracle (schema WONDER), usada para comparar com a tela. Fica **desligada** enquanto o SQL tiver marcadores `<...>`. |
| `diagnostico_probus.py` | Ferramenta de diagnóstico: mostra qual controle recebeu o foco na tela de Emissão em Lote. |
| `teste_ocr_adiantamento.py` | Teste isolado do OCR da tela de adiantamento. |
| `credenciais-google.json` | Credencial da conta de serviço do Google. **Não compartilhar e não versionar.** |
| `faturamento.log` | Log de todas as execuções. |
| `debug_ocr/` | Criada automaticamente: guarda as imagens quando uma leitura do OCR falha. |

---

## Requisitos

- **Windows**, com o Probus aberto e logado. A janela principal deve ter o título `Probus`.
- **Python 3.14** (versão usada hoje).
- **Tesseract OCR** instalado em `C:\Program Files\Tesseract-OCR\tesseract.exe`, **com o idioma Português (`por`)**.
- Bibliotecas Python:

```bash
pip install pyautogui pywinauto pywin32 pytesseract pillow gspread google-auth
pip install oracledb   # opcional, só para a consulta ao banco
```

- A conta de serviço do `credenciais-google.json` precisa ter **acesso de edição** à planilha.

### Tela

- As coordenadas foram medidas em **1600×900** e se adaptam proporcionalmente a outras resoluções. Mesmo assim, o mais seguro é rodar em 1600×900, com escala de 100%.
- A sessão do Windows precisa estar **desbloqueada**. Com a tela bloqueada ou a janela do RDP minimizada, nenhuma janela recebe foco e os cliques falham.
- **Não use o mouse nem o teclado** durante a execução.
- Para parar o robô em emergência, leve o mouse para o **canto superior esquerdo** da tela (FAILSAFE do pyautogui).

---

## Planilha

- **ID:** `1pe2ATHztAhnAnJBSx3qUbCWNaFtMvhK8n_pySKHfeWk`
- **Aba:** `Expedição`, com dados a partir da linha 2:

| Coluna | Conteúdo | Exemplo |
|---|---|---|
| A | ID do pedido | `562957` |
| B | Status | `Pendente` → vira `Faturado` (ou `ERRO`) |
| E | Transportadora, terminando em ` - código` | `MATRIZ (NÓS) - 1` |

Pedidos com ID repetido, status diferente de `Pendente` ou transportadora sem o código no final são ignorados.

---

## Como executar

1. Abra o Probus e faça login.
2. Abra um terminal na pasta do projeto e rode:

```bash
python faturamento.py
```

3. Acompanhe pelo terminal ou pelo `faturamento.log`. Cada execução começa com `INICIANDO AUTOMACAO DO FATURAMENTO` e termina com `FIM DA EXECUCAO`.

Para faturar outra transportadora que ficou pendente, rode o script de novo.

---

## Regras da tela de adiantamento

1. A data do adiantamento precisa ser **igual à emissão da nota ou até 10 dias antes** (inclusive).
2. O **Val. Receb.** precisa ser **exatamente igual** ao **Valor do Documento**, centavo por centavo.
3. Adiantamentos **nunca são somados**.
4. O botão **"Utilizar Parcialmente" nunca é usado.**
5. Se nenhum adiantamento atender às regras com segurança, o robô clica em **Fechar**.
6. Se a tela não aparecer, o faturamento segue normalmente.
7. Se houver mais de um adiantamento elegível, ele usa o de **data mais recente**.
8. Se o OCR falhar ou ler só parte de uma linha, ele **não usa** adiantamento.
9. Quando o lote gera várias notas, aparece **uma tela por nota**, e cada nota é avaliada sozinha.

**Conferências de segurança antes de usar um adiantamento:**
- Depois de clicar na linha, o robô tira o mouse da grade, espera a dica (tooltip) do Probus sumir e relê a linha selecionada. Se ler um valor diferente, desiste.
- Confere pela cor azul que **só a linha escolhida** está selecionada.
- Na tela *Datas da Movimentação*, confere a data de recebimento e a emissão, mantém a Data Operação e a Data Crédito sugeridas pelo Probus e clica em **OK**.
- Antes de cada leitura ou clique, verifica se nenhuma outra janela está por cima da tela de adiantamento.

---

## Consulta ao banco (opcional)

O `consulta_banco.py` compara os adiantamentos lidos na tela com os do Oracle e registra no log `VALIDAÇÃO TELA x BANCO: OK` ou `DIVERGÊNCIA`. **Por enquanto, quem decide é a tela**; o banco só é usado para conferência.

Para ativar:

1. No `SQL_ADIANTAMENTOS`, troque os marcadores `<...>` pelos nomes reais da tabela e das colunas.
2. Crie as variáveis de ambiente do Windows (não coloque senha no código):

```
WONDER_DB_USER      = usuario
WONDER_DB_PASSWORD  = senha
WONDER_DB_DSN       = servidor:1521/servico
```

3. Rode `pip install oracledb`.

Se a consulta não estiver configurada ou o banco falhar, a validação é desligada e o faturamento continua normalmente.

---

## Lendo o log

| Mensagem | Significado |
|---|---|
| `Tela de adiantamento nº N do lote` | Início do tratamento de uma nota. |
| `Documento a Quitar: NFE ...` | Nota que está sendo tratada. |
| `Validação linha X ... data válida=... valor exato=...` | Resultado das regras para cada adiantamento. |
| `Linha X \| releitura OK` | A linha selecionada foi conferida. |
| `Clique em Utilizar Adiantamento enviado` | O adiantamento foi usado. |
| `Datas da Movimentação \| emissao_titulo=...` | Datas lidas na tela de confirmação. |
| `Nenhum adiantamento atende...` | Fechou sem usar (comportamento correto pelas regras). |
| `Adiantamentos utilizados neste lote: N` | Resumo do lote. |
| `coberta por outra janela` | Outra janela ficou por cima; o robô cancelou por segurança. |

---

## Problemas comuns

| Sintoma | Causa provável / solução |
|---|---|
| `Probus não encontrado!` | O Probus não está aberto, ou o título da janela não é `Probus`. |
| `Janela de Emissão em Lote não encontrada` | O atalho *Faturamento p/ Carga* mudou de lugar. Confira `COORD_FATURAMENTO_CARGA`. |
| `O Probus não abriu a janela Parâmetros...` | O clique em *Gerar Docto(s)* falhou ou a pesquisa não encontrou os pedidos. Confira se eles estão liberados para faturamento. |
| A tela de adiantamento fica atrás das outras | Feche outras janelas por cima do Probus. O robô tenta trazê-la para frente sozinho. |
| `RELEITURA ... NÃO CONFERE` / `ilegível` | Veja as imagens em `debug_ocr/`. Pode ser uma dica do Probus por cima da linha ou um ajuste de coordenadas. |
| `Tesseract não encontrado` | Instale o Tesseract no caminho padrão, com o idioma Português. |
| Erro ao gravar na planilha | Confira se a conta de serviço tem acesso de edição e se a aba se chama `Expedição`. |

---

## Calibração

As coordenadas ficam no início de cada arquivo:

- `faturamento.py`: `COORD_*`, medidas em tela de 1600×900.
- `adiantamento.py`: `REGIAO_VALOR_DOCUMENTO`, `X_DATA`, `X_VALOR_RECEBIDO`, `Y_INICIO_LINHAS`, `ALTURA_LINHA`, `PONTO_UTILIZAR`, `PONTO_FECHAR` etc., em pixels da janela de adiantamento de **753×449**. Elas se ajustam sozinhas se a janela mudar de tamanho.

Se o Probus for atualizado e mudar o layout das telas, essas coordenadas precisam ser medidas de novo.
