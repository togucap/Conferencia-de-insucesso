# Regras de negócio — prazo de devolução pelo tracking Intelipost

Como o **Controle de Insucessos** decide se um pedido ainda está **dentro do prazo de devolução** (pode ser recebido) ou **fora do prazo** ("Não Receber").
O código correspondente está em [`PrazoDevolucao.gs`](PrazoDevolucao.gs) (mesma pasta), extraído de `Conferencia_Insucesso/Tracking.gs`.

## 1. Resumo da regra

> Um pedido está **fora do prazo** quando, entre o dia da **primeira ocorrência de devolução** no tracking e o **dia de referência**, passaram **mais de 35 dias de calendário**.
> Com 35 dias ou menos, está dentro do prazo. Sem ocorrência de devolução, ou sem tracking, não há prazo a contar e o pedido pode ser recebido.

| Situação | Condição | Resultado ("Avaliação") |
|---|---|---|
| `NAO_RECEBER` | tem devolução **e** dias > 35 | **Não Receber** |
| `PRAZO_OK` | tem devolução **e** dias ≤ 35 | **Receber** |
| `SEM_DEVOLUCAO` | tem tracking, mas nenhuma ocorrência de devolução | **Receber** |
| `SEM_TRACKING` | o pedido não está em nenhuma planilha de tracking | **Receber (sem tracking)** |

## 2. De onde vem o tracking

- **Local:** drive partilhado do Google Drive `0AP8TY_KkFeD0Uk9PVA`, incluindo subpastas (até 5 níveis).
- **Ficheiros lidos:** só **planilhas Google**. Ficheiros `.json`, `.xlsx` e outros são ignorados. Todas as abas de cada planilha são lidas.
- **Colunas de cada aba:** `Número do Pedido | Coordenadas Maps | Payload JSON 1 | Payload JSON 2 | …`
  - O JSON da Intelipost é grande e fica **partido** pelas colunas "Payload JSON n". O texto completo é a junção dessas colunas **pela ordem do número n** (1, 2, …, 10), independentemente da ordem em que aparecem na planilha.
  - Abas sem a coluna "Número do Pedido" ou sem "Payload JSON 1" são ignoradas.
  - Linhas com JSON inválido ou incompleto são ignoradas e não travam a leitura.
- **Chave de busca:** o **número do pedido**. O valor da planilha é comparado sem espaços nas pontas e sem o ".0" que o Sheets acrescenta a números (`49184423.0` = `49184423`).
- **Pedido em várias linhas ou planilhas:** vale o JSON com o campo `modified` **mais recente**.

## 3. O que conta como ocorrência de devolução

Cada volume do pedido (`content.shipment_order_volume_array[]`) tem um histórico de ocorrências (`shipment_order_volume_state_history_array[]`). Em cada ocorrência são analisados **apenas** três textos:

- `provider_message` (mensagem da transportadora);
- `shipment_volume_micro_state.name`;
- `shipment_volume_micro_state.default_name`.

A comparação ignora acentos e maiúsculas/minúsculas, e basta o texto aparecer **dentro** da ocorrência. Uma ocorrência é de devolução se contiver:

1. um destes padrões:
   - `Carga devolvida ao remetente`
   - `DEVOLUCAO - ENTRADA FILIAL`
   - `DEVOLUÇÃO AUTORIZADA`
   - `Devolver - Destinatário ausente`
   - `Devolver - Destinatário não localizado`
   - `DEVOLVIDO`
   - `EM DEVOLUCAO` / `EM DEVOLUÇÃO`
2. **ou** qualquer palavra com o radical **"devolu"** ou **"devolv"** (devolução, devolvido, devolvida, devolver…).

**Fica de fora de propósito:** o campo `description` do micro-estado (e o `esprinter_message`). Exemplo: a descrição da ocorrência de recusa diz *"…será feita uma re-tentativa **ou devolução**"*, o que trata a devolução como hipótese e não como fato. Contá-la marcaria pedidos que não foram devolvidos.

**Data da ocorrência:** `event_date` (ou `event_date_iso`); se faltar, `created` (ou `created_iso`).

## 4. Qual data de devolução conta

Conta a **primeira** ocorrência de devolução, a **mais antiga** de todos os volumes do pedido. Ocorrências posteriores (por exemplo, "DEVOLVIDO" dias depois de "EM DEVOLUÇÃO") não reiniciam o prazo.

## 5. Dia de referência

O prazo é contado **até ao dia de referência**, que depende de onde a verificação acontece no sistema:

| Onde | Dia de referência |
|---|---|
| **Cruzamento de NFs** (criação da base/carga) | o **dia em que a base é criada** (hoje), **não** a data escrita no nome da aba |
| **Etiqueta bipada fora da malha que existe noutra carga** (motor automático) | a **data de criação da carga atual**, onde a mercadoria chegou |
| **Tela "Produtos fora da malha"** (Pedido/NF informados pelo operador) | a **data de criação da carga atual** |
| Cargas antigas, criadas antes de o sistema guardar a data de criação | a data do **nome da aba** (dd-mm-aaaa) |

Motivo: uma mercadoria prometida numa carga passada, com o prazo OK naquela altura, pode só chegar numa carga futura, quando o prazo já não está OK. O que importa é a data em que **esta** carga foi criada.

## 6. Como se contam os dias

- **Dias de calendário**, no fuso de **São Paulo** (UTC−3). Não se contam horas: `dias = dia(referência) − dia(1.ª devolução)`.
- **Limite: 35 dias.** 35 dias exatos ainda estão **dentro** do prazo; a partir de 36, **fora**.

Exemplos com a 1.ª devolução em **04/08/2026 13:56**:

| Dia de referência | Dias | Resultado |
|---|---|---|
| 08/09/2026 23:30 | 35 | Dentro do prazo → **Receber** |
| 09/09/2026 00:10 | 36 | Fora do prazo → **Não Receber** |
| 29/09/2026 | 56 | Fora do prazo → **Não Receber** |
| 06/10/2026 | 63 | Fora do prazo → **Não Receber** |

## 7. Conferência da NF (só quando a NF é informada)

Na tela "Produtos fora da malha", o operador informa o **Pedido** e a **NF**. A busca é feita pelo pedido, e a NF é comparada com as notas que vêm no próprio JSON (`shipment_order_volume_invoice.invoice_number` de cada volume), ignorando zeros à esquerda.

- **Confere:** nada a acrescentar.
- **Não confere:** o prazo é avaliado mesmo assim, mas o motivo ganha o aviso *"ATENÇÃO: a NF informada não consta no tracking deste pedido (NFs: …)"*. Serve para apanhar erros de digitação no pedido.

## 8. Falhas e casos-limite

| Caso | Comportamento |
|---|---|
| Sem acesso ao drive de tracking | nada é decidido nem gravado; o sistema volta a tentar mais tarde (ao abrir a carga ou num novo cruzamento) |
| Planilha que não abre | é ignorada; as outras continuam a ser lidas |
| JSON partido/inválido | a linha é ignorada (o pedido pode cair em "sem tracking") |
| Pedido sem tracking | **Receber (sem tracking)**: não há prazo a contar |
| Tracking sem devolução | **Receber**: o pedido não está em devolução |

## 9. Como o resultado é usado no Controle de Insucessos

- **Cruzamento de NFs:** os pedidos **fora do prazo** recebem **"Não Receber"** na coluna **"Avaliação"** em **todas as linhas do pedido**. Pedidos dentro do prazo, sem devolução ou sem tracking não são marcados na carga e aparecem só no resumo (tela e e-mail).
- **Bipagem:** um pedido com "Não Receber" fica **bloqueado inteiro**. Qualquer volume dele que for bipado dá "NÃO RECEBER" e deve ser separado.
- **Fora da malha** (motor automático e tela "Produtos fora da malha"): o resultado fica **sempre** gravado na "Avaliação" da linha da divergência ("Não Receber", "Receber" ou "Receber (sem tracking)"), com o **motivo** numa nota da célula. Assim o tracking não é consultado outra vez sempre que a carga é aberta. No painel "Divergências (fora da carga)", "Não Receber" aparece a vermelho e "Receber" a verde.
- **E-mail da carga:** card "Não Receber (produtos)".
- **Cache:** nas verificações fora da malha, o resultado de cada pedido fica 20 minutos em cache. A confirmação manual na tela "Produtos fora da malha" ignora o cache e lê sempre o tracking atual. O cruzamento de NFs lê o tracking na hora, sem este cache.

## 10. Parâmetros (`PRAZO_CONFIG` em `PrazoDevolucao.gs`)

| Parâmetro | Valor | O que controla |
|---|---|---|
| `PASTA_ID` | `0AP8TY_KkFeD0Uk9PVA` | drive/pasta das planilhas de tracking |
| `INCLUIR_SUBPASTAS` / `NIVEIS_SUBPASTAS` | `true` / `5` | leitura das subpastas |
| `CABECALHO_PEDIDO` | `Número do Pedido` | coluna da chave |
| `PREFIXO_PAYLOAD` | `Payload JSON` | colunas que formam o JSON |
| `PRAZO_DEVOLUCAO_DIAS` | `35` | limite em dias de calendário |
| `PADROES_DEVOLUCAO` / `RADICAIS_DEVOLUCAO` | ver secção 3 | o que conta como devolução |
| `FUSO_MS` | UTC−3 | fuso do dia civil (São Paulo) |
| `CACHE_SEGUNDOS` | `1200` | cache por pedido (0 desliga) |

## Anexo — regra relacionada: "Recusa de Entrega" (não faz parte do prazo)

O mesmo tracking alimenta outra regra, que **não** decide o recebimento e por isso não está em `PrazoDevolucao.gs`. Se houver uma ocorrência com `RECUSA POR DESACORDO COM PRECO DO FRETE` ou `CARGA RECUSADA PELO DESTINATARIO`, e a **primeira recusa** for **até** à data de promessa de entrega ao cliente (`estimated_delivery_date`, inclusive), a coluna **"Avaliação transportes"** recebe **"Recusa de Entrega"**. Caso contrário, fica em branco.
