# Contexto do Projeto: Financeiro Pessoal (substitui o Organizze)

> criado pelo claude

Este arquivo descreve o projeto para que o Claude trabalhe com contexto completo, sem precisar re-explicar a cada conversa. **Deve ser atualizado a cada alteração no projeto** (código, planilha, regras, decisões).

## 1. Visão geral

Sistema de gestão financeira pessoal do Alessandro (desenvolvedor e usuário), em colaboração próxima com o Claude. Três peças:

1. **Pipeline Python de importação e classificação** (`importar.py`): em produção.
2. **Formulário web de lançamento manual** (`index.html`): em produção, no GitHub Pages.
3. **Planilha Excel de carteira de investimentos B3**: entregue. **Não está neste repositório** (o `.xlsx` e o script que o gera ficam fora de `D:\financeiro`).

## 2. Estrutura do repositório

```
D:\financeiro\
├── importar.py        ← script principal (único código Python)
├── index.html         ← formulário "Novo Lançamento" (GitHub Pages)
├── CONTEXTO.md        ← este arquivo
├── README.md          ← só o título
├── .gitignore
├── credenciais.json   ← chave da Service Account (NUNCA versionar/expor)
├── entrada/           ← arquivos a importar (fora do git)
└── processados/       ← arquivos já importados (fora do git)
```

- Repositório: `github.com/alessandro-camara/financeiro`, branch `main`.
- `.gitignore` exclui: `credenciais.json`, `entrada/`, `processados/`, `__pycache__/`, `*.pyc`. Extratos e faturas reais nunca vão para o git.
- Não há testes automatizados. Execução manual: `python importar.py`.

## 3. Pipeline de importação (`importar.py`)

### Fluxo do `main()`

1. Lista arquivos em `entrada/` (`.ofx`, `.qfx`, `.csv`, `.txt`, `.pdf`, `.xls`, `.xlsx`).
2. Conecta ao Google Sheets via **Service Account** (`credenciais.json`) e abre a planilha **pelo nome** `"2026 Meu Orçamento"` (`gc.open`).
3. Carrega da planilha: estrutura de categorias ("Resumo Anual"), regras ("Categorias"), rateios ("Rateio") e classificações manuais ("Lançamentos Manuais").
4. Lê e parseia todos os arquivos.
5. Remove lançamentos de pagamento de fatura (`IGNORAR_MEMO`: "PAGAMENTO EFETUADO", "PAGAMENTO FAT"), para não duplicar com a fatura do cartão.
6. Agrupa por mês (`YYYY-MM`) e, para cada mês, cria a aba se não existir, deduplica, aplica rateio, classifica, atualiza linhas existentes e insere as novas.
7. Move os arquivos lidos para `processados/` com prefixo de timestamp `YYYYMMDD_HHMMSS_`.
8. Imprime resumo: importados, protegidos e quantos ficaram "A classificar".

### Formatos e parsers

O tipo é decidido pela **extensão**; a **origem (conta)** é decidida pelo **nome do arquivo** (`origem_pelo_nome`).

| Extensão | Parser | Uso real | Origem gravada |
|---|---|---|---|
| `.ofx` / `.qfx` | `parse_ofx` | Extrato conta corrente Itaú | sempre `Conta Corrente Itaú` (fixo no parser) |
| `.csv` | `parse_csv_cartao` | Faturas de cartão (Itaú e Pão de Açúcar) | pelo nome do arquivo |
| `.xls` | `parse_xls_itau` | Fatura cartão Itaú | pelo nome do arquivo |
| `.xlsx` | `parse_xlsx_pao_acucar` | Fatura Pão de Açúcar | pelo nome do arquivo |
| `.pdf` | `parse_pdf_naja` | Relatório da Naja (ver abaixo) | `Naja` |

Detalhes:
- **Origem pelo nome** (`origem_pelo_nome`), nesta ordem:
  1. Final do cartão no nome (`final 0493`) → tabela `CARTOES_FINAL` (`0493` → `Fatura Itaú`, `3373` → `Fatura Pão de Açúcar`).
  2. Palavras-chave: "extrato"/"conta corrente" → `Conta Corrente Itaú`; "acucar" → `Fatura Pão de Açúcar`; "itau" → `Fatura Itaú`; também prevê Nubank, Bradesco, Santander, Inter, C6, XP.
  3. Só "fatura" → `Fatura (<nome do arquivo>)`; senão `Outros`.
- **Origem pelo conteúdo** (`origem_pelo_conteudo`, só XLSX e XLS): lê as linhas antes da tabela de lançamentos e procura o nome do cartão (`CARTOES_TEXTO`: "Pão De Açúcar" → `Fatura Pão de Açúcar`; "Personnalite"/"Itaú" → `Fatura Itaú`) ou o final do cartão. **Tem prioridade sobre o nome do arquivo.**
- **Layout atual do Itaú (desde set/2026):** XLSX chamado `fatura-paga-final <final>-<mes><ano>.xlsx`, mesmo layout para os dois cartões (Itaú e Pão de Açúcar). Cabeçalho com o nome do cartão; tabela `Data | Lançamento | Parcelamento | Valor` a partir da coluna B. Lido por `parse_xlsx_pao_acucar` (o nome do parser é histórico; serve para os dois).
- **Mês de referência da fatura** (`mes_referencia_arquivo` + `ajustar_mes`): extraído do nome do arquivo (ex.: "fatura itau maio", "outubro2026" — o ano pode vir grudado no mês). Sem ano no nome, usa o ano atual. Lançamentos com data anterior ao mês da fatura (compras do mês anterior, parcelas) são movidos para o **dia 1 do mês da fatura** — intencional: a despesa deve cair no mês do pagamento. A data real fica em `data_original` (não é gravada na planilha; serve só para casar com os Lançamentos Manuais).
- Faturas: valores positivos viram despesa (negativo); estornos são importados; linhas de pagamento da fatura anterior são ignoradas (`PAGAMENTOS_FATURA_CARTAO`: "PAGAMENTO EFETUADO", "PAGAMENTO COM SALDO", "PAYMENT", "PGTO FAT"), porque o pagamento já aparece no extrato da conta como "FATURA PAGA …" (Transferência).
- **Para cadastrar um cartão novo:** adicionar o final em `CARTOES_FINAL` e/ou um trecho do nome em `CARTOES_TEXTO`.

### Relatório da Naja (PDF, Fortes AG)

- PDF de **Fechamento de Conta Financeira** da Naja (empresa do Alessandro), ex.: `PROLABORE_MAI.2026_Alessandro.pdf`.
- **Inversão de sinal:** o relatório é da perspectiva da empresa. Saída da empresa = **receita** pessoal; entrada na empresa = **despesa** pessoal.
- Só importa lançamentos contábeis `L-`; ignora transferências `T-`.
- Data mínima fixa: **01/01/2026** (`data_minima`).
- O relatório é **cumulativo** (cada PDF traz o ano inteiro), por isso a deduplicação é essencial.
- A linha `Obs:` é concatenada à descrição. Para a deduplicação usa-se `descricao_dedup`, que remove referências de mês/ano do Obs (ex.: "Abril/2026"), porque a Naja às vezes corrige esse texto entre relatórios.

### Deduplicação (`chave_dedup`)

- OFX: `FITID:<fitid>`.
- Demais: `HASH:` + MD5 de `data | descrição (maiúscula) | valor com sinal`. Para a Naja, usa `descricao_dedup`.
- A chave fica gravada na coluna J (`_chave_dedup`) da aba mensal.
- Se a chave já existe: a linha é **reclassificada** (colunas D–H), a menos que esteja protegida pelo usuário.
- Linhas sem chave na coluna J têm o hash recalculado a partir de Data/Descrição/Valor da planilha.

### Classificação (`classificar`) — a primeira que casar vence

0. **Transferências fixas** (`TRANSFERENCIAS_MEMO` no código): "FATURA PAGA" → grupo `TRANSFERÊNCIAS`.
1. **Lançamentos Manuais:** lookup por `(data, valor absoluto, conta)` na aba "Lançamentos Manuais". A conta precisa ser **idêntica** à origem gravada pelo script. Nomes antigos são traduzidos por `ALIASES_CONTA` (hoje: `Cartão Itaú` → `Fatura Itaú`). Em faturas, tenta primeiro a **data real da compra** (`data_original`) e depois a data ajustada (dia 1 do mês da fatura) — o lançamento manual é feito com a data real.
2. **Regras da aba "Categorias":** match **exato** da descrição primeiro, depois "**contém**". Avisa se o par categoria/subcategoria não existe no "Resumo Anual".
3. **IA (Anthropic):** só roda se `ANTHROPIC_KEY` estiver preenchida no script. **Hoje está vazia**, então cai em `A classificar`.

Coluna "Classificado por" recebe `Regra`, `Lançamento Manual` ou `IA`.

**Proteção:** se "Classificado por" for `eu`, `manual`, `meu`, `usuario` ou `usuário`, o script **nunca sobrescreve** a linha.

### Rateio (`aplicar_rateio`)

- Aplicado **antes** da classificação normal.
- Aba "Rateio": `Início | Palavra-chave | Grupo | Categoria | Subcategoria | Valor`.
- Casa se a descrição **começa com** a palavra-chave e `Início <= data`; usa o conjunto de linhas com a maior data de início.
- Linhas com Valor fixo recebem esse valor; a linha sem valor recebe o resto. Se todas tiverem valor fixo e sobrar diferença, cria linha extra "A classificar".
- Cada parte recebe chave `<chave>_0`, `<chave>_1`, …

### Escrita no Sheets

- Sempre em lote: `append_rows` para novos, `batch_update` para atualizações (nunca linha a linha, para evitar erro 429 de quota).
- Novas linhas são ordenadas por data antes de inserir.
- Valor é gravado em **absoluto**; o sentido fica na coluna Tipo (Grupo da regra; fallback `RECEITAS`/`DESPESAS` pelo sinal).

## 4. Planilha Google Sheets "2026 Meu Orçamento"

- ID: `12MFwEzwk64oOHXgnln55T3JEx1bSgqlMt5TXkc52c-Y` (usado no `index.html`; o script abre pelo nome).

| Aba | Papel | Estrutura |
|---|---|---|
| **Resumo Anual** | Define categorias/subcategorias válidas | Col A preenchida + B vazia = categoria; A vazia + B preenchida = subcategoria. Dados a partir da linha 3. |
| **Categorias** | Regras de classificação | `Palavra-chave | Grupo | Categoria | Subcategoria | Observações` (todas ativas) |
| **Rateio** | Divisão de lançamentos | ver seção 3 |
| **Lançamentos Manuais** | Preenchida pelo `index.html`; usada **só como fonte de classificação**, nunca importada como lançamento | `Data | Descrição | Valor | Tipo | Conta | Categoria | Subcategoria | Classificado por | … ` |
| **`YYYY-MM`** (uma por mês) | Lançamentos importados; criada automaticamente | `Data | Descrição | Valor | Tipo | Origem | Categoria | Subcategoria | Classificado por | Projeto | _chave_dedup` |

- Coluna **Projeto** (I) é preenchida manualmente; o script não mexe.

## 5. Formulário de lançamento manual (`index.html`)

- Página estática "Novo Lançamento" no **GitHub Pages** (`https://alessandro-camara.github.io`).
- Login com **Google Identity Services** (botão GIS + `google.accounts.oauth2.initTokenClient`), sem redirect URI.
- Client ID OAuth: `731723206668-a706ed6o0qeem8sji6ksee59rlhejahi.apps.googleusercontent.com`. Escopo: `spreadsheets`.
- Grava **direto na Sheets API** (`values:append`) na aba "Lançamentos Manuais", com o **token OAuth do próprio usuário** (não usa Apps Script nem Service Account).
- Linha gravada: `[data dd/mm/aaaa, descrição, valor, tipo, conta, categoria, subcategoria, "Lançamento Manual", "", ""]`.
- Contas disponíveis no select (valor gravado → rótulo exibido): `Conta Corrente Itaú` → "Banco Itaú", `Fatura Itaú` → "Cartão Itaú", `Fatura Pão de Açúcar` → "Cartão Pão Açúcar". **Os valores gravados devem ser idênticos às origens do `importar.py`.**
- Credenciais no Google Cloud Console. Se o app OAuth estiver em modo "Testing", o e-mail do Alessandro precisa estar na lista de usuários de teste.

## 6. Planilha de carteira de investimentos B3 (fora deste repositório)

**Status:** completo, entregue como `.xlsx`.

- Workbook com **10 abas**, construído em Python com `openpyxl`; ~**4.300 fórmulas**, validado com zero erros.
- Patrimônio total conferido contra o relatório de posição da B3.
- Atualização mensal por **copiar/colar** das exportações da B3 (Movimentação + Posição) nas abas de importação dedicadas.
- Abas incluem: Importar B3, Histórico Mensal, Resumo, Previdência, entre outras. Cobre Ações, FIIs, Renda Fixa, Previdência e histórico de transações.

### Restrições técnicas (xlsx/openpyxl)

- `MAXIFS` / `MINIFS` **não são suportados**. Usar `SUMPRODUCT` / `IF` / `MAX` em fórmula matricial.
- Locale pt-BR: formato de data **`"MM/AAAA"`**, nunca `"MM/YYYY"` (já causou bug nos filtros de Importar B3, Histórico Mensal e Resumo — corrigido).
- A aba **Previdência** exige "congelar" o snapshot no fim do mês (colar como valores), pois a B3 não fornece esses dados. Se esquecido, perde-se o histórico do mês. Risco de design conhecido.

## 7. Princípios de design

- **Minimizar entrada manual:** importações devem ser "colar e atualizar", não reconstruir.
- **Dados reais como fonte de verdade** (validar contra extratos e posições reais).
- **Disciplina de escopo:** preferir adiar funcionalidades a perder o ritmo.

## 8. Stack e ferramentas

- **Python:** `gspread` (obrigatório), `pdfplumber` (PDF Naja), `xlrd` (XLS Itaú), `openpyxl` (XLSX e planilha B3), `anthropic` (opcional, IA desligada).
- **Google:** Sheets API, Identity Services/OAuth, Service Account, Cloud Console.
- **Hospedagem:** GitHub Pages.

## 9. Como o Claude deve trabalhar neste projeto

- Responder em **português do Brasil**.
- **Atualizar este CONTEXTO.md a cada alteração** no projeto.
- Antes de mudar regras de classificação, deduplicação ou nomes de origem/conta, considerar o impacto nos dados já gravados (a chave de dedup e o lookup manual dependem desses valores).
- Nunca ler, exibir ou versionar `credenciais.json`; nunca commitar `entrada/` ou `processados/`.
- Não gravar linha a linha no Sheets; sempre em lote.
- Para inspecionar a planilha do Drive com várias abas: exportar como `.xlsx` (`exportMimeType: application/vnd.openxmlformats-officedocument.spreadsheetml.sheet`), decodificar o base64 e abrir com `openpyxl` (`data_only=True`). A leitura simples retorna só a primeira aba.
- Validar entregas contra dados reais (extratos, relatório B3).
- Todo documento criado pelo Claude deve incluir a nota "criado pelo claude".

## 10. Problemas conhecidos

- **`.xlsx` sempre lido pelo mesmo parser:** funciona porque o Itaú usa o mesmo layout para os dois cartões; se surgir um XLSX com layout diferente, será lido errado.
- **Compras idênticas compartilham a chave de dedup:** duas compras no mesmo dia, mesma descrição e mesmo valor (ex.: 4× "Divino Fogao" 22,80 em 14/09/2026) geram o mesmo hash. Como a chave usa a data **ajustada**, compras iguais em dias diferentes do mês anterior também colidem (ex.: "Condominio Civil" 14,00 em 30/10 e 31/10 → ambas 01/11). Na importação inicial todas entram; numa **reimportação** só a última linha do grupo é atualizada (as outras ficam com classificação/origem antigas). Também significa que, se uma fatura nova trouxer uma compra idêntica a uma já gravada, ela não entra.
- **Ano errado no nome do arquivo vira aba errada:** o script confia no ano do nome da fatura. Um nome com ano errado (ex.: "julho de 2027") joga todas as compras para outro ano e cria a aba correspondente. Não há validação contra datas no futuro.
- Outras abas existentes não documentadas aqui: `Projetos`, `Meu Orçamento`, `Orçamento revisado em abril.2025`, `2025-08`, `2025-11`, `2026-12`.
- **O script nunca apaga linhas:** se uma linha errada foi importada, a remoção é manual (ou via script pontual).
- **LATAM Pass:** o extrato mostra "FATURA PAGA LATAM PASS", mas nenhuma fatura desse cartão é importada.
- **Duplicatas antigas da Naja:** linhas duplicadas antes da correção de `descricao_dedup` (jul/2026) não foram removidas automaticamente.

## 11. Histórico de correções

- **2026-11-30 — Conta do cartão Itaú padronizada como `Fatura Itaú`.** O `index.html` gravava `Cartão Itaú` e o `importar.py` usava `Fatura Itaú`, então lançamentos manuais do cartão Itaú nunca casavam no lookup de classificação. Correção: o `index.html` passou a gravar `Fatura Itaú` (rótulo visível continua "Cartão Itaú") e o `importar.py` ganhou `ALIASES_CONTA` para que linhas antigas com `Cartão Itaú` também casem. Nenhum dado da planilha precisou ser alterado. Só vale para importações futuras: lançamentos já importados como "A classificar" só são reclassificados se o arquivo for reimportado.

- **2026-11-30 — Origem errada nas faturas `fatura-paga-final …`.** O Itaú passou a exportar faturas com nome sem "itau"/"acucar" (ex.: `fatura-paga-final 0493-outubro2026.xlsx`), e a origem saía `Fatura (<nome do arquivo>)` — inclusive no cartão Pão de Açúcar (final 3373). Correções no `importar.py`:
  - origem detectada pelo **conteúdo** da fatura (`origem_pelo_conteudo`, `CARTOES_TEXTO`) e, como reserva, pelo **final do cartão** no nome (`CARTOES_FINAL`);
  - ano lido mesmo grudado no mês (`outubro2026`) — antes caía no ano atual, o que erraria faturas de dezembro importadas em janeiro;
  - "PAGAMENTO COM SALDO" passou a ser ignorado nas faturas (lista única `PAGAMENTOS_FATURA_CARTAO`): a fatura de nov/2026 trazia o pagamento da fatura de outubro (-6.641,02), que tinha entrado como **receita falsa de R$ 6.641,02** em 2026-11.
  - Dados corrigidos: as faturas de set/out/nov/2026 foram reimportadas (origem atualizada); 4 linhas de compras idênticas foram corrigidas à mão (2026-09 linhas 117–119, 2026-11 linha 7) e a linha "Pagamento Com Saldo" foi apagada de 2026-11. Conferido: as 4 faturas somam exatamente o valor pago informado em cada arquivo.

- **2026-11-30 — Lançamentos manuais não casavam com compras do mês anterior na fatura.** Ex.: Lançamentos Manuais linha 508 (30/10/2026, 199,80, "Alecrim") × fatura de novembro, onde a compra entra como 01/11/2026 (`ajustar_mes`). O lookup usava a data ajustada e não encontrava → "A classificar". Correção: os parsers de fatura (CSV, XLSX, XLS) guardam `data_original` e o lookup tenta essa data primeiro. A data gravada na planilha continua o dia 1 do mês da fatura; a chave de dedup não mudou. Dados corrigidos: 39 linhas que estavam "A classificar" em 2026-09/10/11 foram atualizadas com a classificação do lançamento manual (só linhas "A classificar" e não protegidas; nada mais foi reclassificado).

- **2026-11-30 — Aba `2027-07` apagada.** Tinha 52 linhas vindas do arquivo `fatura cartão itau de julho de 2027.xlsx` (fatura de julho/2026 com ano errado no nome), todas com data 01/07/2027. Conferido antes: as 52 linhas existem em 2026-07 (mesma descrição e valor, total 14.490,07), nenhuma era protegida e nenhuma fórmula da planilha referenciava a aba. Recuperável pelo histórico de versões do Google Sheets, se necessário.

## 12. Pendências em aberto

- [ ] Avaliar validação do mês de referência da fatura (ex.: avisar/abortar se o mês do nome do arquivo estiver no futuro), para evitar outra aba como a `2027-07`.

- [ ] Decidir se a chave de dedup deve distinguir compras idênticas no mesmo dia (ex.: incluir a posição/ocorrência), considerando o impacto nas chaves já gravadas.

- [ ] Decidir se adiciona regra em "Categorias": `NOGUE → DESPESAS | Alimentação | Restaurante`.
- [ ] Esclarecer se lançamentos "PAY NOGUE 01 07" sob dois rótulos de conta diferentes são a mesma transação ou eventos distintos.
- [ ] Avaliar aviso visual (formatação condicional) para linhas de Previdência não congeladas na planilha B3 — discutido, não confirmado como construído.
- [x] ~~Confirmar se `index.html` usa Google Identity Services ou redirect URI~~ → usa **Google Identity Services**, sem redirect URI.
