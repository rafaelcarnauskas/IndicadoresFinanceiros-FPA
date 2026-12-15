# Indicadores financeiros · Fundação Porta Aberta

App que transforma os relatórios exportados do OngSys nos indicadores financeiros do mês:

- **Slides** (.pptx), no visual do deck da FPA, editáveis no PowerPoint ou no Canva.
- **Planilha resumida** (.xlsx), com os indicadores, as verificações e o histórico usado no mês seguinte.

Nada fica salvo no app: os arquivos são processados na memória e descartados ao fechar a página.

---

## Como usar

Os arquivos são enviados na **barra lateral**. No celular, abra a barra pelo botão » no canto superior esquerdo.

### O que enviar

**Obrigatórios**

1. **Relatório financeiro** do OngSys (POT II). Pode ser mais de um mês, em um ou vários arquivos. Não precisa filtrar.
2. **Mapeamento de rubricas**: as Estruturas (POT, FPA, Emenda), com as colunas Projeto, Rubrica e Grupo. Pode enviar várias juntas.

**Opcionais** (liberam mais slides)

| Arquivo | O que libera |
|---|---|
| Orçamento POT | Projetado x realizado do mês e acumulado, acompanhamento mensal e insumos |
| Estrutura do orçamento POT | Grupos usados no orçamento. Se não enviar, usa o mapeamento de rubricas |
| Movimentação detalhada do mês | Receitas totais, FPA próprio e Quebrada Digital (e a Emenda, se o relatório financeiro não trouxer o projeto) |
| Orçamento da Emenda | Previsto x realizado da Emenda parlamentar |
| Planilha resumida do mês anterior (em **Opções**) | Continua as séries históricas e os acumulados |

### Primeira vez

Exporte do OngSys um relatório financeiro do **aditivo inteiro** (out/25 até o mês atual), para o acumulado ficar completo. Pode ser um arquivo só: o app separa os meses sozinho. Para a Emenda, envie as despesas desde o início do projeto.

### Informar o realizado de um mês anterior

Se não tiver a planilha resumida do mês anterior, inclua na planilha **Orçamento POT** uma coluna com o título **"Realizado mês/ano"** (ex.: "Realizado out/26") e o valor de cada rubrica.

- Não envie o realizado no campo **Estrutura do orçamento POT**: esse campo é só para rubrica e grupo.
- A fórmula do "Orçamento TOTAL" não deve somar essa coluna. Se somar, o app desconta e avisa.
- Se o mês também vier no relatório do OngSys ou na planilha resumida, vale o que veio lá.

### Todo mês

1. Envie o relatório do mês, o mapeamento, os orçamentos, a movimentação e, em **Opções**, a planilha resumida do mês anterior.
2. Confira os avisos em amarelo e a aba **Verificações**.
3. Baixe os **Slides** e a **Planilha resumida**.
4. **Guarde a planilha resumida**: ela é usada no mês seguinte.

### Escolher os slides do deck

Em **Avançado**, desmarque os slides que não devem ir para o deck. As capas de seção acompanham o conteúdo de cada seção. **Marcar todos** volta à seleção completa.

Alguns slides só saem se o arquivo opcional correspondente for enviado:

- Receitas totais, FPA próprio e Quebrada Digital precisam da movimentação detalhada.
- POT: acumulado, mensal e insumos precisam do Orçamento POT.

### Pode editar o relatório antes de enviar

- **Pode:** apagar linhas, mudar a rubrica, o CF ou o curso de uma linha e incluir linhas copiando uma existente. Pode salvar em .xls ou .xlsx.
- **Não pode:** mudar o cabeçalho, trocar o sinal (despesa continua negativa) ou mudar a coluna IDENTIFICAÇÃO.

### Mudar o grupo de uma rubrica

Altere a coluna **Grupo** da planilha de mapeamento. Vale para todos os lançamentos.

- Rubrica **sem grupo** fica fora das 6 áreas e aparece na aba **Pendências**.
- Rubrica com grupo **"-"** ou **"Pagto provisão"** também fica fora das 6 áreas. O total aparece em **Verificações → Detalhes técnicos**.
- **Férias, 13º, rescisões e processos trabalhistas** do POT (rubricas 2.1.01.01.020 a 032 e 035) ficam sempre no grupo "Pagto provisão", qualquer que seja o grupo na planilha. São pagos com dinheiro da conta de provisão (poupança) e não entram no anexo da conta corrente. Saem da despesa do mês, do acumulado e do acompanhamento mensal e aparecem no slide **POT: conta de provisão**. Continuam no custo por CF. A lista fica em `PAGTO_PROVISAO`, no começo do `app_indicadores.py`.

### Avisos comuns

| Aviso | O que fazer |
|---|---|
| "Faltam dados de X meses do aditivo" | Envie esses relatórios ou a planilha resumida do mês anterior, ou preencha a coluna "Realizado mês/ano" no orçamento. |
| "O 'Orçamento TOTAL' … estava somando a coluna de realizado" | O app já descontou. Corrija a fórmula na planilha. |
| "Dois arquivos trazem o mesmo mês" / "O arquivo … foi enviado duas vezes" | Envie cada mês uma vez só. |
| "Não encontrei estas colunas" | O cabeçalho foi alterado ou o arquivo foi para o campo errado. |
| "A planilha resumida enviada foi gerada por uma versão anterior do app" | Gere de novo a planilha resumida desses meses: nas versões antigas, férias, 13º e rescisões podiam estar somados em Pessoal. |
| "… não parece ser uma planilha de mapeamento de rubricas" | Foi enviado outro arquivo (orçamento, relatório) no campo do mapeamento. |
| "Não consegui abrir …" | O arquivo está vazio, corrompido ou não é uma planilha Excel. |

### Ainda completar à mão

Saldo bancário, Vitrine Social, doadores da Nota Fiscal Paulista, doação recorrente x pontual e os comentários marcados com "(editar)" nos slides.

---

## Para quem mantém o app

### Rodar no computador

Requer Python 3.10 ou mais novo.

```bash
pip install -r requirements.txt
streamlit run app_indicadores.py
```

O app abre em http://localhost:8501.

### Linha de comando

Gera a planilha e os slides na pasta atual, sem abrir o navegador:

```bash
python app_indicadores.py relatorio_ago.xls relatorio_set.xls \
    --mapa "ESTRUTURA POT 2025-2026.xlsx" --mapa "ESTRUTURA FPA.xlsx" \
    --orcamento "ORCAMENTO POT 2025-2026.xlsx" --orc-emenda "ORCAMENTO EMENDA PARLAMENTAR.xlsx" \
    --mov movimentacao_detalhada.xls --hist indicadores_resumo_2026-08.xlsx \
    --slides capa,pot_mes,pot_cf,pot_resc,secoes
```

- `--mapa`, `--mapa-orc` e `--mov` podem se repetir.
- `--slides` é opcional. Sem ele, saem todos os slides. As chaves são: `capa`, `receitas`, `pot_mes`, `pot_acum`, `pot_mensal`, `pot_insumos`, `pot_cf`, `pot_resc`, `fpa`, `qd`, `emenda` e `secoes` (capas de seção).
- `python app_indicadores.py` sem argumentos mostra a ajuda.

### O que pode precisar de ajuste

Ficam no início de `app_indicadores.py`:

| Constante | Para que serve |
|---|---|
| `CURSOS` | Rubricas de insumos de cada curso (gasto por curso) |
| `CF_NOMES`, `ORDEM_CF` | Nome e ordem dos Centros de Formação |
| `FONTES_FPA` | Rubricas de receita do FPA próprio |

E perto de `gerar_pptx`, a cada novo aditivo ou emenda:

| Constante | Para que serve |
|---|---|
| `ADITIVO` | Nome do aditivo nos títulos (ex.: "10 - 2026/2027") |
| `ADITIVO_DIA_INICIO` | Dia de início do aditivo no 1º mês (`None` se começou no dia 1) |
| `EMENDA_NOME` | Nome que aparece na capa da seção da Emenda |
| `EMENDA_INICIO` | 1º mês de execução da Emenda (ex.: `"2026-01"`) |

O logo dos slides e da página é o arquivo `logo_fpa.png`, na mesma pasta do app. As cores e a fonte da página ficam em `.streamlit/config.toml`.

### Publicar no Streamlit Community Cloud

1. Suba o repositório no GitHub, na branch que será publicada.
2. Em [share.streamlit.io](https://share.streamlit.io), crie o app apontando para essa branch e para o arquivo `app_indicadores.py`.
3. Para proteger o app com senha, em **Settings → Secrets**, coloque:

   ```toml
   senha = "a-senha-escolhida"
   ```

   Sem esse segredo, o app abre sem senha. Para testar no computador, use o arquivo `.streamlit/secrets.toml`, que o `.gitignore` já deixa fora do repositório.
