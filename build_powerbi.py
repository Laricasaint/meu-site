# -*- coding: utf-8 -*-
"""Gera powerbi.html (guia completo Power BI - convenios de saude).

Este script existe apenas para montar o HTML com escape correto do codigo
DAX / Power Query (que contem caracteres < > &). Rode:  python3 build_powerbi.py
"""
import html

H = []  # acumula o HTML do <main>


def sec(anchor, title, level=2):
    tag = "h2" if level == 2 else "h3"
    cls = "sec2" if level == 2 else "sec3"
    H.append(f'<{tag} id="{anchor}" class="{cls}">{title}</{tag}>')


def p(text):
    H.append(f"<p>{text}</p>")


def raw(text):
    H.append(text)


def ul(items):
    H.append("<ul>" + "".join(f"<li>{i}</li>" for i in items) + "</ul>")


def ol(items):
    H.append("<ol>" + "".join(f"<li>{i}</li>" for i in items) + "</ol>")


def note(text):
    H.append(f'<div class="callout note"><strong>Nota tecnica</strong>{text}</div>')


def gestao(text):
    H.append(f'<div class="callout gestao"><strong>Leitura gerencial</strong>{text}</div>')


def warn(text):
    H.append(f'<div class="callout warn"><strong>Atencao</strong>{text}</div>')


def ok(text):
    H.append(f'<div class="callout ok"><strong>Como validar</strong>{text}</div>')


def where(text):
    H.append(f'<div class="callout onde"><strong>Onde fazer no Power BI</strong>{text}</div>')


def code(text, caption="", lang="DAX"):
    esc = html.escape(text.strip("\n"), quote=False)
    cap = f'<span class="code-cap">{caption}</span>' if caption else ""
    lb = f'<span class="code-lang">{lang}</span>'
    H.append(
        '<div class="codewrap">'
        f'<div class="code-head">{lb}{cap}'
        '<button class="btn-copy" onclick="copiar(this)">Copiar</button></div>'
        f"<pre><code>{esc}</code></pre></div>"
    )


# =====================================================================
# INTRODUCAO
# =====================================================================
raw('<div class="intro">')
p("Este guia entrega uma solucao <strong>completa e executavel</strong> no Power BI para analisar o "
  "equilibrio economico-financeiro de varios convenios de saude e apurar o deficit dos patrocinadores "
  "em ciclos de 12 meses. Todos os codigos <strong>Power Query (M)</strong> e <strong>DAX</strong> estao "
  "prontos para copiar e colar. Siga as etapas na ordem apresentada, sem pular nenhuma.")
p("Cada convenio pode ter uma data de inicio de contrato diferente. O modelo trabalha com dois horizontes: "
  "a <strong>janela movel de 12 meses</strong> (acompanhamento gerencial) e o <strong>ciclo contratual fixo "
  "de 12 meses</strong> (apuracao formal do deficit/superavit).")
warn("O separador de argumentos DAX usado aqui e o <strong>ponto e virgula ( ; )</strong> e o separador "
     "decimal e a <strong>virgula ( , )</strong>, conforme a configuracao regional Portugues (Brasil). "
     "Ja no Power Query (linguagem M) o separador de lista e sempre a virgula ( , ) e o decimal e sempre "
     "o ponto ( . ), independentemente do idioma. Respeite essa diferenca ao copiar.")
raw("</div>")

# Sumario
sec("sumario", "Sumario")
raw('<div class="toc">')
toc = [
    ("obj", "1. Objetivo do modelo"),
    ("tabelas", "2. Estrutura das tabelas"),
    ("regras", "3. Regras de negocio"),
    ("etapa-pq", "4. Etapa A - Criar as tabelas no Power Query (codigo M)"),
    ("etapa-limpeza", "5. Etapa B - Limpeza e padronizacao (M)"),
    ("etapa-qualidade", "6. Etapa C - Duplicidades e controle de qualidade (M)"),
    ("etapa-calendario", "7. Etapa D - Tabela Calendario (DAX) e marcacao de datas"),
    ("etapa-relacionamentos", "8. Etapa E - Relacionamentos"),
    ("etapa-ciclo-colunas", "9. Etapa F - Colunas calculadas do ciclo contratual"),
    ("etapa-medidas-tabela", "10. Etapa G - Tabela _Medidas"),
    ("medidas", "11. Etapa H - Medidas DAX (grupos 1 a 10)"),
    ("paginas", "12. Etapa I - Paginas do relatorio"),
    ("visual", "13. Etapa J - Formatacao e identidade visual"),
    ("validacoes", "14. Etapa K - Roteiro de validacao"),
    ("dados", "15. Etapa L - Dados ficticios para teste"),
    ("fechamento", "16. Fechamento: diagrama, listas e checklists"),
]
H.append("<ul>" + "".join(f'<li><a href="#{a}">{t}</a></li>' for a, t in toc) + "</ul>")
raw("</div>")

# ---------------------------------------------------------------------
# 1. OBJETIVO
# ---------------------------------------------------------------------
sec("obj", "1. Objetivo do modelo")
p("Ao final da implantacao voce sera capaz de:")
ol([
    "Apurar o resultado economico-financeiro de cada convenio.",
    "Identificar deficit ou superavit.",
    "Apurar a insuficiencia do aporte realizado pelo patrocinador.",
    "Analisar o resultado em janela movel de 12 meses (gestao).",
    "Analisar ciclos contratuais fixos de 12 meses (apuracao formal).",
    "Comparar o ciclo atual com os ciclos anteriores.",
    "Comparar todos os convenios em uma unica pagina.",
    "Avaliar sinistralidade, indice combinado e cobertura das despesas.",
    "Identificar deterioracao, recuperacao ou persistencia do deficit.",
    "Mostrar quanto o patrocinador precisaria aportar a mais para reequilibrar.",
    "Selecionar o convenio por segmentador.",
    "Atualizar os resultados automaticamente quando uma nova competencia mensal for adicionada.",
])
gestao("A <strong>janela movel de 12 meses</strong> serve para acompanhamento continuo (o ultimo ano "
       "corrido, atualizado mes a mes). O <strong>ciclo contratual fixo</strong> serve para a apuracao "
       "oficial: so fecha quando completa exatamente 12 competencias a partir do mes de aniversario do "
       "contrato daquele convenio.")

# ---------------------------------------------------------------------
# 2. ESTRUTURA DAS TABELAS
# ---------------------------------------------------------------------
sec("tabelas", "2. Estrutura das tabelas (modelo estrela)")
p("O modelo tem duas dimensoes (<code>Dim_Convenio</code> e <code>Dim_Calendario</code>), uma tabela fato "
  "(<code>Fato_Mensal</code>), uma tabela de parametros sem relacionamento (<code>Parametros_Gerais</code>) "
  "e uma tabela vazia para organizar as medidas (<code>_Medidas</code>).")

sec("tab-conv", "Dim_Convenio", 3)
p("Uma linha por convenio.")
ul([
    "<code>IdConvenio</code> - codigo unico do convenio, em texto (ex.: CONV-0001).",
    "<code>Convenio</code> - nome do convenio.",
    "<code>Patrocinador</code> - nome do patrocinador.",
    "<code>Contrato</code> - numero do termo/contrato.",
    "<code>DataInicioCiclo</code> - data de inicio do primeiro ciclo contratual.",
    "<code>MetaSinistralidade</code> - sinistralidade maxima esperada (ex.: 0,88).",
    "<code>MetaIndiceCombinado</code> - indice combinado maximo (normalmente 1,00).",
    "<code>MetaResultadoCiclo</code> - resultado minimo esperado (normalmente 0).",
    "<code>Ativo</code> - Sim ou Nao.",
    "<code>Observacao</code> - texto livre.",
])

sec("tab-fato", "Fato_Mensal", 3)
p("Uma linha por combinacao de convenio e competencia. Nao pode existir mais de uma linha com a mesma "
  "combinacao de <code>IdConvenio</code> e <code>Competencia</code> (salvo se houver uma dimensao adicional "
  "expressamente definida).")
ul([
    "<code>IdConvenio</code> - codigo do convenio.",
    "<code>Competencia</code> - primeiro dia do mes de referencia.",
    "<code>BeneficiariosMedios</code> - quantidade media de beneficiarios no mes.",
    "<code>ReceitaContraprestacoes</code> - receita mensal paga pelos beneficiarios.",
    "<code>AportePatrocinador</code> - aporte/subsidio efetivamente realizado pelo patrocinador.",
    "<code>OutrasReceitas</code> - outras receitas atribuiveis ao convenio.",
    "<code>DespesaAssistencialBruta</code> - despesas assistenciais reconhecidas na competencia.",
    "<code>RecuperacoesAssistenciais</code> - glosas, ressarcimentos e outras recuperacoes.",
    "<code>DespesaAdministrativa</code> - parcela administrativa atribuida ao convenio.",
    "<code>Observacao</code> - eventos relevantes da competencia.",
    "<code>DataCarga</code> - data de atualizacao da informacao.",
])
note("Despesa Assistencial Liquida = Despesa Assistencial Bruta &minus; Recuperacoes Assistenciais. "
     "Se a origem ja trouxer a despesa liquida, preencha <code>RecuperacoesAssistenciais</code> com zero.")

sec("tab-param", "Parametros_Gerais", 3)
p("Uma unica linha, <strong>sem relacionamento</strong> com as demais tabelas. Valores iniciais:")
ul([
    "<code>LimiteAtencao</code> = 0,03",
    "<code>LimiteCritico</code> = 0,10",
    "<code>MinimoMesesJanela</code> = 12",
    "<code>MetaCobertura</code> = 1,00",
])
p("Classificacao automatica derivada desses limites:")
ul([
    "<strong>Historico insuficiente</strong>: menos de 12 competencias.",
    "<strong>Equilibrado</strong>: sem deficit.",
    "<strong>Atencao</strong>: deficit maior que zero e ate 3% da receita total.",
    "<strong>Critico</strong>: deficit acima de 3% e ate 10% da receita total.",
    "<strong>Critico severo</strong>: deficit acima de 10% da receita total.",
])

sec("tab-cal", "Dim_Calendario", 3)
p("Tabela calendario criada em DAX (etapa D) cobrindo todo o periodo da <code>Fato_Mensal</code>, com: "
  "Data, Ano, Numero do mes, Nome do mes, Mes abreviado, Mes/Ano, AnoMes numerico (para ordenar), "
  "Trimestre, Semestre e Ultimo dia do mes.")

sec("tab-med", "_Medidas", 3)
p("Tabela exclusiva, sem colunas relevantes, usada apenas para guardar e organizar as medidas DAX.")

# ---------------------------------------------------------------------
# 3. REGRAS DE NEGOCIO
# ---------------------------------------------------------------------
sec("regras", "3. Regras de negocio (definicoes oficiais)")
p("Estas sao as definicoes que as medidas DAX implementam. Guarde esta secao como dicionario do modelo.")
raw('<table class="regras"><thead><tr><th>Indicador</th><th>Definicao</th><th>Leitura gerencial</th></tr></thead><tbody>')
regras_rows = [
    ("Despesa Assistencial Liquida", "Despesa Assistencial Bruta &minus; Recuperacoes Assistenciais",
     "Custo assistencial real, ja descontadas glosas/ressarcimentos."),
    ("Receita sem Aporte", "Receita de Contraprestacoes + Outras Receitas",
     "Receita gerada pelo proprio convenio, sem contar o subsidio."),
    ("Receita Total", "Contraprestacoes + Aporte do Patrocinador + Outras Receitas",
     "Tudo que entrou, incluindo o subsidio do patrocinador."),
    ("Despesa Total", "Despesa Assistencial Liquida + Despesa Administrativa",
     "Tudo que saiu (assistencial + administrativo)."),
    ("Resultado", "Receita Total &minus; Despesa Total",
     "Sobra (positivo) ou falta (negativo) do periodo."),
    ("Deficit", "MAX( 0 ; &minus;Resultado )",
     "So o quanto faltou (nunca negativo)."),
    ("Superavit", "MAX( 0 ; Resultado )",
     "So o quanto sobrou (nunca negativo)."),
    ("Necessidade Bruta de Patrocinio", "MAX( 0 ; Despesa Total &minus; Receita sem Aporte )",
     "Quanto de subsidio seria preciso para zerar o resultado."),
    ("Insuficiencia do Aporte", "MAX( 0 ; Necessidade Bruta &minus; Aporte realizado )",
     "Quanto faltou de aporte alem do que ja foi pago."),
    ("Excedente do Aporte", "MAX( 0 ; Aporte realizado &minus; Necessidade Bruta )",
     "Quanto o patrocinador pagou a mais do que precisava."),
    ("Sinistralidade", "Despesa Assistencial Liquida &divide; Receita de Contraprestacoes",
     "Quanto da mensalidade e consumido em assistencia. O aporte NAO entra no denominador."),
    ("Indice Combinado", "Despesa Total &divide; Receita Total",
     "Acima de 100% (1,00) indica operacao deficitaria."),
    ("Indice de Cobertura", "Receita Total &divide; Despesa Total",
     "Quantas vezes a receita cobre a despesa (ex.: 0,97x = cobre 97%)."),
    ("Deficit sobre Receita", "Deficit &divide; Receita Total",
     "Tamanho do deficit em relacao ao que entrou (base da classificacao)."),
    ("CPEx Assistencial", "Despesa Assistencial Liquida &divide; vidas-mes",
     "Custo per capita assistencial por beneficiario-mes."),
    ("Resultado por Vida-Mes", "Resultado &divide; vidas-mes",
     "Sobra/falta por beneficiario-mes."),
    ("Aporte Adicional Medio Mensal", "Insuficiencia do Aporte acumulada em 12 meses &divide; 12",
     "Quanto o patrocinador precisaria aportar a mais por mes."),
    ("Reajuste Necessario do Aporte", "Insuficiencia do Aporte &divide; Aporte realizado",
     "Percentual de recomposicao do subsidio. Tratado quando o aporte e zero."),
]
for a, b, c in regras_rows:
    raw(f"<tr><td><strong>{a}</strong></td><td>{b}</td><td>{c}</td></tr>")
raw("</tbody></table>")
warn("Duas regras de ouro: (1) o <strong>aporte nao entra no denominador da sinistralidade</strong>; "
     "(2) indicadores de 12 meses sao sempre calculados <strong>dividindo os valores acumulados</strong> "
     "(nunca pela media simples das sinistralidades mensais). Use sempre <code>DIVIDE</code> para evitar "
     "divisao por zero.")

# ---------------------------------------------------------------------
# ETAPA A - POWER QUERY (criar tabelas)
# ---------------------------------------------------------------------
sec("etapa-pq", "4. Etapa A - Criar as tabelas no Power Query")
where("Abra o Power BI Desktop &rarr; guia <strong>Pagina Inicial</strong> &rarr; "
      "<strong>Transformar dados</strong> para abrir o Editor do Power Query. No editor, clique com o "
      "botao direito no painel <strong>Consultas</strong> (a esquerda) &rarr; <strong>Nova Consulta</strong> "
      "&rarr; <strong>Consulta em Branco</strong>. Depois clique em <strong>Editor Avancado</strong> "
      "(guia Pagina Inicial) e cole o codigo. Renomeie a consulta no campo <strong>Nome</strong> a direita.")
p("Voce vai criar tres consultas. Comece pelas versoes <strong>vazias e tipadas</strong> (producao). Na "
  "etapa L ha versoes com dados ficticios para testar; use uma ou outra conforme o momento.")

sec("pq-conv", "A.1 - Dim_Convenio (vazia e tipada)", 3)
p("Nova consulta em branco &rarr; Editor Avancado &rarr; cole &rarr; renomeie para <code>Dim_Convenio</code>.")
code('''let
    Fonte = #table(
        type table
        [
            IdConvenio = text,
            Convenio = text,
            Patrocinador = text,
            Contrato = text,
            DataInicioCiclo = date,
            MetaSinistralidade = number,
            MetaIndiceCombinado = number,
            MetaResultadoCiclo = number,
            Ativo = text,
            Observacao = text
        ],
        {}
    )
in
    Fonte''', caption="Consulta: Dim_Convenio", lang="Power Query (M)")
ok("A consulta deve mostrar 10 colunas com os tipos corretos e 0 linhas. O icone de cada coluna indica o "
   "tipo (ABC = texto, calendario = data, 123 = numero).")

sec("pq-fato", "A.2 - Fato_Mensal (vazia e tipada)", 3)
code('''let
    Fonte = #table(
        type table
        [
            IdConvenio = text,
            Competencia = date,
            BeneficiariosMedios = number,
            ReceitaContraprestacoes = number,
            AportePatrocinador = number,
            OutrasReceitas = number,
            DespesaAssistencialBruta = number,
            RecuperacoesAssistenciais = number,
            DespesaAdministrativa = number,
            Observacao = text,
            DataCarga = date
        ],
        {}
    )
in
    Fonte''', caption="Consulta: Fato_Mensal", lang="Power Query (M)")

sec("pq-param", "A.3 - Parametros_Gerais", 3)
p("Aqui ja inserimos a unica linha de valores. Em M os decimais usam <strong>ponto</strong> (0.03).")
code('''let
    Fonte = #table(
        type table
        [
            LimiteAtencao = number,
            LimiteCritico = number,
            MinimoMesesJanela = Int64.Type,
            MetaCobertura = number
        ],
        {
            { 0.03, 0.10, 12, 1.00 }
        }
    )
in
    Fonte''', caption="Consulta: Parametros_Gerais", lang="Power Query (M)")
ok("Deve aparecer exatamente 1 linha com os 4 valores.")

# ---------------------------------------------------------------------
# ETAPA B - LIMPEZA
# ---------------------------------------------------------------------
sec("etapa-limpeza", "5. Etapa B - Limpeza e padronizacao do Fato_Mensal")
p("Quando voce ligar a <code>Fato_Mensal</code> a uma fonte real (Excel, CSV, pasta, banco de dados), "
  "aplique estas transformacoes. Elas: padronizam tipos, trocam nulos de valores por zero, tiram espacos "
  "extras, transformam a competencia no primeiro dia do mes e criam a chave Convenio-Competencia.")
where("Selecione a consulta <code>Fato_Mensal</code> &rarr; <strong>Editor Avancado</strong>. Substitua o "
      "conteudo por este codigo, trocando a primeira linha (<code>Origem = ...</code>) pela sua fonte real. "
      "Se estiver testando com os dados ficticios da etapa L, aponte <code>Origem</code> para a consulta de "
      "dados ficticios.")
code('''let
    // >>> TROQUE a linha abaixo pela sua fonte real (Excel/CSV/SQL/Pasta) <<<
    // Ex.: Origem = Excel.Workbook(File.Contents("C:\\dados\\base.xlsx"), null, true){[Item="Fato",Kind="Table"]}[Data]
    Origem = Fato_Mensal_Origem,

    // 1. Remove espacos extras do codigo do convenio
    TrimId = Table.TransformColumns(
        Origem,
        {{"IdConvenio", each Text.Trim(Text.From(_)), type text}}
    ),

    // 2. Padroniza os tipos de dados
    Tipos = Table.TransformColumnTypes(
        TrimId,
        {
            {"IdConvenio", type text},
            {"Competencia", type date},
            {"BeneficiariosMedios", type number},
            {"ReceitaContraprestacoes", type number},
            {"AportePatrocinador", type number},
            {"OutrasReceitas", type number},
            {"DespesaAssistencialBruta", type number},
            {"RecuperacoesAssistenciais", type number},
            {"DespesaAdministrativa", type number},
            {"Observacao", type text},
            {"DataCarga", type date}
        }
    ),

    // 3. Substitui nulos de valores por zero
    SemNulos = Table.ReplaceValue(
        Tipos, null, 0, Replacer.ReplaceValue,
        {
            "BeneficiariosMedios", "ReceitaContraprestacoes", "AportePatrocinador",
            "OutrasReceitas", "DespesaAssistencialBruta", "RecuperacoesAssistenciais",
            "DespesaAdministrativa"
        }
    ),

    // 4. Transforma a competencia no primeiro dia do mes
    PrimeiroDia = Table.TransformColumns(
        SemNulos,
        {{"Competencia", each Date.StartOfMonth(_), type date}}
    ),

    // 5. Cria a chave Convenio-Competencia
    ComChave = Table.AddColumn(
        PrimeiroDia,
        "ChaveConvComp",
        each [IdConvenio] & "|" & Date.ToText([Competencia], "yyyy-MM"),
        type text
    )
in
    ComChave''', caption="Fato_Mensal - transformacoes", lang="Power Query (M)")
note("A ordem importa: primeiro tipamos, depois zeramos nulos, depois ajustamos a competencia. "
     "<code>Date.StartOfMonth</code> garante que 15/05/2026 e 01/05/2026 virem a mesma competencia "
     "(01/05/2026), casando com a <code>Dim_Calendario</code>.")
ok("Cada linha deve ter uma <code>ChaveConvComp</code> no formato <code>CONV-0001|2026-05</code> e a "
   "<code>Competencia</code> sempre no dia 1. Clique em <strong>Fechar e Aplicar</strong> quando terminar "
   "todas as consultas.")

# ---------------------------------------------------------------------
# ETAPA C - QUALIDADE
# ---------------------------------------------------------------------
sec("etapa-qualidade", "6. Etapa C - Duplicidades e controle de qualidade")
p("Duas consultas de auditoria. Elas nao precisam ser carregadas ao modelo como dados (mas o Controle de "
  "Qualidade fica melhor carregado, para alimentar a Pagina 6).")

sec("pq-dup", "C.1 - Duplicidades de IdConvenio + Competencia", 3)
where("Clique com o botao direito na consulta <code>Fato_Mensal</code> &rarr; <strong>Referencia</strong>. "
      "Renomeie a nova consulta para <code>QA_Duplicidades</code> &rarr; Editor Avancado &rarr; cole.")
code('''let
    Origem = Fato_Mensal,
    Agrupado = Table.Group(
        Origem,
        {"IdConvenio", "Competencia"},
        {{"Qtd", each Table.RowCount(_), Int64.Type}}
    ),
    Duplicados = Table.SelectRows(Agrupado, each [Qtd] > 1)
in
    Duplicados''', caption="Consulta: QA_Duplicidades", lang="Power Query (M)")
ok("A consulta deve ficar VAZIA. Se aparecer alguma linha, existe mais de um registro para o mesmo "
   "convenio no mesmo mes - corrija a origem.")

sec("pq-qa", "C.2 - Controle de qualidade da base", 3)
p("Consulta que resume, em uma tabela, os 10 problemas mais comuns. Ela le a <code>Fato_Mensal</code> e a "
  "<code>Dim_Convenio</code>.")
where("Nova <strong>Consulta em Branco</strong> &rarr; renomeie para <code>QA_ControleQualidade</code> "
      "&rarr; Editor Avancado &rarr; cole.")
code('''let
    F = Fato_Mensal,
    D = Dim_Convenio,

    // Competencias duplicadas
    Dup = Table.RowCount(
        Table.SelectRows(
            Table.Group(F, {"IdConvenio", "Competencia"}, {{"n", each Table.RowCount(_), Int64.Type}}),
            each [n] > 1
        )
    ),

    // Convenios sem cadastro (existe na Fato mas nao na Dim)
    IdsCadastrados = Table.Column(D, "IdConvenio"),
    SemCadastro = Table.RowCount(
        Table.SelectRows(F, each not List.Contains(IdsCadastrados, [IdConvenio]))
    ),

    // Competencias anteriores ao inicio do contrato
    ComInicio = Table.NestedJoin(F, {"IdConvenio"}, D, {"IdConvenio"}, "dim", JoinKind.LeftOuter),
    Expandido = Table.ExpandTableColumn(ComInicio, "dim", {"DataInicioCiclo"}, {"DataInicioCiclo"}),
    Anteriores = Table.RowCount(
        Table.SelectRows(
            Expandido,
            each [DataInicioCiclo] <> null and [Competencia] < Date.StartOfMonth([DataInicioCiclo])
        )
    ),

    // Receitas negativas
    RecNeg = Table.RowCount(
        Table.SelectRows(F, each [ReceitaContraprestacoes] < 0 or [AportePatrocinador] < 0 or [OutrasReceitas] < 0)
    ),

    // Despesas negativas
    DespNeg = Table.RowCount(
        Table.SelectRows(F, each [DespesaAssistencialBruta] < 0 or [DespesaAdministrativa] < 0 or [RecuperacoesAssistenciais] < 0)
    ),

    // Beneficiarios negativos
    BenNeg = Table.RowCount(Table.SelectRows(F, each [BeneficiariosMedios] < 0)),

    // Competencia sem data valida
    SemData = Table.RowCount(Table.SelectRows(F, each [Competencia] = null)),

    // Convenio sem meta de sinistralidade
    SemMeta = Table.RowCount(Table.SelectRows(D, each [MetaSinistralidade] = null)),

    // Convenio sem data de inicio de ciclo
    SemInicio = Table.RowCount(Table.SelectRows(D, each [DataInicioCiclo] = null)),

    // Meses ausentes (lacunas entre a menor e a maior competencia de cada convenio)
    PorConvenio = Table.Group(
        F, {"IdConvenio"},
        {
            {"MesesEsperados", each
                (Date.Year(List.Max([Competencia])) - Date.Year(List.Min([Competencia]))) * 12
                + (Date.Month(List.Max([Competencia])) - Date.Month(List.Min([Competencia]))) + 1, Int64.Type},
            {"MesesExistentes", each List.Count(List.Distinct([Competencia])), Int64.Type}
        }
    ),
    ComFalta = Table.AddColumn(PorConvenio, "Falta", each [MesesEsperados] - [MesesExistentes], Int64.Type),
    MesesAusentes = List.Sum(ComFalta[Falta]),

    Resultado = #table(
        type table [#"Verificacao" = text, #"Quantidade" = Int64.Type],
        {
            {"Competencias duplicadas", Dup},
            {"Convenios sem cadastro (Fato sem Dim)", SemCadastro},
            {"Competencias anteriores ao inicio do contrato", Anteriores},
            {"Meses ausentes (lacunas na sequencia)", MesesAusentes},
            {"Receitas negativas", RecNeg},
            {"Despesas negativas", DespNeg},
            {"Beneficiarios negativos", BenNeg},
            {"Competencias sem data valida", SemData},
            {"Convenios sem meta de sinistralidade", SemMeta},
            {"Convenios sem data de inicio de ciclo", SemInicio}
        }
    )
in
    Resultado''', caption="Consulta: QA_ControleQualidade", lang="Power Query (M)")
ok("O ideal e que a coluna <strong>Quantidade</strong> mostre 0 em todas as linhas. Qualquer numero "
   "diferente de zero indica um problema a corrigir antes de confiar nos indicadores.")

# ---------------------------------------------------------------------
# ETAPA D - CALENDARIO
# ---------------------------------------------------------------------
sec("etapa-calendario", "7. Etapa D - Tabela Calendario (DAX)")
where("Volte ao Power BI (nao ao Power Query). Guia <strong>Modelagem</strong> &rarr; <strong>Nova "
      "tabela</strong>. Cole o codigo abaixo e pressione Enter. A tabela <code>Dim_Calendario</code> "
      "aparecera no painel de dados.")
code('''Dim_Calendario =
VAR DataMin = MIN ( Fato_Mensal[Competencia] )
VAR DataMax = MAX ( Fato_Mensal[Competencia] )
VAR Inicio = DATE ( YEAR ( DataMin ); 1; 1 )
VAR Fim = DATE ( YEAR ( DataMax ); 12; 31 )
RETURN
ADDCOLUMNS (
    CALENDAR ( Inicio; Fim );
    "Ano"; YEAR ( [Date] );
    "NumeroMes"; MONTH ( [Date] );
    "NomeMes"; FORMAT ( [Date]; "mmmm" );
    "MesAbrev"; FORMAT ( [Date]; "mmm" );
    "MesAno"; FORMAT ( [Date]; "mmm/yyyy" );
    "AnoMesNum"; YEAR ( [Date] ) * 100 + MONTH ( [Date] );
    "Trimestre"; "T" & ROUNDUP ( MONTH ( [Date] ) / 3; 0 );
    "Semestre"; IF ( MONTH ( [Date] ) <= 6; "S1"; "S2" );
    "UltimoDiaMes"; EOMONTH ( [Date]; 0 )
)''', caption="Tabela: Dim_Calendario")
p("A funcao <code>CALENDAR</code> gera a coluna chamada <code>Date</code>. Renomeie-a para "
  "<strong>Data</strong> (duplo clique no cabecalho da coluna), pois as medidas e o relacionamento usam "
  "<code>Dim_Calendario[Data]</code>.")

sec("cal-marcar", "Marcar como tabela de datas", 3)
where("Clique na tabela <code>Dim_Calendario</code> no painel de dados &rarr; guia <strong>Ferramentas de "
      "Tabela</strong> &rarr; <strong>Marcar como tabela de datas</strong> &rarr; escolha a coluna "
      "<code>Data</code> &rarr; OK.")
gestao("Marcar a tabela de datas garante que funcoes de inteligencia temporal funcionem corretamente e "
       "evita que o Power BI crie hierarquias de data automaticas (que atrapalham).")

sec("cal-ordenar", "Ordenar Mes/Ano pela coluna AnoMesNum", 3)
where("Clique na coluna <code>MesAno</code> &rarr; guia <strong>Ferramentas de Coluna</strong> &rarr; "
      "<strong>Classificar por coluna</strong> &rarr; escolha <code>AnoMesNum</code>.")
ok("Ao colocar <code>MesAno</code> num eixo de grafico, os meses aparecem em ordem cronologica "
   "(jan/2025, fev/2025, ...) e nao em ordem alfabetica.")

# ---------------------------------------------------------------------
# ETAPA E - RELACIONAMENTOS
# ---------------------------------------------------------------------
sec("etapa-relacionamentos", "8. Etapa E - Relacionamentos")
where("No Power BI, clique no icone <strong>Exibicao de Modelo</strong> (barra esquerda). Arraste os "
      "campos para criar os relacionamentos abaixo.")
raw('<table class="regras"><thead><tr><th>De (lado 1)</th><th>Para (lado muitos)</th><th>Cardinalidade</th><th>Direcao do filtro</th></tr></thead><tbody>'
    '<tr><td>Dim_Convenio[IdConvenio]</td><td>Fato_Mensal[IdConvenio]</td><td>1 : muitos</td><td>Unica (Dim &rarr; Fato)</td></tr>'
    '<tr><td>Dim_Calendario[Data]</td><td>Fato_Mensal[Competencia]</td><td>1 : muitos</td><td>Unica (Dim &rarr; Fato)</td></tr>'
    '</tbody></table>')
ul([
    "Para criar: arraste <code>Dim_Convenio[IdConvenio]</code> sobre <code>Fato_Mensal[IdConvenio]</code>.",
    "Repita arrastando <code>Dim_Calendario[Data]</code> sobre <code>Fato_Mensal[Competencia]</code>.",
    "Clique duas vezes em cada linha de relacionamento e confirme: Cardinalidade = <em>Um para varios</em>; "
    "Direcao do filtro cruzado = <em>Unica</em>; Tornar este relacionamento ativo = marcado.",
    "<code>Parametros_Gerais</code> fica SEM nenhum relacionamento (isolada).",
])
ok("Validacao: na exibicao Modelo, cada relacionamento mostra o <strong>1</strong> do lado da dimensao e o "
   "<strong>*</strong> do lado da <code>Fato_Mensal</code>, com a seta apontando da dimensao para o fato. "
   "Um filtro de convenio ou de mes deve alterar os totais do fato; um filtro no fato nao deve alterar as "
   "dimensoes.")
note("Direcao unica evita ambiguidade e mantem o desempenho. Nunca use direcao 'Ambas' aqui.")

# ---------------------------------------------------------------------
# ETAPA F - COLUNAS DE CICLO
# ---------------------------------------------------------------------
sec("etapa-ciclo-colunas", "9. Etapa F - Colunas calculadas do ciclo contratual")
p("Cada convenio tem um mes de aniversario proprio. Estas 7 colunas, criadas na <code>Fato_Mensal</code>, "
  "transformam cada competencia em um ciclo contratual de 12 meses contados a partir do inicio do contrato "
  "daquele convenio (nao do ano-calendario).")
where("No painel de dados, clique na tabela <code>Fato_Mensal</code> &rarr; guia <strong>Ferramentas de "
      "Tabela</strong> &rarr; <strong>Nova coluna</strong>. Crie UMA coluna por vez, na ordem abaixo (cada "
      "uma usa a anterior).")

sec("col-inicio", "F.1 - InicioContratoMes", 3)
p("Primeiro dia do mes de inicio do contrato do convenio (traz a data da <code>Dim_Convenio</code>).")
code('''InicioContratoMes =
DATE (
    YEAR ( RELATED ( Dim_Convenio[DataInicioCiclo] ) );
    MONTH ( RELATED ( Dim_Convenio[DataInicioCiclo] ) );
    1
)''', caption="Coluna: Fato_Mensal[InicioContratoMes]")

sec("col-meses", "F.2 - MesesDesdeInicio", 3)
p("Quantos meses inteiros se passaram entre o inicio do contrato e a competencia. Zero no primeiro mes; "
  "negativo se a competencia for anterior ao contrato (invalida).")
code('''MesesDesdeInicio =
DATEDIFF ( Fato_Mensal[InicioContratoMes]; Fato_Mensal[Competencia]; MONTH )''',
     caption="Coluna: Fato_Mensal[MesesDesdeInicio]")

sec("col-numciclo", "F.3 - NumeroCiclo", 3)
p("Ciclo 1 = meses 0 a 11; ciclo 2 = meses 12 a 23; e assim por diante. Vazio quando a competencia e "
  "anterior ao contrato.")
code('''NumeroCiclo =
IF (
    Fato_Mensal[MesesDesdeInicio] < 0;
    BLANK ();
    INT ( Fato_Mensal[MesesDesdeInicio] / 12 ) + 1
)''', caption="Coluna: Fato_Mensal[NumeroCiclo]")

sec("col-iniciociclo", "F.4 - InicioCicloCompetencia", 3)
p("Primeiro mes do ciclo ao qual a competencia pertence.")
code('''InicioCicloCompetencia =
IF (
    ISBLANK ( Fato_Mensal[NumeroCiclo] );
    BLANK ();
    EDATE ( Fato_Mensal[InicioContratoMes]; ( Fato_Mensal[NumeroCiclo] - 1 ) * 12 )
)''', caption="Coluna: Fato_Mensal[InicioCicloCompetencia]")

sec("col-fimciclo", "F.5 - FimCicloCompetencia", 3)
p("Ultimo dia do ultimo mes do ciclo.")
code('''FimCicloCompetencia =
IF (
    ISBLANK ( Fato_Mensal[NumeroCiclo] );
    BLANK ();
    EOMONTH ( EDATE ( Fato_Mensal[InicioCicloCompetencia]; 11 ); 0 )
)''', caption="Coluna: Fato_Mensal[FimCicloCompetencia]")

sec("col-chaveciclo", "F.6 - ChaveCiclo", 3)
p("Chave unica que identifica um ciclo especifico de um convenio.")
code('''ChaveCiclo =
IF (
    ISBLANK ( Fato_Mensal[NumeroCiclo] );
    "INVALIDO";
    Fato_Mensal[IdConvenio] & " - Ciclo " & FORMAT ( Fato_Mensal[NumeroCiclo]; "00" )
)''', caption="Coluna: Fato_Mensal[ChaveCiclo]")

sec("col-rotulociclo", "F.7 - RotuloCiclo", 3)
p("Texto amigavel para exibir o ciclo (ex.: <em>Ciclo 1 (jan/25 a dez/25)</em>).")
code('''RotuloCiclo =
IF (
    ISBLANK ( Fato_Mensal[NumeroCiclo] );
    "Competencia invalida";
    "Ciclo " & Fato_Mensal[NumeroCiclo] & " ("
        & FORMAT ( Fato_Mensal[InicioCicloCompetencia]; "mmm/yy" ) & " a "
        & FORMAT ( Fato_Mensal[FimCicloCompetencia]; "mmm/yy" ) & ")"
)''', caption="Coluna: Fato_Mensal[RotuloCiclo]")
ok("Teste: um convenio iniciado em marco/2025 deve gerar <em>Ciclo 1 (mar/25 a fev/26)</em> para as "
   "competencias de mar/2025 a fev/2026 e <em>Ciclo 2 (mar/26 a fev/27)</em> a partir de mar/2026. "
   "Competencias anteriores ao contrato ficam como <em>Competencia invalida</em>.")

# ---------------------------------------------------------------------
# ETAPA G - TABELA _Medidas
# ---------------------------------------------------------------------
sec("etapa-medidas-tabela", "10. Etapa G - Tabela _Medidas")
where("Guia <strong>Pagina Inicial</strong> &rarr; <strong>Inserir dados</strong> (ou Modelagem &rarr; Nova "
      "tabela). Crie uma tabela com uma unica coluna qualquer e chame de <code>_Medidas</code>.")
p("Alternativa por DAX (Modelagem &rarr; Nova tabela):")
code('''_Medidas = ROW ( "Auxiliar"; BLANK () )''', caption="Tabela: _Medidas")
note("Depois de criar a primeira medida dentro de <code>_Medidas</code>, voce pode ocultar a coluna "
     "auxiliar. Assim a tabela mostra so o icone de calculadora e serve de 'gaveta' das medidas. Para "
     "guardar uma medida nessa tabela, com a medida selecionada use <strong>Ferramentas de Medida &rarr; "
     "Tabela Inicial &rarr; _Medidas</strong>.")

# ---------------------------------------------------------------------
# ETAPA H - MEDIDAS
# ---------------------------------------------------------------------
def medida(nome, dax):
    code(dax, caption=f"Medida: {nome}")


sec("medidas", "11. Etapa H - Medidas DAX (grupos 1 a 10)")
where("Selecione a tabela <code>_Medidas</code> no painel de dados &rarr; guia <strong>Pagina "
      "Inicial</strong> &rarr; <strong>Nova medida</strong>. Cole uma medida por vez. Crie os grupos NA "
      "ORDEM abaixo (grupos posteriores usam medidas dos anteriores).")
warn("Nunca use medidas implicitas (arrastar um numero e deixar o Power BI somar). Sempre crie a medida "
     "explicita. Evite divisao direta com <code>/</code>: use <code>DIVIDE</code>.")

# ---- Grupo 1
sec("g1", "Grupo 1 - Medidas basicas", 3)
medida("Receita de Contraprestacoes", "Receita de Contraprestacoes = SUM ( Fato_Mensal[ReceitaContraprestacoes] )")
medida("Aporte do Patrocinador", "Aporte do Patrocinador = SUM ( Fato_Mensal[AportePatrocinador] )")
medida("Outras Receitas", "Outras Receitas = SUM ( Fato_Mensal[OutrasReceitas] )")
medida("Despesa Assistencial Bruta", "Despesa Assistencial Bruta = SUM ( Fato_Mensal[DespesaAssistencialBruta] )")
medida("Recuperacoes Assistenciais", "Recuperacoes Assistenciais = SUM ( Fato_Mensal[RecuperacoesAssistenciais] )")
medida("Despesa Administrativa", "Despesa Administrativa = SUM ( Fato_Mensal[DespesaAdministrativa] )")
medida("Despesa Assistencial Liquida", "Despesa Assistencial Liquida = [Despesa Assistencial Bruta] - [Recuperacoes Assistenciais]")
medida("Receita sem Aporte", "Receita sem Aporte = [Receita de Contraprestacoes] + [Outras Receitas]")
medida("Receita Total", "Receita Total = [Receita de Contraprestacoes] + [Aporte do Patrocinador] + [Outras Receitas]")
medida("Despesa Total", "Despesa Total = [Despesa Assistencial Liquida] + [Despesa Administrativa]")
medida("Resultado", "Resultado = [Receita Total] - [Despesa Total]")
medida("Deficit", "Deficit = MAX ( 0; -[Resultado] )")
medida("Superavit", "Superavit = MAX ( 0; [Resultado] )")
gestao("<strong>Objetivo:</strong> as somas brutas do periodo em contexto. <strong>Contexto de filtro:</strong> "
       "respeitam convenio e mes selecionados. <strong>Resultado esperado:</strong> em um unico mes, retornam "
       "os valores daquele mes; em varios meses, a soma. <strong>Erro comum:</strong> confundir despesa bruta "
       "com liquida - o custo real e a <em>liquida</em> (ja descontadas recuperacoes).")

# ---- Grupo 2
sec("g2", "Grupo 2 - Populacao e vidas-mes", 3)
medida("Vidas-Mes", "Vidas-Mes = SUM ( Fato_Mensal[BeneficiariosMedios] )")
medida("Beneficiarios Medios", "Beneficiarios Medios =\nDIVIDE (\n    SUM ( Fato_Mensal[BeneficiariosMedios] );\n    DISTINCTCOUNT ( Fato_Mensal[Competencia] )\n)")
medida("CPEx Assistencial", "CPEx Assistencial = DIVIDE ( [Despesa Assistencial Liquida]; [Vidas-Mes] )")
medida("Resultado por Vida-Mes", "Resultado por Vida-Mes = DIVIDE ( [Resultado]; [Vidas-Mes] )")
gestao("<strong>Vidas-Mes</strong> e a exposicao total (soma dos beneficiarios medios de cada mes). "
       "<strong>Beneficiarios Medios</strong> e a media mensal (vidas-mes dividido pelo numero de meses). "
       "<strong>Erro comum:</strong> dividir despesa por 'beneficiarios' de um unico mes quando o contexto "
       "tem varios meses - por isso usamos vidas-mes no denominador do custo per capita.")

# ---- Grupo 3
sec("g3", "Grupo 3 - Indicadores tecnicos", 3)
medida("Sinistralidade", "Sinistralidade = DIVIDE ( [Despesa Assistencial Liquida]; [Receita de Contraprestacoes] )")
medida("Indice Combinado", "Indice Combinado = DIVIDE ( [Despesa Total]; [Receita Total] )")
medida("Indice de Cobertura", "Indice de Cobertura = DIVIDE ( [Receita Total]; [Despesa Total] )")
medida("Deficit sobre Receita", "Deficit sobre Receita = DIVIDE ( [Deficit]; [Receita Total] )")
medida("Necessidade Bruta de Patrocinio", "Necessidade Bruta de Patrocinio = MAX ( 0; [Despesa Total] - [Receita sem Aporte] )")
medida("Insuficiencia do Aporte", "Insuficiencia do Aporte = MAX ( 0; [Necessidade Bruta de Patrocinio] - [Aporte do Patrocinador] )")
medida("Excedente do Aporte", "Excedente do Aporte = MAX ( 0; [Aporte do Patrocinador] - [Necessidade Bruta de Patrocinio] )")
medida("Meta de Sinistralidade", 'Meta de Sinistralidade = SELECTEDVALUE ( Dim_Convenio[MetaSinistralidade] )')
gestao("<strong>Sinistralidade</strong>: quanto da mensalidade vira custo assistencial (o aporte NAO entra "
       "no denominador). <strong>Indice Combinado</strong> acima de 1,00 = operacao no vermelho. "
       "<strong>Cobertura</strong> abaixo de 1,00x = receita nao cobre a despesa. <strong>Erro comum:</strong> "
       "incluir o aporte no denominador da sinistralidade, o que 'maquia' o indicador.")

# ---- Grupo 4
sec("g4", "Grupo 4 - Medidas de 12 meses (janela movel)", 3)
p("A janela movel usa a <strong>ultima competencia de CADA convenio</strong>, ignorando qualquer filtro de "
  "calendario, mas preservando o convenio da linha. Primeiro as duas medidas-chave:")
medida("Ultima Competencia", '''Ultima Competencia =
CALCULATE (
    MAX ( Fato_Mensal[Competencia] );
    REMOVEFILTERS ( Dim_Calendario )
)''')
medida("Ultima Competencia (Texto)", 'Ultima Competencia (Texto) = FORMAT ( [Ultima Competencia]; "mmm/yyyy" )')
medida("Meses Disponiveis 12M", '''Meses Disponiveis 12M =
VAR Ultima = [Ultima Competencia]
VAR Inicio = EDATE ( Ultima; -12 )
RETURN
IF (
    NOT ISBLANK ( Ultima );
    CALCULATE (
        DISTINCTCOUNT ( Fato_Mensal[Competencia] );
        REMOVEFILTERS ( Dim_Calendario );
        Fato_Mensal[Competencia] > Inicio;
        Fato_Mensal[Competencia] <= Ultima
    );
    0
)''')
warn("<code>Ultima Competencia</code> remove o filtro do calendario com <code>REMOVEFILTERS "
     "( Dim_Calendario )</code> mas mantem o convenio. Assim, numa matriz com varios convenios, cada linha "
     "usa a SUA propria ultima competencia - nunca a maior competencia global da base.")

p("Agora as 7 medidas <strong>primitivas</strong> (somas dentro da janela, ja bloqueadas para historico "
  "insuficiente). Repare que todas seguem exatamente o mesmo molde.")
for nome_med, base in [
    ("Receita de Contraprestacoes 12M", "[Receita de Contraprestacoes]"),
    ("Aporte do Patrocinador 12M", "[Aporte do Patrocinador]"),
    ("Outras Receitas 12M", "[Outras Receitas]"),
    ("Despesa Assistencial Liquida 12M", "[Despesa Assistencial Liquida]"),
    ("Despesa Administrativa 12M", "[Despesa Administrativa]"),
    ("Vidas-Mes 12M", "[Vidas-Mes]"),
    ("Beneficiarios Medios 12M", "[Beneficiarios Medios]"),
]:
    dax = (
        f"{nome_med} =\n"
        "VAR Ultima = [Ultima Competencia]\n"
        "VAR Inicio = EDATE ( Ultima; -12 )\n"
        "RETURN\n"
        "IF (\n"
        "    [Meses Disponiveis 12M] >= 12;\n"
        "    CALCULATE (\n"
        f"        {base};\n"
        "        REMOVEFILTERS ( Dim_Calendario );\n"
        "        Fato_Mensal[Competencia] > Inicio;\n"
        "        Fato_Mensal[Competencia] <= Ultima\n"
        "    )\n"
        ")"
    )
    medida(nome_med, dax)

p("As demais 12M sao <strong>compostas</strong> a partir das primitivas (por isso ja herdam o bloqueio de "
  "historico insuficiente). As que usam <code>MAX</code> tem a trava explicita, para nao devolverem zero "
  "indevido.")
medida("Receita Total 12M", '''Receita Total 12M =
IF (
    [Meses Disponiveis 12M] >= 12;
    [Receita de Contraprestacoes 12M] + [Aporte do Patrocinador 12M] + [Outras Receitas 12M]
)''')
medida("Receita sem Aporte 12M", '''Receita sem Aporte 12M =
IF (
    [Meses Disponiveis 12M] >= 12;
    [Receita de Contraprestacoes 12M] + [Outras Receitas 12M]
)''')
medida("Despesa Total 12M", '''Despesa Total 12M =
IF (
    [Meses Disponiveis 12M] >= 12;
    [Despesa Assistencial Liquida 12M] + [Despesa Administrativa 12M]
)''')
medida("Resultado 12M", '''Resultado 12M =
IF (
    [Meses Disponiveis 12M] >= 12;
    [Receita Total 12M] - [Despesa Total 12M]
)''')
medida("Deficit 12M", '''Deficit 12M =
IF (
    [Meses Disponiveis 12M] >= 12;
    MAX ( 0; -[Resultado 12M] )
)''')
medida("Superavit 12M", '''Superavit 12M =
IF (
    [Meses Disponiveis 12M] >= 12;
    MAX ( 0; [Resultado 12M] )
)''')
medida("Sinistralidade 12M", '''Sinistralidade 12M =
IF (
    [Meses Disponiveis 12M] >= 12;
    DIVIDE ( [Despesa Assistencial Liquida 12M]; [Receita de Contraprestacoes 12M] )
)''')
medida("Indice Combinado 12M", '''Indice Combinado 12M =
IF (
    [Meses Disponiveis 12M] >= 12;
    DIVIDE ( [Despesa Total 12M]; [Receita Total 12M] )
)''')
medida("Indice de Cobertura 12M", '''Indice de Cobertura 12M =
IF (
    [Meses Disponiveis 12M] >= 12;
    DIVIDE ( [Receita Total 12M]; [Despesa Total 12M] )
)''')
medida("Deficit sobre Receita 12M", '''Deficit sobre Receita 12M =
IF (
    [Meses Disponiveis 12M] >= 12;
    DIVIDE ( [Deficit 12M]; [Receita Total 12M] )
)''')
medida("CPEx Assistencial 12M", '''CPEx Assistencial 12M =
IF (
    [Meses Disponiveis 12M] >= 12;
    DIVIDE ( [Despesa Assistencial Liquida 12M]; [Vidas-Mes 12M] )
)''')
medida("Desvio da Sinistralidade vs Meta 12M", '''Desvio da Sinistralidade vs Meta 12M =
IF (
    [Meses Disponiveis 12M] >= 12;
    [Sinistralidade 12M] - [Meta de Sinistralidade]
)''')
gestao("<strong>Objetivo:</strong> fotografia do ultimo ano corrido de cada convenio. "
       "<strong>Resultado esperado:</strong> valores preenchidos so quando ha 12 competencias distintas; "
       "caso contrario ficam em branco (a medida de Status mostrara 'Historico insuficiente'). "
       "<strong>Erro comum:</strong> somar percentuais mensais. Aqui a sinistralidade 12M e a divisao dos "
       "acumulados de 12 meses, nunca a media das mensais.")

# ---- Grupo 5
sec("g5", "Grupo 5 - Analise do patrocinador (12M)", 3)
medida("Necessidade Bruta de Patrocinio 12M", '''Necessidade Bruta de Patrocinio 12M =
IF (
    [Meses Disponiveis 12M] >= 12;
    MAX ( 0; [Despesa Total 12M] - [Receita sem Aporte 12M] )
)''')
medida("Insuficiencia do Aporte 12M", '''Insuficiencia do Aporte 12M =
IF (
    [Meses Disponiveis 12M] >= 12;
    MAX ( 0; [Necessidade Bruta de Patrocinio 12M] - [Aporte do Patrocinador 12M] )
)''')
medida("Excedente do Aporte 12M", '''Excedente do Aporte 12M =
IF (
    [Meses Disponiveis 12M] >= 12;
    MAX ( 0; [Aporte do Patrocinador 12M] - [Necessidade Bruta de Patrocinio 12M] )
)''')
medida("Aporte Adicional Medio Mensal 12M", '''Aporte Adicional Medio Mensal 12M =
IF (
    [Meses Disponiveis 12M] >= 12;
    DIVIDE ( [Insuficiencia do Aporte 12M]; 12 )
)''')
medida("Reajuste Necessario do Aporte 12M", '''Reajuste Necessario do Aporte 12M =
VAR Meses = [Meses Disponiveis 12M]
VAR Aporte = [Aporte do Patrocinador 12M]
VAR Insuf = [Insuficiencia do Aporte 12M]
RETURN
IF (
    Meses < 12;
    BLANK ();
    IF (
        Aporte = 0;
        IF ( Insuf > 0; BLANK (); 0 );
        DIVIDE ( Insuf; Aporte )
    )
)''')
gestao("<strong>Necessidade Bruta</strong>: subsidio que zeraria o resultado. <strong>Insuficiencia</strong>: "
       "quanto ainda falta alem do aporte ja pago. <strong>Aporte Adicional Medio Mensal</strong>: divide a "
       "insuficiencia anual por 12 - e o valor a incluir na proxima negociacao. <strong>Reajuste "
       "Necessario</strong>: percentual de aumento do aporte. Quando o aporte foi zero e ainda ha "
       "insuficiencia, o percentual fica em branco (nao existe base para calcular %), evitando divisao por "
       "zero.")

# ---- Grupo 6
sec("g6", "Grupo 6 - Classificacao (status e cor)", 3)
medida("Status do Equilibrio 12M", '''Status do Equilibrio 12M =
VAR Meses = [Meses Disponiveis 12M]
VAR Def = [Deficit 12M]
VAR DefRel = [Deficit sobre Receita 12M]
VAR LimAt = MAX ( Parametros_Gerais[LimiteAtencao] )
VAR LimCrit = MAX ( Parametros_Gerais[LimiteCritico] )
RETURN
SWITCH (
    TRUE ();
    Meses < 12; "Historico insuficiente";
    Def <= 0; "Equilibrado";
    DefRel <= LimAt; "Atencao";
    DefRel <= LimCrit; "Critico";
    "Critico severo"
)''')
medida("Cor do Status 12M", '''Cor do Status 12M =
SWITCH (
    [Status do Equilibrio 12M];
    "Equilibrado"; "#2E9E5B";
    "Atencao"; "#E5A100";
    "Critico"; "#E5662E";
    "Critico severo"; "#B22222";
    "Historico insuficiente"; "#8A8A8A";
    "#8A8A8A"
)''')
gestao("O status traduz numeros em semaforo. A cor hexadecimal alimenta a formatacao condicional "
       "'Formatacao por valor de campo' (etapa J). <strong>Erro comum:</strong> comparar o deficit "
       "absoluto em vez do relativo (deficit sobre receita) - convenios grandes teriam sempre o pior "
       "status. Por isso a classificacao usa o percentual.")

# ---- Grupo 7
sec("g7", "Grupo 7 - Evolucao movel (por competencia)", 3)
p("Estas medidas sao plotadas ao longo do tempo (eixo = <code>Dim_Calendario[MesAno]</code>). Para cada mes "
  "do eixo, calculam a janela dos 12 meses que terminam naquele mes.")
medida("Resultado Movel 12M", '''Resultado Movel 12M =
VAR MesRef = DATE ( YEAR ( MAX ( Dim_Calendario[Data] ) ); MONTH ( MAX ( Dim_Calendario[Data] ) ); 1 )
VAR Inicio = EDATE ( MesRef; -11 )
VAR Meses =
    CALCULATE (
        DISTINCTCOUNT ( Fato_Mensal[Competencia] );
        REMOVEFILTERS ( Dim_Calendario );
        Fato_Mensal[Competencia] >= Inicio;
        Fato_Mensal[Competencia] <= MesRef
    )
VAR Valor =
    CALCULATE (
        [Resultado];
        REMOVEFILTERS ( Dim_Calendario );
        Fato_Mensal[Competencia] >= Inicio;
        Fato_Mensal[Competencia] <= MesRef
    )
RETURN
IF ( Meses >= 12; Valor )''')
medida("Deficit Movel 12M", '''Deficit Movel 12M =
VAR MesRef = DATE ( YEAR ( MAX ( Dim_Calendario[Data] ) ); MONTH ( MAX ( Dim_Calendario[Data] ) ); 1 )
VAR Inicio = EDATE ( MesRef; -11 )
VAR Meses =
    CALCULATE (
        DISTINCTCOUNT ( Fato_Mensal[Competencia] );
        REMOVEFILTERS ( Dim_Calendario );
        Fato_Mensal[Competencia] >= Inicio;
        Fato_Mensal[Competencia] <= MesRef
    )
VAR Valor =
    CALCULATE (
        [Resultado];
        REMOVEFILTERS ( Dim_Calendario );
        Fato_Mensal[Competencia] >= Inicio;
        Fato_Mensal[Competencia] <= MesRef
    )
RETURN
IF ( Meses >= 12; MAX ( 0; -Valor ) )''')
medida("Sinistralidade Movel 12M", '''Sinistralidade Movel 12M =
VAR MesRef = DATE ( YEAR ( MAX ( Dim_Calendario[Data] ) ); MONTH ( MAX ( Dim_Calendario[Data] ) ); 1 )
VAR Inicio = EDATE ( MesRef; -11 )
VAR Meses =
    CALCULATE (
        DISTINCTCOUNT ( Fato_Mensal[Competencia] );
        REMOVEFILTERS ( Dim_Calendario );
        Fato_Mensal[Competencia] >= Inicio;
        Fato_Mensal[Competencia] <= MesRef
    )
VAR Valor =
    CALCULATE (
        DIVIDE ( [Despesa Assistencial Liquida]; [Receita de Contraprestacoes] );
        REMOVEFILTERS ( Dim_Calendario );
        Fato_Mensal[Competencia] >= Inicio;
        Fato_Mensal[Competencia] <= MesRef
    )
RETURN
IF ( Meses >= 12; Valor )''')
medida("Indice Combinado Movel 12M", '''Indice Combinado Movel 12M =
VAR MesRef = DATE ( YEAR ( MAX ( Dim_Calendario[Data] ) ); MONTH ( MAX ( Dim_Calendario[Data] ) ); 1 )
VAR Inicio = EDATE ( MesRef; -11 )
VAR Meses =
    CALCULATE (
        DISTINCTCOUNT ( Fato_Mensal[Competencia] );
        REMOVEFILTERS ( Dim_Calendario );
        Fato_Mensal[Competencia] >= Inicio;
        Fato_Mensal[Competencia] <= MesRef
    )
VAR Valor =
    CALCULATE (
        DIVIDE ( [Despesa Total]; [Receita Total] );
        REMOVEFILTERS ( Dim_Calendario );
        Fato_Mensal[Competencia] >= Inicio;
        Fato_Mensal[Competencia] <= MesRef
    )
RETURN
IF ( Meses >= 12; Valor )''')
medida("Competencias na Janela Movel", '''Competencias na Janela Movel =
VAR MesRef = DATE ( YEAR ( MAX ( Dim_Calendario[Data] ) ); MONTH ( MAX ( Dim_Calendario[Data] ) ); 1 )
VAR Inicio = EDATE ( MesRef; -11 )
RETURN
CALCULATE (
    DISTINCTCOUNT ( Fato_Mensal[Competencia] );
    REMOVEFILTERS ( Dim_Calendario );
    Fato_Mensal[Competencia] >= Inicio;
    Fato_Mensal[Competencia] <= MesRef
)''')
medida("Resultado 12M Anterior", '''Resultado 12M Anterior =
VAR MesRef = DATE ( YEAR ( MAX ( Dim_Calendario[Data] ) ); MONTH ( MAX ( Dim_Calendario[Data] ) ); 1 )
VAR FimAnterior = EDATE ( MesRef; -12 )
VAR InicioAnterior = EDATE ( MesRef; -23 )
VAR Meses =
    CALCULATE (
        DISTINCTCOUNT ( Fato_Mensal[Competencia] );
        REMOVEFILTERS ( Dim_Calendario );
        Fato_Mensal[Competencia] >= InicioAnterior;
        Fato_Mensal[Competencia] <= FimAnterior
    )
VAR Valor =
    CALCULATE (
        [Resultado];
        REMOVEFILTERS ( Dim_Calendario );
        Fato_Mensal[Competencia] >= InicioAnterior;
        Fato_Mensal[Competencia] <= FimAnterior
    )
RETURN
IF ( Meses >= 12; Valor )''')
medida("Variacao Absoluta vs Ciclo Movel Anterior", '''Variacao Absoluta vs Ciclo Movel Anterior =
[Resultado Movel 12M] - [Resultado 12M Anterior]''')
medida("Variacao Percentual vs Ciclo Movel Anterior", '''Variacao Percentual vs Ciclo Movel Anterior =
DIVIDE (
    [Variacao Absoluta vs Ciclo Movel Anterior];
    ABS ( [Resultado 12M Anterior] )
)''')
gestao("Como interpretar a evolucao movel: "
       "<strong>Deterioracao</strong> = Resultado Movel 12M caindo mes a mes (variacao negativa). "
       "<strong>Recuperacao</strong> = Resultado Movel 12M subindo. "
       "<strong>Deficit persistente</strong> = deficit movel positivo por varios meses seguidos. "
       "<strong>Deficit pontual</strong> = um unico mes deficitario que logo volta ao equilibrio. "
       "<strong>Aumento da sinistralidade</strong> = Sinistralidade Movel 12M em tendencia de alta. "
       "<strong>Crescimento insuficiente do aporte</strong> = resultado piora mesmo com aporte estavel ou "
       "crescendo menos que a despesa.")

# ---- Grupo 8
sec("g8", "Grupo 8 - Ciclo contratual fixo", 3)
p("No ciclo, o filtro vem das colunas de ciclo (etapa F) colocadas no visual - por isso removemos o "
  "calendario, mantendo apenas o recorte do ciclo.")
medida("Competencias no Ciclo", '''Competencias no Ciclo =
CALCULATE ( DISTINCTCOUNT ( Fato_Mensal[Competencia] ); REMOVEFILTERS ( Dim_Calendario ) )''')
medida("Receita Total do Ciclo", '''Receita Total do Ciclo =
CALCULATE ( [Receita Total]; REMOVEFILTERS ( Dim_Calendario ) )''')
medida("Aporte do Ciclo", '''Aporte do Ciclo =
CALCULATE ( [Aporte do Patrocinador]; REMOVEFILTERS ( Dim_Calendario ) )''')
medida("Despesa Assistencial do Ciclo", '''Despesa Assistencial do Ciclo =
CALCULATE ( [Despesa Assistencial Liquida]; REMOVEFILTERS ( Dim_Calendario ) )''')
medida("Despesa Administrativa do Ciclo", '''Despesa Administrativa do Ciclo =
CALCULATE ( [Despesa Administrativa]; REMOVEFILTERS ( Dim_Calendario ) )''')
medida("Despesa Total do Ciclo", '''Despesa Total do Ciclo =
CALCULATE ( [Despesa Total]; REMOVEFILTERS ( Dim_Calendario ) )''')
medida("Resultado do Ciclo", '''Resultado do Ciclo =
CALCULATE ( [Resultado]; REMOVEFILTERS ( Dim_Calendario ) )''')
medida("Sinistralidade do Ciclo", '''Sinistralidade do Ciclo =
CALCULATE (
    DIVIDE ( [Despesa Assistencial Liquida]; [Receita de Contraprestacoes] );
    REMOVEFILTERS ( Dim_Calendario )
)''')
medida("Indice Combinado do Ciclo", '''Indice Combinado do Ciclo =
CALCULATE (
    DIVIDE ( [Despesa Total]; [Receita Total] );
    REMOVEFILTERS ( Dim_Calendario )
)''')
medida("Necessidade de Aporte do Ciclo", '''Necessidade de Aporte do Ciclo =
CALCULATE ( [Insuficiencia do Aporte]; REMOVEFILTERS ( Dim_Calendario ) )''')
medida("Deficit Oficial do Ciclo", '''Deficit Oficial do Ciclo =
IF ( [Competencias no Ciclo] = 12; MAX ( 0; -[Resultado do Ciclo] ) )''')
medida("Superavit Oficial do Ciclo", '''Superavit Oficial do Ciclo =
IF ( [Competencias no Ciclo] = 12; MAX ( 0; [Resultado do Ciclo] ) )''')
medida("Status do Ciclo", '''Status do Ciclo =
VAR N = [Competencias no Ciclo]
VAR Res = [Resultado do Ciclo]
VAR Rec = [Receita Total do Ciclo]
VAR DefRel = DIVIDE ( MAX ( 0; -Res ); Rec )
VAR LimAt = MAX ( Parametros_Gerais[LimiteAtencao] )
VAR LimCrit = MAX ( Parametros_Gerais[LimiteCritico] )
RETURN
SWITCH (
    TRUE ();
    N < 12; "Ciclo em andamento";
    Res >= 0; "Equilibrado";
    DefRel <= LimAt; "Atencao";
    DefRel <= LimCrit; "Critico";
    "Critico severo"
)''')
warn("O <strong>Deficit/Superavit Oficial do Ciclo</strong> so aparece com exatamente 12 competencias. "
     "Ciclos incompletos ficam como <em>Ciclo em andamento</em> (medida em branco no oficial). Filtre "
     "sempre <code>RotuloCiclo &ne; 'Competencia invalida'</code> nos visuais de ciclo.")

# ---- Grupo 9
sec("g9", "Grupo 9 - Comparacao entre convenios", 3)
p("Na pagina comparativa, cada linha e um convenio (usando sua propria ultima competencia). Para que a "
  "linha de TOTAL some corretamente e os percentuais nao sejam somados, use as medidas <em>Consolidado</em> "
  "abaixo, que iteram convenio a convenio.")
medida("Receita Total 12M (Consolidado)", '''Receita Total 12M (Consolidado) =
SUMX ( VALUES ( Dim_Convenio[IdConvenio] ); [Receita Total 12M] )''')
medida("Despesa Total 12M (Consolidado)", '''Despesa Total 12M (Consolidado) =
SUMX ( VALUES ( Dim_Convenio[IdConvenio] ); [Despesa Total 12M] )''')
medida("Resultado 12M (Consolidado)", '''Resultado 12M (Consolidado) =
SUMX ( VALUES ( Dim_Convenio[IdConvenio] ); [Resultado 12M] )''')
medida("Deficit 12M (Consolidado)", '''Deficit 12M (Consolidado) =
SUMX ( VALUES ( Dim_Convenio[IdConvenio] ); [Deficit 12M] )''')
medida("Receita de Contraprestacoes 12M (Consolidado)", '''Receita de Contraprestacoes 12M (Consolidado) =
SUMX ( VALUES ( Dim_Convenio[IdConvenio] ); [Receita de Contraprestacoes 12M] )''')
medida("Despesa Assistencial Liquida 12M (Consolidado)", '''Despesa Assistencial Liquida 12M (Consolidado) =
SUMX ( VALUES ( Dim_Convenio[IdConvenio] ); [Despesa Assistencial Liquida 12M] )''')
medida("Sinistralidade 12M (Consolidado)", '''Sinistralidade 12M (Consolidado) =
DIVIDE (
    [Despesa Assistencial Liquida 12M (Consolidado)];
    [Receita de Contraprestacoes 12M (Consolidado)]
)''')
medida("Indice Combinado 12M (Consolidado)", '''Indice Combinado 12M (Consolidado) =
DIVIDE (
    [Despesa Total 12M (Consolidado)];
    [Receita Total 12M (Consolidado)]
)''')
medida("Ranking Deficit 12M", '''Ranking Deficit 12M =
IF (
    NOT ISBLANK ( [Deficit 12M] );
    RANKX ( ALLSELECTED ( Dim_Convenio[IdConvenio] ); [Deficit 12M]; ; DESC; DENSE )
)''')
medida("Ranking Sinistralidade 12M", '''Ranking Sinistralidade 12M =
IF (
    NOT ISBLANK ( [Sinistralidade 12M] );
    RANKX ( ALLSELECTED ( Dim_Convenio[IdConvenio] ); [Sinistralidade 12M]; ; DESC; DENSE )
)''')
gestao("<strong>Por que Consolidado?</strong> A medida <code>[Deficit 12M]</code> normal, na linha de total "
       "da matriz, usaria a maior competencia global e uma unica janela - resultado errado. O "
       "<code>SUMX ( VALUES ( ... ) )</code> forca o Power BI a calcular convenio por convenio e somar, "
       "respeitando a ultima competencia de cada um. Para taxas (sinistralidade, indice combinado), o "
       "consolidado divide os acumulados - nunca soma percentuais.")

# ---- Grupo 10
sec("g10", "Grupo 10 - Textos explicativos automaticos", 3)
medida("Texto Resumo Executivo", '''Texto Resumo Executivo =
VAR Meses = [Meses Disponiveis 12M]
VAR NomeConv = SELECTEDVALUE ( Dim_Convenio[Convenio]; "o convenio selecionado" )
VAR Ultima = [Ultima Competencia]
VAR MesRef = FORMAT ( Ultima; "mmmm 'de' yyyy" )
VAR Rec = [Receita Total 12M]
VAR Desp = [Despesa Total 12M]
VAR Res = [Resultado 12M]
VAR Sin = [Sinistralidade 12M]
VAR Meta = [Meta de Sinistralidade]
VAR DesvioPP = ( Sin - Meta ) * 100
VAR SituacaoResultado =
    IF (
        Res < 0;
        "resultando em deficit de " & FORMAT ( -Res; "R$ #.##0,00" );
        "resultando em superavit de " & FORMAT ( Res; "R$ #.##0,00" )
    )
VAR SituacaoMeta =
    IF (
        DesvioPP >= 0;
        "ficando " & FORMAT ( DesvioPP; "0,0" ) & " pontos percentuais acima da meta contratual";
        "ficando " & FORMAT ( -DesvioPP; "0,0" ) & " pontos percentuais abaixo da meta contratual"
    )
RETURN
IF (
    Meses < 12;
    "O convenio " & NomeConv & " ainda nao possui 12 competencias completas (foram encontradas "
        & Meses & "). Historico insuficiente para a janela movel de 12 meses.";
    "No periodo de 12 meses encerrado em " & MesRef & ", o convenio " & NomeConv
        & " apresentou receita total de " & FORMAT ( Rec; "R$ #.##0,00" )
        & " e despesa total de " & FORMAT ( Desp; "R$ #.##0,00" ) & ", " & SituacaoResultado
        & ". A sinistralidade foi de " & FORMAT ( Sin; "0,0%" ) & ", " & SituacaoMeta & "."
)''')
medida("Texto Diagnostico do Patrocinio", '''Texto Diagnostico do Patrocinio =
VAR Meses = [Meses Disponiveis 12M]
VAR Sin = [Sinistralidade 12M]
VAR Meta = [Meta de Sinistralidade]
VAR PesoAdmin = DIVIDE ( [Despesa Administrativa 12M]; [Receita Total 12M] )
VAR Insuf = [Insuficiencia do Aporte 12M]
RETURN
IF (
    Meses < 12;
    "Historico insuficiente para diagnostico.";
    SWITCH (
        TRUE ();
        Insuf <= 0; "O aporte realizado foi suficiente para cobrir a necessidade de patrocinio do periodo.";
        Sin > Meta; "O deficit decorre principalmente de sinistralidade acima da meta: a despesa assistencial consome mais receita de contraprestacoes do que o previsto.";
        PesoAdmin > 0,15; "O deficit esta associado a despesas administrativas elevadas em relacao a receita total.";
        "O deficit decorre de receita insuficiente dos beneficiarios frente a despesa total, exigindo recomposicao do aporte."
    )
)''')
gestao("<strong>Objetivo:</strong> gerar frases prontas para quem nao domina atuaria. Coloque a medida em um "
       "visual de <em>Cartao</em> (para uma linha) ou <em>Cartao de varias linhas</em>. "
       "<strong>Erro comum:</strong> esquecer as aspas simples em <code>'de'</code> dentro do FORMAT de "
       "data - sem elas o 'd' vira dia.")

# ---- Auxiliares detalhamento mensal
sec("g11", "Medidas auxiliares para o detalhamento mensal (Pagina 5)", 3)
medida("Receita por Beneficiario", '''Receita por Beneficiario =
DIVIDE ( [Receita Total]; [Beneficiarios Medios] )''')
medida("Resultado Acumulado", '''Resultado Acumulado =
CALCULATE (
    [Resultado];
    FILTER (
        ALLSELECTED ( Dim_Calendario[Data] );
        Dim_Calendario[Data] <= MAX ( Dim_Calendario[Data] )
    )
)''')
gestao("<strong>Receita por Beneficiario</strong>: ticket medio por vida no mes. <strong>Resultado "
       "Acumulado</strong>: soma progressiva do resultado ao longo dos meses selecionados - ideal para ver "
       "quando o convenio 'virou' para o vermelho. <code>ALLSELECTED</code> respeita os filtros da pagina "
       "mas ignora o contexto de linha do proprio grafico, permitindo o acumulado correr mes a mes.")

# ---------------------------------------------------------------------
# ETAPA I - PAGINAS
# ---------------------------------------------------------------------
sec("paginas", "12. Etapa I - Paginas do relatorio")
where("Volte a Exibicao de Relatorio (primeiro icone). Use a barra inferior de <strong>abas de "
      "pagina</strong> para criar 6 paginas (botao +). Arraste os visuais do painel <strong>Visualizacoes</strong> "
      "e solte os campos/medidas indicados.")

sec("pag1", "Pagina 1 - Visao Executiva", 3)
p("<strong>Segmentadores</strong> (visual 'Segmentacao de dados'):")
ul([
    "Convenio &rarr; <code>Dim_Convenio[Convenio]</code>",
    "Patrocinador &rarr; <code>Dim_Convenio[Patrocinador]</code>",
    "Competencia final &rarr; <code>Dim_Calendario[MesAno]</code> (opcional, para simular fechamento passado)",
    "Status do equilibrio &rarr; use a medida <code>[Status do Equilibrio 12M]</code> num visual de filtro, "
    "ou crie um segmentador sobre um convenio agrupado por status.",
])
p("<strong>Cartoes</strong> (visual 'Cartao'):")
ul([
    "Ultima competencia &rarr; <code>[Ultima Competencia (Texto)]</code>",
    "Meses disponiveis &rarr; <code>[Meses Disponiveis 12M]</code>",
    "Receita total 12M &rarr; <code>[Receita Total 12M]</code>",
    "Despesa total 12M &rarr; <code>[Despesa Total 12M]</code>",
    "Resultado 12M &rarr; <code>[Resultado 12M]</code>",
    "Deficit do patrocinador &rarr; <code>[Insuficiencia do Aporte 12M]</code>",
    "Sinistralidade 12M &rarr; <code>[Sinistralidade 12M]</code>",
    "Indice combinado 12M &rarr; <code>[Indice Combinado 12M]</code>",
    "Beneficiarios medios &rarr; <code>[Beneficiarios Medios 12M]</code>",
    "Aporte adicional medio mensal &rarr; <code>[Aporte Adicional Medio Mensal 12M]</code>",
    "Status do equilibrio &rarr; <code>[Status do Equilibrio 12M]</code>",
])
p("<strong>Graficos:</strong>")
ul([
    "Evolucao do resultado movel 12M: grafico de linhas, eixo <code>MesAno</code>, valor <code>[Resultado Movel 12M]</code>.",
    "Evolucao da sinistralidade movel: linhas, eixo <code>MesAno</code>, valor <code>[Sinistralidade Movel 12M]</code>.",
    "Receita total vs despesa total: colunas agrupadas, eixo <code>MesAno</code>, valores <code>[Receita Total]</code> e <code>[Despesa Total]</code>.",
    "Aporte realizado vs necessidade: colunas, valores <code>[Aporte do Patrocinador 12M]</code> e <code>[Necessidade Bruta de Patrocinio 12M]</code>.",
    "Composicao da despesa: rosca/pizza com <code>[Despesa Assistencial Liquida 12M]</code> e <code>[Despesa Administrativa 12M]</code>.",
    "Composicao da receita: rosca/pizza com <code>[Receita de Contraprestacoes 12M]</code>, <code>[Aporte do Patrocinador 12M]</code> e <code>[Outras Receitas 12M]</code>.",
])
p("<strong>Texto explicativo automatico:</strong> visual 'Cartao de varias linhas' (ou 'Cartao') com a "
  "medida <code>[Texto Resumo Executivo]</code>.")
gestao("Coloque um segmentador de convenio de selecao unica no topo. Como as medidas 12M usam a ultima "
       "competencia de cada convenio, ao trocar o convenio todos os cartoes e o texto se atualizam "
       "automaticamente.")

sec("pag2", "Pagina 2 - Comparativo dos convenios", 3)
p("Visual 'Matriz'. Em <strong>Linhas</strong>: <code>Dim_Convenio[Convenio]</code> e "
  "<code>Dim_Convenio[Patrocinador]</code>. Em <strong>Valores</strong> (use as versoes Consolidado nas "
  "colunas somaveis para o total ficar correto):")
ul([
    "<code>[Ultima Competencia (Texto)]</code>",
    "<code>[Meses Disponiveis 12M]</code>",
    "<code>[Beneficiarios Medios 12M]</code>",
    "<code>[Receita Total 12M (Consolidado)]</code>",
    "<code>[Despesa Total 12M (Consolidado)]</code>",
    "<code>[Resultado 12M (Consolidado)]</code>",
    "<code>[Deficit 12M (Consolidado)]</code>",
    "<code>[Deficit sobre Receita 12M]</code>",
    "<code>[Sinistralidade 12M (Consolidado)]</code>",
    "<code>[Meta de Sinistralidade]</code>",
    "<code>[Indice Combinado 12M (Consolidado)]</code>",
    "<code>[Status do Equilibrio 12M]</code>",
])
ul([
    "Ranking dos maiores deficits: matriz/tabela ordenada por <code>[Deficit 12M]</code> desc, ou coluna <code>[Ranking Deficit 12M]</code>.",
    "Ranking das maiores sinistralidades: coluna <code>[Ranking Sinistralidade 12M]</code>.",
    "Dispersao sinistralidade x beneficiarios: grafico de dispersao, X = <code>[Beneficiarios Medios 12M]</code>, Y = <code>[Sinistralidade 12M]</code>, detalhes = <code>Convenio</code>.",
    "Dispersao deficit% x tamanho: X = <code>[Receita Total 12M]</code>, Y = <code>[Deficit sobre Receita 12M]</code>, detalhes = <code>Convenio</code>.",
    "Formatacao condicional por status: veja etapa J (cor de fundo por <code>[Cor do Status 12M]</code>).",
])

sec("pag3", "Pagina 3 - Analise do patrocinio", 3)
ul([
    "Cartoes: <code>[Receita sem Aporte 12M]</code>, <code>[Necessidade Bruta de Patrocinio 12M]</code>, "
    "<code>[Aporte do Patrocinador 12M]</code>, <code>[Insuficiencia do Aporte 12M]</code>, "
    "<code>[Excedente do Aporte 12M]</code>, <code>[Aporte Adicional Medio Mensal 12M]</code>, "
    "<code>[Reajuste Necessario do Aporte 12M]</code> (percentual de recomposicao).",
    "Grafico de colunas comparando <code>[Necessidade Bruta de Patrocinio 12M]</code>, "
    "<code>[Aporte do Patrocinador 12M]</code> e <code>[Insuficiencia do Aporte 12M]</code>.",
    "Cartao com <code>[Texto Diagnostico do Patrocinio]</code>.",
])
gestao("Como descobrir a causa do deficit: (1) <strong>aporte abaixo do necessario</strong> = Insuficiencia "
       "&gt; 0 com sinistralidade dentro da meta; (2) <strong>despesa assistencial excessiva</strong> = "
       "Sinistralidade 12M acima da meta; (3) <strong>receita insuficiente dos beneficiarios</strong> = "
       "Receita por Beneficiario baixa/estagnada; (4) <strong>despesa administrativa elevada</strong> = peso "
       "administrativo alto na composicao; (5) <strong>reducao da populacao</strong> = Beneficiarios Medios "
       "caindo; (6) <strong>aumento do custo por beneficiario</strong> = CPEx Assistencial 12M subindo.")

sec("pag4", "Pagina 4 - Ciclo contratual", 3)
p("Matriz com <code>Fato_Mensal[RotuloCiclo]</code> (ou <code>NumeroCiclo</code>) nas linhas. Filtre a "
  "pagina para <code>RotuloCiclo &ne; \"Competencia invalida\"</code>. Valores:")
ul([
    "<code>NumeroCiclo</code>, <code>InicioCicloCompetencia</code>, <code>FimCicloCompetencia</code>",
    "<code>[Competencias no Ciclo]</code>, <code>[Receita Total do Ciclo]</code>, <code>[Aporte do Ciclo]</code>,"
    " <code>[Despesa Assistencial do Ciclo]</code>, <code>[Despesa Administrativa do Ciclo]</code>,"
    " <code>[Resultado do Ciclo]</code>, <code>[Deficit Oficial do Ciclo]</code>, <code>[Superavit Oficial do Ciclo]</code>,"
    " <code>[Sinistralidade do Ciclo]</code>, <code>[Indice Combinado do Ciclo]</code>, <code>[Status do Ciclo]</code>.",
    "Comparacao com os dois ciclos anteriores: coloque <code>RotuloCiclo</code> no eixo de um grafico de "
    "colunas com <code>[Resultado do Ciclo]</code> - os ciclos aparecem lado a lado.",
])

sec("pag5", "Pagina 5 - Detalhamento mensal", 3)
p("Matriz com <code>Dim_Calendario[MesAno]</code> nas linhas (selecione um convenio no segmentador). "
  "Valores: <code>[Beneficiarios Medios]</code>, <code>[Receita de Contraprestacoes]</code>, "
  "<code>[Aporte do Patrocinador]</code>, <code>[Outras Receitas]</code>, <code>[Receita Total]</code>, "
  "<code>[Despesa Assistencial Bruta]</code>, <code>[Recuperacoes Assistenciais]</code>, "
  "<code>[Despesa Assistencial Liquida]</code>, <code>[Despesa Administrativa]</code>, "
  "<code>[Despesa Total]</code>, <code>[Resultado]</code>, <code>[Sinistralidade]</code>, "
  "<code>[Indice Combinado]</code>, <code>[CPEx Assistencial]</code>.")
ul([
    "Evolucao de beneficiarios: linhas, valor <code>[Beneficiarios Medios]</code>.",
    "Receita por beneficiario: linhas, valor <code>[Receita por Beneficiario]</code>.",
    "Custo assistencial por beneficiario: linhas, valor <code>[CPEx Assistencial]</code>.",
    "Sinistralidade mensal: linhas, valor <code>[Sinistralidade]</code>.",
    "Resultado mensal: colunas, valor <code>[Resultado]</code>.",
    "Resultado acumulado: linhas, valor <code>[Resultado Acumulado]</code>.",
])

sec("pag6", "Pagina 6 - Qualidade da base", 3)
p("Traga a consulta <code>QA_ControleQualidade</code> como tabela e mostre-a inteira (visual 'Tabela'). "
  "Complemente com cartoes:")
ul([
    "Quantidade de duplicidades, convenios sem cadastro, meses ausentes, valores negativos, datas "
    "invalidas, convenios sem meta, convenios sem inicio de ciclo (cada um lido da tabela QA).",
    "Ultima data de atualizacao: cartao com uma medida <code>Ultima Atualizacao = MAX ( Fato_Mensal[DataCarga] )</code>.",
])
note("Crie tambem a medida auxiliar: <code>Ultima Atualizacao = MAX ( Fato_Mensal[DataCarga] )</code> na "
     "tabela _Medidas para alimentar o cartao de ultima atualizacao.")

# ---------------------------------------------------------------------
# ETAPA J - VISUAL
# ---------------------------------------------------------------------
sec("visual", "13. Etapa J - Formatacao e identidade visual")
p("Layout sugerido: cabecalho azul institucional, cartoes claros com titulo em maiusculas, graficos "
  "limpos, semaforo de cores por status.")
raw('<div class="paleta">')
for cor, rot in [("#2E9E5B", "Equilibrado"), ("#E5A100", "Atencao"), ("#E5662E", "Critico"),
                 ("#B22222", "Critico severo"), ("#8A8A8A", "Insuficiente / em andamento"),
                 ("#1A4F78", "Institucional"), ("#2D6A9F", "Destaque")]:
    raw(f'<div class="swatch"><span style="background:{cor}"></span>{cor}<br><small>{rot}</small></div>')
raw("</div>")
sec("visual-cond", "Formatacao condicional por valor de campo", 3)
where("Selecione a matriz &rarr; painel <strong>Formatar visual</strong> &rarr; <strong>Celulas</strong> "
      "(ou Elementos/Cor de fundo) &rarr; abra a formatacao condicional (fx) &rarr; em <strong>Formatar "
      "estilo</strong> escolha <strong>Valor do campo</strong> &rarr; selecione a medida "
      "<code>[Cor do Status 12M]</code>.")
ok("As celulas/linhas passam a colorir automaticamente conforme o status. O mesmo vale para a cor da fonte "
   "dos cartoes (fx &rarr; Valor do campo &rarr; [Cor do Status 12M]).")
sec("visual-fmt", "Formatos dos campos", 3)
ul([
    "Valores financeiros: formato Moeda, simbolo R$, 2 casas (ou 0 casas para milhoes). Em medidas, "
    "use <em>Ferramentas de Medida &rarr; Formato &rarr; Moeda</em>.",
    "Percentuais: 1 casa decimal (ex.: 94,3%).",
    "Competencias: <code>mmm/aaaa</code> (mai/2026).",
    "Indice de cobertura: personalizado <code>0,00\"x\"</code> (ex.: 0,97x).",
    "Valores por beneficiario: Moeda R$ com 2 casas.",
])
note("Para formatar o indice de cobertura como 0,00x: selecione a medida &rarr; Ferramentas de Medida "
     "&rarr; Formato &rarr; Personalizado &rarr; digite <code>0,00\"x\"</code>.")

# ---------------------------------------------------------------------
# ETAPA K - VALIDACOES
# ---------------------------------------------------------------------
sec("validacoes", "14. Etapa K - Roteiro de validacao")
p("Faca estes 13 testes antes de liberar o relatorio. Use os dados ficticios da etapa L, cujos resultados "
  "esperados voce ja conhece.")
ol([
    "Resultado = Receita Total &minus; Despesa Total (confira num mes qualquer).",
    "Deficit = MAX(0; &minus;Resultado): quando o resultado e positivo, deficit deve ser 0.",
    "Superavit = MAX(0; Resultado): quando o resultado e negativo, superavit deve ser 0.",
    "Sinistralidade nao usa aporte: aumente o aporte ficticio e confirme que a sinistralidade NAO muda.",
    "Indice combinado usa receita total: confirme Despesa Total / Receita Total.",
    "Janela 12M tem 12 competencias: <code>[Meses Disponiveis 12M]</code> = 12 para convenios com &ge; 12 meses.",
    "Ciclo oficial tem exatamente 12: <code>[Deficit Oficial do Ciclo]</code> so aparece no ciclo completo.",
    "Cada convenio usa sua ultima competencia: na matriz, os dois convenios devem mostrar competencias "
    "finais diferentes (fev/2026 e abr/2026 no exemplo).",
    "Sem soma de percentuais: a sinistralidade 12M deve bater com Despesa Assist. Liquida 12M / Receita "
    "Contraprestacoes 12M, e nao com a media das mensais.",
    "Total da matriz = soma dos convenios: o total de <code>[Deficit 12M (Consolidado)]</code> = soma dos "
    "deficits individuais.",
    "Filtro de calendario nao muda os 12M: aplique um filtro de mes e confirme que os cartoes 12M nao se "
    "alteram (pois usam REMOVEFILTERS do calendario).",
    "Convenios com &lt; 12 meses: status = 'Historico insuficiente' e cartoes 12M em branco.",
    "Ciclos incompletos: status = 'Ciclo em andamento' e oficial em branco.",
])

# ---------------------------------------------------------------------
# ETAPA L - DADOS FICTICIOS
# ---------------------------------------------------------------------
sec("dados", "15. Etapa L - Dados ficticios para teste")
p("Dois convenios com inicios diferentes e 14 competencias cada (um ciclo completo + inicio do seguinte). "
  "CONV-0001 comeca a deteriorar (despesa crescente) e fica em <em>Atencao</em>; CONV-0002 fica "
  "equilibrado/superavitario.")
where("Crie duas consultas em branco no Power Query: <code>Dim_Convenio</code> e <code>Fato_Mensal</code> "
      "(substituindo as vazias da etapa A, ou aponte a etapa B para <code>Fato_Mensal_Origem</code> = esta "
      "tabela). Cole os codigos abaixo no Editor Avancado.")
code('''let
    Fonte = Table.FromRecords({
        [IdConvenio = "CONV-0001", Convenio = "Prefeitura Municipal de Exemplo",
         Patrocinador = "Prefeitura Municipal de Exemplo", Contrato = "Termo no 001/2026",
         DataInicioCiclo = #date(2025, 1, 1), MetaSinistralidade = 0.88, MetaIndiceCombinado = 1.00,
         MetaResultadoCiclo = 0, Ativo = "Sim", Observacao = "Convenio exemplo em atencao"],
        [IdConvenio = "CONV-0002", Convenio = "Instituto Saude Exemplo",
         Patrocinador = "Fundacao Exemplo", Contrato = "Termo no 002/2026",
         DataInicioCiclo = #date(2025, 3, 1), MetaSinistralidade = 0.85, MetaIndiceCombinado = 1.00,
         MetaResultadoCiclo = 0, Ativo = "Sim", Observacao = "Convenio exemplo equilibrado"]
    }),
    Tipos = Table.TransformColumnTypes(
        Fonte,
        {
            {"IdConvenio", type text}, {"Convenio", type text}, {"Patrocinador", type text},
            {"Contrato", type text}, {"DataInicioCiclo", type date}, {"MetaSinistralidade", type number},
            {"MetaIndiceCombinado", type number}, {"MetaResultadoCiclo", type number},
            {"Ativo", type text}, {"Observacao", type text}
        }
    )
in
    Tipos''', caption="Dim_Convenio (dados ficticios)", lang="Power Query (M)")
code('''let
    Conv1 = List.Transform(
        {0 .. 13},
        (i) =>
            [
                IdConvenio = "CONV-0001",
                Competencia = Date.AddMonths(#date(2025, 1, 1), i),
                BeneficiariosMedios = 1000,
                ReceitaContraprestacoes = 200000,
                AportePatrocinador = 15000,
                OutrasReceitas = 1000,
                DespesaAssistencialBruta = 185000 + i * 2000,
                RecuperacoesAssistenciais = 2000,
                DespesaAdministrativa = 30000,
                Observacao = "Dados ficticios",
                DataCarga = #date(2026, 3, 1)
            ]
    ),
    Conv2 = List.Transform(
        {0 .. 13},
        (i) =>
            [
                IdConvenio = "CONV-0002",
                Competencia = Date.AddMonths(#date(2025, 3, 1), i),
                BeneficiariosMedios = 500,
                ReceitaContraprestacoes = 120000,
                AportePatrocinador = 25000,
                OutrasReceitas = 500,
                DespesaAssistencialBruta = 100000,
                RecuperacoesAssistenciais = 1000,
                DespesaAdministrativa = 18000,
                Observacao = "Dados ficticios",
                DataCarga = #date(2026, 5, 1)
            ]
    ),
    Todos = List.Combine({Conv1, Conv2}),
    Tabela = Table.FromRecords(Todos),
    Tipos = Table.TransformColumnTypes(
        Tabela,
        {
            {"IdConvenio", type text}, {"Competencia", type date},
            {"BeneficiariosMedios", type number}, {"ReceitaContraprestacoes", type number},
            {"AportePatrocinador", type number}, {"OutrasReceitas", type number},
            {"DespesaAssistencialBruta", type number}, {"RecuperacoesAssistenciais", type number},
            {"DespesaAdministrativa", type number}, {"Observacao", type text}, {"DataCarga", type date}
        }
    ),
    Chave = Table.AddColumn(
        Tipos, "ChaveConvComp",
        each [IdConvenio] & "|" & Date.ToText([Competencia], "yyyy-MM"), type text
    )
in
    Chave''', caption="Fato_Mensal (dados ficticios - 28 linhas)", lang="Power Query (M)")
ok("Resultados esperados dos dados ficticios: CONV-0001 ultima competencia = fev/2026, deficit 12M pequeno "
   "(status Atencao), sinistralidade acima de 88%. CONV-0002 ultima competencia = abr/2026, superavit, "
   "sinistralidade ~82,5% (abaixo da meta de 85%). Cada convenio tem 14 competencias: 1 ciclo completo + 2 "
   "meses do ciclo seguinte (em andamento).")

# ---------------------------------------------------------------------
# FECHAMENTO
# ---------------------------------------------------------------------
sec("fechamento", "16. Fechamento: diagrama, listas e checklists")

sec("fim-diagrama", "16.1 - Diagrama do modelo de dados", 3)
raw('''<div class="diagrama">
  <div class="dbox dim">Dim_Convenio<small>IdConvenio (PK)</small></div>
  <div class="dbox dim">Dim_Calendario<small>Data (PK)</small></div>
  <div class="dseta">&darr; 1:muitos</div>
  <div class="dseta">&darr; 1:muitos</div>
  <div class="dbox fato">Fato_Mensal<small>IdConvenio &bull; Competencia (+ colunas de ciclo)</small></div>
  <div class="dbox solo">Parametros_Gerais<small>sem relacionamento</small></div>
  <div class="dbox solo">_Medidas<small>guarda as medidas</small></div>
</div>''')
p("Fluxo dos filtros: as dimensoes (Convenio e Calendario) filtram a Fato_Mensal em direcao unica. "
  "Parametros_Gerais e _Medidas ficam isoladas.")

sec("fim-tabelas", "16.2 - Lista completa das tabelas", 3)
ul([
    "<code>Dim_Convenio</code> (dimensao) - Power Query.",
    "<code>Fato_Mensal</code> (fato) - Power Query + colunas calculadas de ciclo.",
    "<code>Parametros_Gerais</code> (apoio, sem relacionamento) - Power Query.",
    "<code>Dim_Calendario</code> (dimensao) - tabela DAX.",
    "<code>_Medidas</code> (organizacao) - tabela DAX.",
    "<code>QA_Duplicidades</code> e <code>QA_ControleQualidade</code> (auditoria) - Power Query.",
])

sec("fim-colunas", "16.3 - Lista completa das colunas", 3)
p("<strong>Dim_Convenio:</strong> IdConvenio, Convenio, Patrocinador, Contrato, DataInicioCiclo, "
  "MetaSinistralidade, MetaIndiceCombinado, MetaResultadoCiclo, Ativo, Observacao.")
p("<strong>Fato_Mensal (origem):</strong> IdConvenio, Competencia, BeneficiariosMedios, "
  "ReceitaContraprestacoes, AportePatrocinador, OutrasReceitas, DespesaAssistencialBruta, "
  "RecuperacoesAssistenciais, DespesaAdministrativa, Observacao, DataCarga, ChaveConvComp.")
p("<strong>Fato_Mensal (colunas calculadas de ciclo):</strong> InicioContratoMes, MesesDesdeInicio, "
  "NumeroCiclo, InicioCicloCompetencia, FimCicloCompetencia, ChaveCiclo, RotuloCiclo.")
p("<strong>Dim_Calendario:</strong> Data, Ano, NumeroMes, NomeMes, MesAbrev, MesAno, AnoMesNum, "
  "Trimestre, Semestre, UltimoDiaMes.")
p("<strong>Parametros_Gerais:</strong> LimiteAtencao, LimiteCritico, MinimoMesesJanela, MetaCobertura.")

sec("fim-medidas", "16.4 - Lista completa das medidas", 3)
grupos_med = {
    "1. Basicas": ["Receita de Contraprestacoes", "Aporte do Patrocinador", "Outras Receitas",
                   "Despesa Assistencial Bruta", "Recuperacoes Assistenciais", "Despesa Administrativa",
                   "Despesa Assistencial Liquida", "Receita sem Aporte", "Receita Total", "Despesa Total",
                   "Resultado", "Deficit", "Superavit"],
    "2. Populacao e vidas-mes": ["Vidas-Mes", "Beneficiarios Medios", "CPEx Assistencial", "Resultado por Vida-Mes"],
    "3. Indicadores tecnicos": ["Sinistralidade", "Indice Combinado", "Indice de Cobertura",
                                "Deficit sobre Receita", "Necessidade Bruta de Patrocinio",
                                "Insuficiencia do Aporte", "Excedente do Aporte", "Meta de Sinistralidade"],
    "4. 12 meses": ["Ultima Competencia", "Ultima Competencia (Texto)", "Meses Disponiveis 12M",
                    "Receita de Contraprestacoes 12M", "Aporte do Patrocinador 12M", "Outras Receitas 12M",
                    "Despesa Assistencial Liquida 12M", "Despesa Administrativa 12M", "Vidas-Mes 12M",
                    "Beneficiarios Medios 12M", "Receita Total 12M", "Receita sem Aporte 12M",
                    "Despesa Total 12M", "Resultado 12M", "Deficit 12M", "Superavit 12M",
                    "Sinistralidade 12M", "Indice Combinado 12M", "Indice de Cobertura 12M",
                    "Deficit sobre Receita 12M", "CPEx Assistencial 12M", "Desvio da Sinistralidade vs Meta 12M"],
    "5. Analise do patrocinador": ["Necessidade Bruta de Patrocinio 12M", "Insuficiencia do Aporte 12M",
                                   "Excedente do Aporte 12M", "Aporte Adicional Medio Mensal 12M",
                                   "Reajuste Necessario do Aporte 12M"],
    "6. Classificacao": ["Status do Equilibrio 12M", "Cor do Status 12M"],
    "7. Evolucao movel": ["Resultado Movel 12M", "Deficit Movel 12M", "Sinistralidade Movel 12M",
                          "Indice Combinado Movel 12M", "Competencias na Janela Movel", "Resultado 12M Anterior",
                          "Variacao Absoluta vs Ciclo Movel Anterior", "Variacao Percentual vs Ciclo Movel Anterior"],
    "8. Ciclo contratual": ["Competencias no Ciclo", "Receita Total do Ciclo", "Aporte do Ciclo",
                            "Despesa Assistencial do Ciclo", "Despesa Administrativa do Ciclo",
                            "Despesa Total do Ciclo", "Resultado do Ciclo", "Sinistralidade do Ciclo",
                            "Indice Combinado do Ciclo", "Necessidade de Aporte do Ciclo",
                            "Deficit Oficial do Ciclo", "Superavit Oficial do Ciclo", "Status do Ciclo"],
    "9. Comparacao entre convenios": ["Receita Total 12M (Consolidado)", "Despesa Total 12M (Consolidado)",
                                      "Resultado 12M (Consolidado)", "Deficit 12M (Consolidado)",
                                      "Receita de Contraprestacoes 12M (Consolidado)",
                                      "Despesa Assistencial Liquida 12M (Consolidado)",
                                      "Sinistralidade 12M (Consolidado)", "Indice Combinado 12M (Consolidado)",
                                      "Ranking Deficit 12M", "Ranking Sinistralidade 12M"],
    "10. Textos e auxiliares": ["Texto Resumo Executivo", "Texto Diagnostico do Patrocinio",
                                "Receita por Beneficiario", "Resultado Acumulado", "Ultima Atualizacao"],
}
raw('<div class="lista-med">')
for g, ms in grupos_med.items():
    raw(f"<h4>{g}</h4><ul>" + "".join(f"<li>{m}</li>" for m in ms) + "</ul>")
raw("</div>")

sec("fim-ordem", "16.5 - Ordem recomendada de criacao das medidas", 3)
ol([
    "Grupo 1 (basicas) - base de tudo.",
    "Grupo 2 (populacao) e Grupo 3 (indicadores tecnicos).",
    "Ultima Competencia e Meses Disponiveis 12M (chaves da janela).",
    "Grupo 4 primitivas 12M &rarr; depois as compostas 12M.",
    "Grupo 5 (patrocinador) e Grupo 6 (classificacao/cor).",
    "Grupo 7 (evolucao movel).",
    "Grupo 8 (ciclo) - apos criar as colunas de ciclo (etapa F).",
    "Grupo 9 (consolidado/ranking) e Grupo 10 (textos e auxiliares).",
])

sec("fim-check1", "16.6 - Checklist final de implantacao", 3)
ul([
    "[ ] 3 tabelas criadas no Power Query (Dim_Convenio, Fato_Mensal, Parametros_Gerais).",
    "[ ] Transformacoes de limpeza aplicadas na Fato_Mensal.",
    "[ ] QA_Duplicidades vazia e QA_ControleQualidade com tudo zerado.",
    "[ ] Dim_Calendario criada, coluna renomeada para Data, marcada como tabela de datas.",
    "[ ] MesAno ordenado por AnoMesNum.",
    "[ ] 2 relacionamentos 1:muitos com direcao unica; Parametros_Gerais isolada.",
    "[ ] 7 colunas de ciclo criadas na Fato_Mensal.",
    "[ ] Todas as medidas dos 10 grupos criadas na tabela _Medidas.",
    "[ ] 6 paginas montadas com os visuais indicados.",
    "[ ] Formatos aplicados (moeda, %, mmm/aaaa, 0,00x) e formatacao condicional por [Cor do Status 12M].",
    "[ ] 13 testes de validacao aprovados com os dados ficticios.",
])

sec("fim-check2", "16.7 - Checklist mensal de atualizacao", 3)
ul([
    "[ ] Adicionar a nova competencia (uma linha por convenio) na origem da Fato_Mensal.",
    "[ ] Atualizar/DataCarga preenchida.",
    "[ ] Atualizar (Fechar e Aplicar) - a Dim_Calendario se estende sozinha.",
    "[ ] Conferir a Pagina 6 (Qualidade) - tudo zerado.",
    "[ ] Conferir se a Ultima Competencia de cada convenio avancou.",
    "[ ] Verificar se algum ciclo fechou 12 meses (deficit/superavit oficial passou a exibir valor).",
    "[ ] Revisar o Texto Resumo Executivo de cada convenio.",
])

sec("fim-erros", "16.8 - Principais erros de DAX e Power Query e como corrigir", 3)
raw('<table class="regras"><thead><tr><th>Sintoma</th><th>Causa</th><th>Correcao</th></tr></thead><tbody>')
erros = [
    ("Erro de divisao / Infinito", "Uso de <code>/</code> com denominador zero.", "Trocar por <code>DIVIDE ( num; den )</code>."),
    ("Percentual 12M errado", "Media simples de sinistralidades mensais.", "Dividir acumulados: Desp. Liq. 12M / Receita Contrap. 12M."),
    ("Todos os convenios com a mesma competencia", "Uso de MAX global sem REMOVEFILTERS por linha.", "Usar [Ultima Competencia] com REMOVEFILTERS(Dim_Calendario)."),
    ("Total da matriz nao bate", "Medida 12M avaliada uma vez no total.", "Usar as medidas (Consolidado) com SUMX(VALUES(...))."),
    ("Deficit 0 em vez de 'insuficiente'", "MAX(0; -Resultado) sobre resultado em branco vira 0.", "Travar com IF([Meses Disponiveis 12M] >= 12; ...)."),
    ("Meses fora de ordem no grafico", "MesAno como texto sem coluna de ordenacao.", "Classificar MesAno por AnoMesNum."),
    ("Inteligencia temporal falha", "Tabela de datas nao marcada / incompleta.", "Marcar Dim_Calendario como tabela de datas cobrindo anos inteiros."),
    ("RELATED retorna vazio", "Sem relacionamento ativo Dim_Convenio &rarr; Fato_Mensal.", "Criar/ativar o relacionamento 1:muitos."),
    ("Erro de tipo no Power Query", "Decimal com virgula em M.", "Em M usar ponto (0.88); virgula so separa itens de lista."),
    ("Competencias nao casam com o calendario", "Competencia com dia diferente de 1.", "Aplicar Date.StartOfMonth na Competencia."),
    ("FORMAT de data mostra dia errado", "'de' sem aspas simples no FORMAT.", "Escrever FORMAT ( data; \"mmmm 'de' yyyy\" )."),
    ("Ciclo com mais/menos de 12 meses", "Contagem por ano-calendario.", "Usar as colunas de ciclo (MesesDesdeInicio / NumeroCiclo)."),
]
for a, b, c in erros:
    raw(f"<tr><td>{a}</td><td>{b}</td><td>{c}</td></tr>")
raw("</tbody></table>")

p('<em>Fim do guia. Bons estudos e boa implantacao!</em>')

# =====================================================================
# MONTAGEM DA PAGINA
# =====================================================================
BODY = "\n".join(H)

CSS = """
    *{box-sizing:border-box;}
    body{font-family:Arial,Helvetica,sans-serif;background:#f0f4f8;margin:0;padding:0;color:#233;line-height:1.55;}
    header{background:linear-gradient(135deg,#1a4f78,#2d6a9f);color:#fff;padding:20px 30px;display:flex;align-items:center;gap:16px;position:sticky;top:0;z-index:50;box-shadow:0 2px 8px rgba(0,0,0,.15);}
    header a{color:#fff;text-decoration:none;font-size:1.4rem;}
    header h1{margin:0;font-size:1.25rem;}
    main{padding:28px 20px 80px;max-width:1000px;margin:0 auto;}
    .intro{background:#fff;border-radius:12px;padding:20px 24px;box-shadow:0 2px 8px rgba(0,0,0,.06);margin-bottom:26px;}
    h2.sec2{font-size:1.25rem;color:#1a4f78;margin:38px 0 14px;padding:10px 16px;background:#e8f2fb;border-left:5px solid #2d6a9f;border-radius:8px;scroll-margin-top:70px;}
    h3.sec3{font-size:1.05rem;color:#2d6a9f;margin:26px 0 10px;padding-bottom:6px;border-bottom:2px solid #dde8f0;scroll-margin-top:70px;}
    h4{color:#1a4f78;margin:16px 0 6px;font-size:0.98rem;}
    p{margin:10px 0;}
    ul,ol{margin:10px 0 10px 4px;padding-left:22px;}
    li{margin:5px 0;}
    code{background:#eef3f8;color:#1a4f78;padding:1px 5px;border-radius:4px;font-family:Consolas,Monaco,monospace;font-size:0.88em;}
    a{color:#2d6a9f;}
    .toc{background:#fff;border-radius:12px;padding:16px 22px;box-shadow:0 2px 8px rgba(0,0,0,.06);margin-bottom:20px;}
    .toc ul{columns:2;-webkit-columns:2;margin:0;}
    .toc a{text-decoration:none;}
    .toc a:hover{text-decoration:underline;}
    .callout{border-radius:10px;padding:12px 16px;margin:14px 0;font-size:0.9rem;border:1px solid;}
    .callout strong{display:block;margin-bottom:4px;font-size:0.82rem;text-transform:uppercase;letter-spacing:.04em;}
    .callout.note{background:#f0f6fc;border-color:#bcd6ef;color:#1a4f78;}
    .callout.gestao{background:#f2fbf5;border-color:#b7e3c6;color:#1d6b3d;}
    .callout.warn{background:#fff8e8;border-color:#f5d888;color:#7a5500;}
    .callout.ok{background:#eefaf1;border-color:#a9dcb8;color:#1d6b3d;}
    .callout.onde{background:#f4f0fb;border-color:#cdbdec;color:#4a2f83;}
    .codewrap{margin:12px 0 18px;border-radius:10px;overflow:hidden;box-shadow:0 2px 8px rgba(0,0,0,.10);}
    .code-head{display:flex;align-items:center;gap:10px;background:#1e2b3a;color:#cfe0f0;padding:7px 12px;font-size:0.78rem;}
    .code-lang{background:#2d6a9f;color:#fff;padding:2px 8px;border-radius:10px;font-weight:bold;}
    .code-cap{opacity:.85;}
    .btn-copy{margin-left:auto;background:#2d6a9f;color:#fff;border:none;border-radius:6px;padding:4px 12px;cursor:pointer;font-size:0.78rem;}
    .btn-copy:hover{background:#3f83c0;}
    .btn-copy.copiado{background:#2e9e5b;}
    pre{margin:0;background:#0f1720;color:#e6edf3;padding:14px 16px;overflow-x:auto;}
    pre code{background:none;color:inherit;padding:0;font-size:0.84rem;line-height:1.5;white-space:pre;}
    table.regras{width:100%;border-collapse:collapse;margin:14px 0;font-size:0.86rem;background:#fff;border-radius:8px;overflow:hidden;box-shadow:0 2px 8px rgba(0,0,0,.06);}
    table.regras th{background:#2d6a9f;color:#fff;text-align:left;padding:8px 10px;}
    table.regras td{padding:8px 10px;border-top:1px solid #eef2f6;vertical-align:top;}
    table.regras tr:nth-child(even) td{background:#f7fafd;}
    .paleta{display:flex;flex-wrap:wrap;gap:12px;margin:14px 0;}
    .swatch{background:#fff;border-radius:8px;padding:8px 10px;font-size:0.78rem;font-family:monospace;box-shadow:0 2px 6px rgba(0,0,0,.06);text-align:center;}
    .swatch span{display:block;width:100%;height:26px;border-radius:5px;margin-bottom:5px;}
    .swatch small{font-family:Arial;color:#666;}
    .lista-med{background:#fff;border-radius:10px;padding:12px 20px;box-shadow:0 2px 8px rgba(0,0,0,.06);columns:2;-webkit-columns:2;}
    .lista-med h4{break-after:avoid;}
    .lista-med ul{font-size:0.85rem;}
    .diagrama{display:grid;grid-template-columns:1fr 1fr;gap:10px 20px;background:#fff;border-radius:12px;padding:20px;box-shadow:0 2px 8px rgba(0,0,0,.06);text-align:center;}
    .dbox{border-radius:10px;padding:12px;color:#fff;font-weight:bold;}
    .dbox small{display:block;font-weight:normal;font-size:0.75rem;opacity:.9;margin-top:3px;}
    .dbox.dim{background:#2d6a9f;}
    .dbox.fato{background:#1a4f78;grid-column:1 / span 2;}
    .dbox.solo{background:#8a8a8a;}
    .dseta{color:#2d6a9f;font-weight:bold;font-size:0.8rem;}
    @media(max-width:640px){.toc ul,.lista-med{columns:1;-webkit-columns:1;}.diagrama{grid-template-columns:1fr;}.dbox.fato{grid-column:auto;}}
"""

JS = """
function copiar(btn){
  var pre = btn.closest('.codewrap').querySelector('code');
  var txt = pre.innerText;
  function ok(){ btn.textContent='Copiado!'; btn.classList.add('copiado'); setTimeout(function(){btn.textContent='Copiar';btn.classList.remove('copiado');},1500); }
  if(navigator.clipboard && navigator.clipboard.writeText){
    navigator.clipboard.writeText(txt).then(ok).catch(function(){fallback(txt,ok);});
  } else { fallback(txt,ok); }
}
function fallback(txt,ok){
  var ta=document.createElement('textarea'); ta.value=txt; document.body.appendChild(ta); ta.select();
  try{document.execCommand('copy');ok();}catch(e){} document.body.removeChild(ta);
}
"""

PAGE = f"""<!DOCTYPE html>
<html lang="pt-BR">
<head>
  <meta charset="UTF-8">
  <meta name="viewport" content="width=device-width, initial-scale=1.0">
  <title>Power BI - Convenios de Saude | Meus Estudos</title>
  <style>{CSS}</style>
</head>
<body>
<header>
  <a href="index.html">&#8592;</a>
  <h1>&#128202; Power BI &mdash; Equilibrio de Convenios de Saude</h1>
</header>
<main>
{BODY}
</main>
<script>{JS}</script>
</body>
</html>
"""

with open("powerbi.html", "w", encoding="utf-8") as f:
    f.write(PAGE)

print("powerbi.html gerado com", PAGE.count("\n"), "linhas e", len(PAGE), "caracteres.")

