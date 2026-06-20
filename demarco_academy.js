const {
  Document, Packer, Paragraph, TextRun, Table, TableRow, TableCell,
  Header, Footer, AlignmentType, HeadingLevel, BorderStyle, WidthType,
  ShadingType, VerticalAlign, PageNumber, PageBreak, LevelFormat,
  ExternalHyperlink
} = require('docx');
const fs = require('fs');

// Colors
const BLUE_DARK = "1B3A6B";
const BLUE_MID = "2E5FA3";
const BLUE_LIGHT = "D6E4F7";
const BLUE_HEADER = "1F4E79";
const ACCENT = "E8A020";
const GRAY_TEXT = "444444";
const GRAY_LIGHT = "F2F5F9";
const WHITE = "FFFFFF";
const GREEN = "217346";
const BORDER_COLOR = "BDD0E8";

// Borders helper
const cellBorder = (color = BORDER_COLOR) => ({
  top: { style: BorderStyle.SINGLE, size: 1, color },
  bottom: { style: BorderStyle.SINGLE, size: 1, color },
  left: { style: BorderStyle.SINGLE, size: 1, color },
  right: { style: BorderStyle.SINGLE, size: 1, color },
});

const noBorder = {
  top: { style: BorderStyle.NONE, size: 0, color: "FFFFFF" },
  bottom: { style: BorderStyle.NONE, size: 0, color: "FFFFFF" },
  left: { style: BorderStyle.NONE, size: 0, color: "FFFFFF" },
  right: { style: BorderStyle.NONE, size: 0, color: "FFFFFF" },
};

// Heading paragraph
function heading1(text) {
  return new Paragraph({
    heading: HeadingLevel.HEADING_1,
    spacing: { before: 400, after: 160 },
    border: { bottom: { style: BorderStyle.SINGLE, size: 8, color: ACCENT, space: 6 } },
    children: [new TextRun({ text, bold: true, size: 30, color: BLUE_DARK, font: "Arial" })],
  });
}

function heading2(text) {
  return new Paragraph({
    heading: HeadingLevel.HEADING_2,
    spacing: { before: 280, after: 120 },
    children: [new TextRun({ text, bold: true, size: 24, color: BLUE_MID, font: "Arial" })],
  });
}

function heading3(text) {
  return new Paragraph({
    heading: HeadingLevel.HEADING_3,
    spacing: { before: 200, after: 80 },
    children: [new TextRun({ text, bold: true, size: 22, color: BLUE_HEADER, font: "Arial" })],
  });
}

function body(text, opts = {}) {
  return new Paragraph({
    spacing: { before: 60, after: 100 },
    children: [new TextRun({ text, size: 20, color: GRAY_TEXT, font: "Arial", ...opts })],
  });
}

function bulletItem(text, bold = false) {
  return new Paragraph({
    numbering: { reference: "bullets", level: 0 },
    spacing: { before: 40, after: 60 },
    children: [new TextRun({ text, size: 20, color: GRAY_TEXT, font: "Arial", bold })],
  });
}

function space(lines = 1) {
  return new Paragraph({ children: [new TextRun("")], spacing: { before: 0, after: lines * 80 } });
}

function pageBreak() {
  return new Paragraph({ children: [new PageBreak()] });
}

// Simple 2-col table helper
function twoColTable(rows, col1w = 3000, col2w = 6360) {
  const total = col1w + col2w;
  return new Table({
    width: { size: 9360, type: WidthType.DXA },
    columnWidths: [col1w, col2w],
    rows: rows.map(([left, right, headerRow]) =>
      new TableRow({
        children: [
          new TableCell({
            borders: cellBorder(),
            width: { size: col1w, type: WidthType.DXA },
            shading: { fill: headerRow ? BLUE_DARK : GRAY_LIGHT, type: ShadingType.CLEAR },
            margins: { top: 80, bottom: 80, left: 120, right: 120 },
            children: [new Paragraph({ children: [new TextRun({ text: left, size: 20, font: "Arial", bold: true, color: headerRow ? WHITE : BLUE_DARK })] })],
          }),
          new TableCell({
            borders: cellBorder(),
            width: { size: col2w, type: WidthType.DXA },
            shading: { fill: headerRow ? BLUE_MID : WHITE, type: ShadingType.CLEAR },
            margins: { top: 80, bottom: 80, left: 120, right: 120 },
            children: [new Paragraph({ children: [new TextRun({ text: right, size: 20, font: "Arial", color: headerRow ? WHITE : GRAY_TEXT })] })],
          }),
        ],
      })
    ),
  });
}

// 3-col table helper
function threeColTable(rows, widths = [2000, 2000, 5360]) {
  return new Table({
    width: { size: 9360, type: WidthType.DXA },
    columnWidths: widths,
    rows: rows.map(([c1, c2, c3, headerRow]) =>
      new TableRow({
        children: [c1, c2, c3].map((text, i) =>
          new TableCell({
            borders: cellBorder(),
            width: { size: widths[i], type: WidthType.DXA },
            shading: { fill: headerRow ? BLUE_DARK : (i === 0 ? GRAY_LIGHT : WHITE), type: ShadingType.CLEAR },
            margins: { top: 80, bottom: 80, left: 120, right: 120 },
            children: [new Paragraph({ children: [new TextRun({ text, size: 20, font: "Arial", bold: headerRow, color: headerRow ? WHITE : GRAY_TEXT })] })],
          })
        ),
      })
    ),
  });
}

// Highlight box
function highlightBox(title, lines) {
  return new Table({
    width: { size: 9360, type: WidthType.DXA },
    columnWidths: [9360],
    rows: [
      new TableRow({
        children: [new TableCell({
          borders: { top: { style: BorderStyle.SINGLE, size: 6, color: ACCENT }, bottom: { style: BorderStyle.SINGLE, size: 6, color: ACCENT }, left: { style: BorderStyle.SINGLE, size: 20, color: ACCENT }, right: { style: BorderStyle.SINGLE, size: 1, color: ACCENT } },
          shading: { fill: "FFF8EC", type: ShadingType.CLEAR },
          margins: { top: 120, bottom: 120, left: 200, right: 120 },
          children: [
            new Paragraph({ children: [new TextRun({ text: title, bold: true, size: 22, color: BLUE_DARK, font: "Arial" })] }),
            ...lines.map(l => new Paragraph({ spacing: { before: 40, after: 40 }, children: [new TextRun({ text: l, size: 20, color: GRAY_TEXT, font: "Arial" })] })),
          ],
        })],
      }),
    ],
  });
}

// Cover page
function coverSection() {
  return [
    new Table({
      width: { size: 9360, type: WidthType.DXA },
      columnWidths: [9360],
      rows: [new TableRow({
        children: [new TableCell({
          borders: noBorder,
          shading: { fill: BLUE_DARK, type: ShadingType.CLEAR },
          margins: { top: 600, bottom: 600, left: 400, right: 400 },
          children: [
            new Paragraph({ alignment: AlignmentType.CENTER, spacing: { before: 200, after: 80 }, children: [new TextRun({ text: "DEMARCO", size: 52, bold: true, color: WHITE, font: "Arial" })] }),
            new Paragraph({ alignment: AlignmentType.CENTER, spacing: { before: 0, after: 80 }, children: [new TextRun({ text: "ACADEMY", size: 52, bold: true, color: ACCENT, font: "Arial" })] }),
            new Paragraph({ alignment: AlignmentType.CENTER, spacing: { before: 120, after: 0 }, children: [new TextRun({ text: "Faculdade Corporativa", size: 28, color: BLUE_LIGHT, font: "Arial", italics: true })] }),
          ],
        })],
      })],
    }),
    space(2),
    new Paragraph({ alignment: AlignmentType.CENTER, children: [new TextRun({ text: "Projeto Estratégico — Plataforma Multimodal B2B & B2C", size: 22, color: BLUE_MID, font: "Arial", bold: true })] }),
    new Paragraph({ alignment: AlignmentType.CENTER, spacing: { before: 80 }, children: [new TextRun({ text: "Educação Aplicada em Compliance, Gestão de Terceiros e Normas Regulatórias", size: 20, color: GRAY_TEXT, font: "Arial", italics: true })] }),
    space(1),
    new Paragraph({ alignment: AlignmentType.CENTER, border: { bottom: { style: BorderStyle.SINGLE, size: 4, color: ACCENT } }, children: [new TextRun({ text: "" })] }),
    space(1),
    new Paragraph({ alignment: AlignmentType.CENTER, children: [new TextRun({ text: "Junho 2026", size: 20, color: GRAY_TEXT, font: "Arial" })] }),
    pageBreak(),
  ];
}

// ─── MAIN DOCUMENT ───────────────────────────────────────────────────────────
const doc = new Document({
  numbering: {
    config: [
      {
        reference: "bullets",
        levels: [{ level: 0, format: LevelFormat.BULLET, text: "•", alignment: AlignmentType.LEFT, style: { paragraph: { indent: { left: 720, hanging: 360 } } } }],
      },
      {
        reference: "numbers",
        levels: [{ level: 0, format: LevelFormat.DECIMAL, text: "%1.", alignment: AlignmentType.LEFT, style: { paragraph: { indent: { left: 720, hanging: 360 } } } }],
      },
      {
        reference: "sublevel",
        levels: [{ level: 0, format: LevelFormat.BULLET, text: "-", alignment: AlignmentType.LEFT, style: { paragraph: { indent: { left: 1080, hanging: 360 } } } }],
      },
    ],
  },
  styles: {
    default: {
      document: { run: { font: "Arial", size: 20 } },
    },
    paragraphStyles: [
      { id: "Heading1", name: "Heading 1", basedOn: "Normal", next: "Normal", quickFormat: true, run: { size: 30, bold: true, font: "Arial", color: BLUE_DARK }, paragraph: { spacing: { before: 400, after: 160 }, outlineLevel: 0 } },
      { id: "Heading2", name: "Heading 2", basedOn: "Normal", next: "Normal", quickFormat: true, run: { size: 24, bold: true, font: "Arial", color: BLUE_MID }, paragraph: { spacing: { before: 280, after: 120 }, outlineLevel: 1 } },
      { id: "Heading3", name: "Heading 3", basedOn: "Normal", next: "Normal", quickFormat: true, run: { size: 22, bold: true, font: "Arial", color: BLUE_HEADER }, paragraph: { spacing: { before: 200, after: 80 }, outlineLevel: 2 } },
    ],
  },
  sections: [
    {
      properties: {
        page: {
          size: { width: 11906, height: 16838 },
          margin: { top: 1134, right: 1134, bottom: 1134, left: 1134 },
        },
      },
      headers: {
        default: new Header({
          children: [new Paragraph({
            border: { bottom: { style: BorderStyle.SINGLE, size: 4, color: BLUE_MID, space: 4 } },
            children: [
              new TextRun({ text: "DEMARCO ACADEMY", bold: true, size: 18, color: BLUE_DARK, font: "Arial" }),
              new TextRun({ text: "  |  Faculdade Corporativa", size: 18, color: GRAY_TEXT, font: "Arial" }),
            ],
          })],
        }),
      },
      footers: {
        default: new Footer({
          children: [new Paragraph({
            border: { top: { style: BorderStyle.SINGLE, size: 4, color: BLUE_LIGHT, space: 4 } },
            alignment: AlignmentType.RIGHT,
            children: [
              new TextRun({ text: "Confidencial — Demarco  |  Página ", size: 16, color: GRAY_TEXT, font: "Arial" }),
              new TextRun({ children: [PageNumber.CURRENT], size: 16, font: "Arial", color: GRAY_TEXT }),
            ],
          })],
        }),
      },
      children: [
        // ── COVER ─────────────────────────────────────────────────
        ...coverSection(),

        // ── 1. SUMÁRIO EXECUTIVO ───────────────────────────────────
        heading1("1. Sumário Executivo"),
        body("A Demarco Academy é a evolução estratégica da Plataforma Academy existente, transformando-a em um produto multimodal que atende simultaneamente profissionais individuais (B2C) e empresas (B2B). O projeto posiciona a Demarco como a principal referência brasileira em educação aplicada para Compliance, Gestão de Terceiros e Normas Regulatórias."),
        space(),
        twoColTable([
          ["Visão", "Tornar a Demarco Academy o ecossistema educacional líder no mercado de Compliance e Gestão de Terceiros no Brasil", false],
          ["Missão", "Conectar profissionais, empresas e conhecimento prático por meio de educação aplicada, atualizada e certificada", false],
          ["Modelo", "Plataforma multimodal: Free (B2C), Pro (B2C) e Business / Universidade Corporativa (B2B)", false],
          ["Diferencial central", "Enquanto outros ensinam o que a norma diz, a Demarco ensina como fazer acontecer", false],
          ["Parceria de conteúdo", "Formaseg NR — cursos de NRs com certificação legal + produção interna Demarco para Compliance e Gestão", false],
        ], 2200, 7160),
        space(2),
        pageBreak(),

        // ── 2. OBJETIVOS ESTRATÉGICOS ──────────────────────────────
        heading1("2. Objetivos Estratégicos"),
        heading2("2.1 Expansão de Mercado"),
        body("Criar um novo canal de relacionamento direto com profissionais (B2C), ampliando a presença da marca e gerando oportunidades comerciais para empresas (B2B)."),
        heading2("2.2 Geração de Receita"),
        body("Desenvolver uma nova unidade de negócio baseada em educação, composta por cursos gratuitos, cursos premium, certificações e trilhas de especialização."),
        heading2("2.3 Posicionamento de Marca"),
        body("Fortalecer a Demarco como autoridade em Compliance e Gestão de Terceiros, tornando-se referência nacional em conhecimento aplicado ao mercado."),
        space(2),
        pageBreak(),

        // ── 3. CENÁRIO COMPETITIVO ─────────────────────────────────
        heading1("3. Cenário Competitivo — Os 5 Players"),
        body("Pesquisa realizada em junho de 2026 com os principais concorrentes no segmento de educação em Compliance e Gestão de Terceiros."),
        space(),

        heading3("Bernhoeft Academy — Concorrente mais maduro"),
        body("Trilhas de especialização em Gestão de Terceiros, certificação de Especialista, comunidade B-Academy ativa, eventos mensais Academy Talks, acesso por 1 ano e suporte dedicado."),
        bulletItem("GAP: foco exclusivo em Gestão de Terceiros — sem NRs, ISO, eSocial, LGPD ou ESG"),
        bulletItem("GAP: sem gamificação ou sistema de progressão de carreira"),
        bulletItem("GAP: sem modelo freemium visível"),
        space(),

        heading3("SG4 Academia — Concorrente subestimado"),
        body("Plataforma de assinatura com 27 cursos, mais de 30h de vídeo, certificados, comunidade inclusa, cobrindo ESG, ISO 9001/14001/45001, SST e NRs. Acesso por 12 meses."),
        bulletItem("GAP: sem foco em Compliance Trabalhista ou Gestão de Terceiros aprofundada"),
        bulletItem("GAP: posicionamento genérico, sem vínculo com operação real de terceiros"),
        space(),

        heading3("Achilles — Player global com Academy estruturada"),
        body("Achilles Academy global oferece cursos CPD-acreditados em ESG e procurement, estruturados em módulos ao longo de semanas, voltados para procurement, sustainability e compliance managers."),
        bulletItem("GAP no Brasil: sem localização para CLT, NRs e eSocial"),
        bulletItem("GAP: sem versão B2C acessível, sem modelo freemium"),
        space(),

        heading3("Veriforce Brasil — Sem produto educacional relevante"),
        body("Foco em plataforma de gestão de contratados (software). Não há evidência de uma academia ou plataforma educacional estruturada no Brasil."),
        bulletItem("Oportunidade: profissionais que usam a plataforma Veriforce não têm onde se capacitar"),
        space(),

        heading3("Datamace Group — Educação como produto secundário"),
        body("Treinamentos pontuais voltados para usuários da plataforma Oracle/Cloud — módulos de RH, folha e contratos. Não é uma academia. Foco em capacitação de usuários de sistema."),
        bulletItem("GAP enorme: sem conteúdo de compliance aplicado, sem comunidade, sem B2C"),
        space(),

        highlightBox("Maior oportunidade identificada", [
          "Nenhum concorrente integra plataforma de educação com plataforma de gestao operacional.",
          "A Demarco pode criar um ecossistema fechado: o profissional aprende Due Diligence na Academy",
          "e aplica o conhecimento direto na plataforma operacional da Demarco.",
          "Isso e impossivel de replicar por concorrentes que nao possuem os dois produtos.",
        ]),
        space(2),

        new Table({
          width: { size: 9360, type: WidthType.DXA },
          columnWidths: [2600, 1352, 1352, 1352, 1352, 1352],
          rows: [
            new TableRow({ children: ["Oportunidade", "Bernhoeft", "SG4", "Achilles", "Veriforce", "Datamace"].map((text, i) =>
              new TableCell({ borders: cellBorder(), width: { size: [2600,1352,1352,1352,1352,1352][i], type: WidthType.DXA }, shading: { fill: BLUE_DARK, type: ShadingType.CLEAR }, margins: { top: 80, bottom: 80, left: 100, right: 100 }, children: [new Paragraph({ alignment: AlignmentType.CENTER, children: [new TextRun({ text, size: 18, bold: true, font: "Arial", color: WHITE })] })] })
            ) }),
            ...([
              ["NRs + Compliance Trabalhista integrado", "Nao", "Parcial", "Nao", "Nao", "Nao"],
              ["Alertas de mudanca regulatoria em tempo real", "Nao", "Nao", "Nao", "Nao", "Nao"],
              ["Painel corporativo para capacitacao", "Nao", "Nao", "Nao", "Nao", "Parcial"],
              ["Laboratorios praticos com casos reais", "Nao", "Nao", "Nao", "Nao", "Nao"],
              ["Integracao Academy + plataforma operacional", "Nao", "Nao", "Nao", "Possivel", "Parcial"],
              ["Niveis de certificacao progressivos", "Nao", "Nao", "Nao", "Nao", "Nao"],
            ].map(row =>
              new TableRow({ children: row.map((text, i) =>
                new TableCell({ borders: cellBorder(), width: { size: [2600,1352,1352,1352,1352,1352][i], type: WidthType.DXA }, shading: { fill: i === 0 ? GRAY_LIGHT : (text === "Nao" ? "FFF0F0" : "F0FFF0"), type: ShadingType.CLEAR }, margins: { top: 60, bottom: 60, left: 100, right: 100 }, children: [new Paragraph({ alignment: i > 0 ? AlignmentType.CENTER : AlignmentType.LEFT, children: [new TextRun({ text, size: 18, font: "Arial", color: i === 0 ? BLUE_DARK : (text === "Nao" ? "CC0000" : GREEN), bold: i === 0 })] })] })
              ) })
            )),
          ],
        }),
        space(2),
        pageBreak(),

        // ── 4. DIFERENCIAIS COMPETITIVOS ──────────────────────────
        heading1("4. Diferenciais Competitivos Demarco"),
        body("A Demarco Academy possui diferenciais estruturais dificeis de replicar pelos concorrentes:"),
        space(),
        bulletItem("Conteudo produzido por especialistas que vivenciam diariamente os desafios dos clientes"),
        bulletItem("Metodologia baseada em situacoes reais de mercado — nao em teoria"),
        bulletItem("Ensino focado na aplicacao pratica ('mao na massa')"),
        bulletItem("Atualizacoes constantes conforme alteracoes legais e regulatorias"),
        bulletItem("Formacao voltada para a realidade das empresas brasileiras"),
        bulletItem("Integracao nativa com o ecossistema operacional da Demarco"),
        bulletItem("Parceria com Formaseg NR para cursos de NRs com validade legal"),
        space(2),

        // ── 5. PÚBLICO-ALVO ────────────────────────────────────────
        heading1("5. Publico-Alvo"),
        heading2("5.1 B2C — Profissionais Individuais"),
        body("Profissionais de mercado que buscam especializacao, atualizacao e certificacao para progressao de carreira:"),
        space(),
        threeColTable([
          ["Area", "Cargos", "Necessidade principal", true],
          ["Seguranca do Trabalho", "Tecnico SST, SESMT", "Atualizacao em NRs e certificacoes validas"],
          ["Compliance", "Analista, Coordenador, Gerente", "Formacao pratica em compliance trabalhista"],
          ["Gestao de Terceiros", "Supervisor, Coordenador", "Especializacao em homologacao e auditoria"],
          ["RH", "Analista, Assistente, HRBP", "Conhecimento em eSocial, LGPD, NRs"],
          ["Juridico", "Advogado, Paralegal", "Compliance trabalhista e cadeias de fornecedores"],
          ["Estudantes", "Tecnicos, Universitarios", "Formacao inicial e certificacao de entrada"],
          ["Prestadores", "Autonomos, MEIs, fornecedores", "Certificacao exigida por contratantes"],
        ], [2600, 2600, 4160]),
        space(),
        heading2("5.2 B2B — Universidade Corporativa"),
        body("Empresas que contratam a Demarco Academy como infraestrutura educacional propria:"),
        bulletItem("Clientes atuais da Demarco — expansao de relacionamento"),
        bulletItem("Novas empresas que desejam capacitar equipes internas"),
        bulletItem("Empresas que precisam capacitar seus fornecedores e terceiros"),
        bulletItem("Parceiros estrategicos do ecossistema Demarco"),
        space(2),
        pageBreak(),

        // ── 6. MODELO DE NEGÓCIO ───────────────────────────────────
        heading1("6. Modelo de Negocio"),
        body("Tres modalidades de acesso com propostas de valor distintas, CAC e LTV diferentes e fontes de receita independentes:"),
        space(),

        new Table({
          width: { size: 9360, type: WidthType.DXA },
          columnWidths: [1500, 2620, 2620, 2620],
          rows: [
            new TableRow({ children: ["", "FREE", "PRO", "BUSINESS"].map((text, i) =>
              new TableCell({ borders: cellBorder(), width: { size: [1500,2620,2620,2620][i], type: WidthType.DXA }, shading: { fill: [GRAY_LIGHT, "E8F4FD", BLUE_MID, BLUE_DARK][i], type: ShadingType.CLEAR }, margins: { top: 100, bottom: 100, left: 120, right: 120 }, verticalAlign: VerticalAlign.CENTER, children: [new Paragraph({ alignment: AlignmentType.CENTER, children: [new TextRun({ text, size: 22, bold: true, font: "Arial", color: i > 1 ? WHITE : BLUE_DARK })] })] })
            ) }),
            ...([
              ["Publico", "Profissional individual", "Profissional individual", "Empresa (CNPJ)"],
              ["Pagamento", "Gratuito — cadastro por CPF", "Assinatura mensal ou anual", "Licenca por usuario ou pacote"],
              ["Cursos", "Cursos de entrada (5-8)", "Catalogo completo", "Catalogo completo + white-label"],
              ["Certificado", "Certificado basico Demarco", "Certificacao avancada por nivel", "Certificado Empresa + Demarco"],
              ["Painel", "Area do aluno basica", "Dashboard individual completo", "Painel corporativo completo"],
              ["Comunidade", "Nao incluido", "Acesso a comunidade exclusiva", "Comunidade exclusiva + eventos"],
              ["Suporte", "FAQ e base de conhecimento", "Email + chat", "Gerente de conta dedicado"],
              ["Objetivo", "Geracao de leads e alcance de marca", "Receita recorrente B2C", "Maior ARPU — principal receita"],
            ].map(row =>
              new TableRow({ children: row.map((text, i) =>
                new TableCell({ borders: cellBorder(), width: { size: [1500,2620,2620,2620][i], type: WidthType.DXA }, shading: { fill: i === 0 ? GRAY_LIGHT : WHITE, type: ShadingType.CLEAR }, margins: { top: 70, bottom: 70, left: 120, right: 120 }, children: [new Paragraph({ children: [new TextRun({ text, size: 19, font: "Arial", color: GRAY_TEXT, bold: i === 0 })] })] })
              ) })
            )),
          ],
        }),
        space(2),

        heading2("6.1 Universidade Corporativa (B2B — detalhe)"),
        body("No modelo B2B, a empresa contratante nao compra cursos avulsos — ela adquire uma infraestrutura educacional propria dentro da plataforma Demarco. Os elementos essenciais:"),
        space(),
        twoColTable([
          ["Elemento B2B", "O que entrega", true],
          ["Portal personalizado", "Identidade visual da empresa cliente — engajamento interno"],
          ["Trilhas obrigatorias", "RH e Compliance definem o que cada colaborador/terceiro deve concluir"],
          ["Dashboard gerencial", "Visibilidade por setor, cargo e colaborador — evidencia para auditorias"],
          ["Gestao de fornecedores", "Capacitar terceiros dentro do ecossistema do cliente"],
          ["Certificado duplo", "Marca da empresa + Demarco Academy — valor interno e de mercado"],
          ["Exportacao de dados", "Relatorios exportaveis para auditorias, ISO e ESG"],
        ], 2800, 6560),
        space(2),
        pageBreak(),

        // ── 7. PORTFÓLIO ───────────────────────────────────────────
        heading1("7. Portfolio de Cursos e Trilhas"),
        heading2("7.1 Portfolio Inicial — 17 Temas Estrategicos"),
        space(),
        new Table({
          width: { size: 9360, type: WidthType.DXA },
          columnWidths: [4680, 4680],
          rows: [
            new TableRow({ children: ["Pilar de Compliance e Gestao", "Pilar de Normas e Seguranca"].map(text =>
              new TableCell({ borders: cellBorder(), width: { size: 4680, type: WidthType.DXA }, shading: { fill: BLUE_DARK, type: ShadingType.CLEAR }, margins: { top: 80, bottom: 80, left: 120, right: 120 }, children: [new Paragraph({ alignment: AlignmentType.CENTER, children: [new TextRun({ text, size: 20, bold: true, font: "Arial", color: WHITE })] })] })
            ) }),
            new TableRow({ children: [
              ["Gestao de Terceiros", "Compliance Trabalhista", "Documentacao Legal", "LGPD", "Due Diligence", "Auditoria", "Fornecedores", "eSocial", "Mobilizacao", "Cadeia de Fornecedores", "ESG e Governanca"].map(t => "  " + t).join("\n"),
              ["Saude e Seguranca (SST)", "NR-01 a NR-36 (pilares prioritarios)", "ISO 9001", "ISO 14001", "ISO 45001", "ISO 37001 (Antissuborno)"].map(t => "  " + t).join("\n"),
            ].map((text, i) =>
              new TableCell({ borders: cellBorder(), width: { size: 4680, type: WidthType.DXA }, shading: { fill: WHITE, type: ShadingType.CLEAR }, margins: { top: 80, bottom: 80, left: 120, right: 120 }, children: text.split("\n").map(line => new Paragraph({ spacing: { before: 30, after: 30 }, children: [new TextRun({ text: line.trim() ? "• " + line.trim() : "", size: 19, font: "Arial", color: GRAY_TEXT })] })) })
            ) }),
          ],
        }),
        space(),

        heading2("7.2 Trilhas de Especializacao"),
        body("Cada trilha combina multiplos cursos em uma jornada estruturada com avaliacao e certificacao de nivel:"),
        space(),
        twoColTable([
          ["Trilha", "Descricao", true],
          ["Especialista em Gestao de Terceiros", "Homologacao, documentacao, auditoria e monitoramento de fornecedores"],
          ["Especialista em Compliance Trabalhista", "CLT aplicada, eSocial, LGPD e praticas de compliance"],
          ["Especialista em Documentacao Legal", "Gestao documental, validade legal e conformidade regulatoria"],
          ["Especialista em Mobilizacao", "Processos de entrada de terceiros, integracao e onboarding"],
          ["Especialista em Due Diligence", "Avaliacao de fornecedores, risco reputacional e supply chain"],
          ["Especialista em Auditoria Documental", "Tecnicas de auditoria, checklists e nao conformidades"],
          ["Especialista em NRs Prioritarias", "NR-01, NR-05, NR-06, NR-17, NR-18, NR-35 e principais NRs de SST"],
          ["Especialista em ESG e Governanca", "ESG aplicado, ISO 14001/45001, relatorios de sustentabilidade"],
        ], 3200, 6160),
        space(2),
        pageBreak(),

        // ── 8. CERTIFICAÇÃO ────────────────────────────────────────
        heading1("8. Estrategia de Certificacao"),
        heading2("8.1 Cursos de NRs — Validade Legal"),
        body("Para cursos de Normas Regulamentadoras, o certificado tem validade legal perante fiscalizacao do MTE quando atende aos seguintes requisitos (NR-01 Anexo II e Portaria SEPRT n. 915/2019):"),
        space(),
        bulletItem("Carga horaria conforme cada NR especifica"),
        bulletItem("Instrutor habilitado: Engenheiro de Seguranca (CREA) ou Tecnico de SST com registro MTE"),
        bulletItem("Certificado com: nome completo, CPF, nome do curso, carga horaria, data e assinatura com numero de registro"),
        bulletItem("QR Code para autenticacao e verificacao online"),
        bulletItem("Parte pratica presencial ou simulada para NRs que exigem (ex.: NR-10, NR-35)"),
        space(),

        highlightBox("Parceria estrategica: Formaseg NR", [
          "A Formaseg NR (formasegnr.com) e especialista em treinamentos de SST com:",
          "  - Plano Pedagogico e ART de Treinamentos registrada",
          "  - Portfolio de NRs: NR-01, NR-05, NR-17, NR-18, NR-23, NR-25 e outras",
          "  - Modelo Plano Empresa e programa de afiliados — compativel com parceria Demarco",
          "",
          "Antes de fechar: solicitar CNPJ com CNAE de ensino + ART dos instrutores + modelo de certificado atual.",
        ]),
        space(),

        heading2("8.2 Cursos de Compliance e Gestao — Credibilidade de Marca"),
        body("Cursos livres nao possuem regulacao obrigatoria. A credibilidade vem da forca da marca emissora. Estrategia recomendada:"),
        space(),
        twoColTable([
          ["Parceiro sugerido", "O que agrega ao certificado", true],
          ["LEC (Legal, Ethics & Compliance)", "Referencia nacional em compliance — peso de mercado imediato"],
          ["ABRH Nacional", "Credibilidade para conteudos de RH e gestao de pessoas"],
          ["ABNT (via consultor credenciado)", "Para trilhas de ISO 9001, 14001, 45001"],
          ["Universidade parceira (MEC)", "Extensao universitaria — peso academico sem custo de credenciamento proprio"],
        ], 3200, 6160),
        space(),
        body("Rota mais rapida: co-certificacao com universidade parceira ja credenciada pelo MEC. A Demarco fornece o conteudo, a universidade co-assina. O aluno recebe certificado de extensao universitaria com valor real no mercado.", { italics: true }),
        space(2),
        pageBreak(),

        // ── 9. SISTEMA DE GAMIFICAÇÃO ──────────────────────────────
        heading1("9. Sistema de Progressao de Carreira (Gamificacao)"),
        body("Em vez de gamificacao generica, o sistema foi estruturado com significado real para a carreira do profissional — recompensas que tem valor fora da plataforma:"),
        space(),

        new Table({
          width: { size: 9360, type: WidthType.DXA },
          columnWidths: [1600, 1900, 2930, 2930],
          rows: [
            new TableRow({ children: ["Nivel", "Badge LinkedIn", "Como conquistar", "Beneficios"].map(text =>
              new TableCell({ borders: cellBorder(), width: { size: [1600,1900,2930,2930][["Nivel","Badge LinkedIn","Como conquistar","Beneficios"].indexOf(text)], type: WidthType.DXA }, shading: { fill: BLUE_DARK, type: ShadingType.CLEAR }, margins: { top: 80, bottom: 80, left: 100, right: 100 }, children: [new Paragraph({ alignment: AlignmentType.CENTER, children: [new TextRun({ text, size: 19, bold: true, font: "Arial", color: WHITE })] })] })
            ) }),
            ...[
              ["Nivel 1 — Fundamentos", "Profissional Certificado Demarco", "Concluir cursos de entrada em 2 areas + cadastro validado", "Certificado compartilhavel no LinkedIn + acesso a conteudos intermediarios"],
              ["Nivel 2 — Especialista", "Especialista em [area] — Demarco Academy", "1 trilha completa concluida + avaliacao com aprovacao maior ou igual a 70%", "Entrada no Diretorio de Talentos + acesso a Comunidade exclusiva + desconto em cursos Pro"],
              ["Nivel 3 — Senior", "Senior Certificado Demarco", "2 trilhas + 1 estudo de caso avaliado por especialista Demarco", "Acesso a conteudos avancados + mencao no relatorio mensal + convite para eventos exclusivos"],
              ["Nivel 4 — Master", "Master Compliance Demarco", "3+ trilhas + prova pratica + historico ativo no Compliance Radar", "Elegivel para Programa de Embaixadores + co-autoria de conteudo + visibilidade prioritaria no Diretorio"],
            ].map(row =>
              new TableRow({ children: row.map((text, i) =>
                new TableCell({ borders: cellBorder(), width: { size: [1600,1900,2930,2930][i], type: WidthType.DXA }, shading: { fill: i === 0 ? BLUE_LIGHT : WHITE, type: ShadingType.CLEAR }, margins: { top: 70, bottom: 70, left: 100, right: 100 }, children: [new Paragraph({ children: [new TextRun({ text, size: 18, font: "Arial", color: GRAY_TEXT, bold: i === 0 })] })] })
              ) })
            ),
          ],
        }),
        space(),

        heading2("9.1 Mecanicas de Engajamento"),
        space(),
        twoColTable([
          ["Mecanica", "Como funciona", true],
          ["XP por acao", "Aula assistida = 10 XP | Modulo concluido = 50 XP | Avaliacao aprovada = 100 XP | Certificado compartilhado = 30 XP"],
          ["Streak semanal", "4 semanas consecutivas de acesso = badge 'Constancia' + XP bonus — cria habito de retorno"],
          ["Compliance Radar Points", "Cada microcurso de atualizacao regulatoria concluido = ponto extra de progressao"],
          ["Ranking por empresa (B2B)", "Ranking visivel apenas entre colegas da mesma empresa — competicao saudavel sem exposicao individual"],
          ["Desbloqueio progressivo", "Modulos avancados so abrem apos conclusao dos anteriores — senso de progressao e antecipacao"],
        ], 2800, 6560),
        space(),
        heading2("9.2 Recompensas com Valor Real de Mercado"),
        bulletItem("Badge verificavel no LinkedIn com URL de autenticacao Demarco"),
        bulletItem("Entrada e destaque no Diretorio de Profissionais Certificados"),
        bulletItem("Desconto progressivo em cursos premium conforme o nivel conquistado"),
        bulletItem("Convites para eventos exclusivos da Demarco — Academy Talks e webinars com especialistas"),
        bulletItem("Elegibilidade para co-autoria de conteudo (nivel Master) — reconhecimento e visibilidade"),
        space(2),
        pageBreak(),

        // ── 10. COMPLIANCE RADAR ───────────────────────────────────
        heading1("10. Compliance Radar — Atualizacao Regulatoria Continua"),
        body("Um dos maiores diferenciais da Demarco Academy: atualizacao em tempo real sempre que houver mudancas em leis, NRs ou obrigacoes legais. A entrega vai alem do LMS:"),
        space(),
        twoColTable([
          ["Canal", "Formato e frequencia", true],
          ["Newsletter Compliance Radar", "Email semanal com resumo das mudancas da semana em linguagem aplicada"],
          ["Canal WhatsApp / Notificacao", "Alerta instantaneo quando sai nova portaria, NR revisada ou obrigacao legal"],
          ["Microcurso em video", "Aula de 3 a 5 minutos publicada na plataforma como conteudo gratuito — abre para todos os usuarios"],
          ["Norma em 15 Minutos", "Modulo rapido sobre uma norma especifica — ideal para equipes precisando atualizar um ponto pontual"],
          ["O que mudou?", "Post resumo em linguagem simples — facil de compartilhar internamente nas empresas clientes"],
        ], 2800, 6560),
        space(),
        highlightBox("Habituacao como estrategia de retencao", [
          "O Compliance Radar cria um ritmo de retorno semanal plataforma — o profissional",
          "consulta a Demarco toda semana, mesmo sem estar fazendo um curso longo.",
          "Isso reduz churn, aumenta tempo de vida do usuario e fortalece o posicionamento",
          "da Demarco como autoridade tecnica no mercado.",
        ]),
        space(2),
        pageBreak(),

        // ── 11. PLATAFORMA ─────────────────────────────────────────
        heading1("11. Plataforma — Funcionalidades"),
        heading2("11.1 Area do Aluno (B2C)"),
        bulletItem("Cadastro individual por CPF com validacao de identidade"),
        bulletItem("Dashboard de progresso — cursos em andamento, concluidos e proximos"),
        bulletItem("Trilhas de aprendizagem com desbloqueio progressivo"),
        bulletItem("Emissao automatica de certificados com QR Code de autenticacao"),
        bulletItem("Compartilhamento direto no LinkedIn — 1 clique"),
        bulletItem("Sistema de XP, badges e progressao de nivel"),
        bulletItem("Acesso ao Diretorio de Profissionais Certificados (a partir do nivel Especialista)"),
        bulletItem("Comunidade exclusiva — forum, duvidas, networking (a partir do Pro)"),
        space(),
        heading2("11.2 Painel Corporativo (B2B — Universidade Corporativa)"),
        bulletItem("Portal com identidade visual da empresa cliente (logo, cores)"),
        bulletItem("Gestao de licencas — adicionar, remover e transferir usuarios"),
        bulletItem("Trilhas obrigatorias configuradas pelo RH ou Compliance da empresa"),
        bulletItem("Dashboard gerencial por setor, cargo e colaborador"),
        bulletItem("Relatorios de conclusao exportaveis (PDF e Excel) para auditorias"),
        bulletItem("Gestao de capacitacao de fornecedores e terceiros dentro do ecossistema"),
        bulletItem("Alertas automaticos de vencimento de certificados e NRs"),
        bulletItem("Integracao futura com plataforma operacional Demarco"),
        space(),
        heading2("11.3 IA de Compliance — Piloto Restrito B2B"),
        body("Assistente de IA treinado nos conteudos da Academy e na base normativa brasileira (CLT, NRs, eSocial). Lancamento como piloto fechado para clientes B2B antes de escalar:"),
        bulletItem("Responde duvidas dentro do contexto dos cursos e das normas"),
        bulletItem("Nao emite parecer juridico — disclaimer claro e permanente"),
        bulletItem("Coleta as duvidas mais frequentes — alimenta pauta de novos cursos"),
        bulletItem("Escalonamento para equipe tecnica Demarco quando necessario"),
        space(2),
        pageBreak(),

        // ── 12. ESTRATÉGIA DE MARKETING ────────────────────────────
        heading1("12. Estrategia de Marketing e Funil"),
        heading2("12.1 Funil Principal"),
        space(),
        new Table({
          width: { size: 9360, type: WidthType.DXA },
          columnWidths: [3120, 3120, 3120],
          rows: [
            new TableRow({ children: ["Etapa", "Acao", "Resultado esperado"].map(text =>
              new TableCell({ borders: cellBorder(), width: { size: 3120, type: WidthType.DXA }, shading: { fill: BLUE_DARK, type: ShadingType.CLEAR }, margins: { top: 80, bottom: 80, left: 120, right: 120 }, children: [new Paragraph({ alignment: AlignmentType.CENTER, children: [new TextRun({ text, size: 20, bold: true, font: "Arial", color: WHITE })] })] })
            ) }),
            ...[
              ["1 — Atração", "Curso gratuito disponivel com cadastro por CPF", "Ampliar alcance de marca e captar leads qualificados"],
              ["2 — Ativacao", "Conclusao do curso + emissao de certificado digital", "Profissional vive a experiencia Demarco"],
              ["3 — Viralidade", "Compartilhamento do certificado no LinkedIn", "Exposicao organica da marca para a rede do profissional"],
              ["4 — Conversao B2C", "Oferta contextual de curso premium ou trilha Pro", "Receita direta — assinatura individual"],
              ["5 — Conversao B2B", "Nutrição de leads das empresas dos profissionais convertidos", "Proposta de Universidade Corporativa para o RH/Compliance"],
              ["6 — Retencao", "Compliance Radar semanal + atualizacoes continuas", "Churn baixo, retorno recorrente, LTV alto"],
            ].map(row =>
              new TableRow({ children: row.map((text, i) =>
                new TableCell({ borders: cellBorder(), width: { size: 3120, type: WidthType.DXA }, shading: { fill: i === 0 ? BLUE_LIGHT : WHITE, type: ShadingType.CLEAR }, margins: { top: 70, bottom: 70, left: 120, right: 120 }, children: [new Paragraph({ children: [new TextRun({ text, size: 19, font: "Arial", color: GRAY_TEXT, bold: i === 0 })] })] })
              ) })
            ),
          ],
        }),
        space(),
        heading2("12.2 Diretorio de Talentos Certificados"),
        body("Versao inicial (Fase 1): lista publica de profissionais certificados — sem intermediacao de contratacao. Gera valor imediato para o profissional sem complexidade operacional ou risco trabalhista. O marketplace completo fica para Fase 2 apos validacao de demanda."),
        space(2),
        pageBreak(),

        // ── 13. ROADMAP ────────────────────────────────────────────
        heading1("13. Roadmap de Implementacao"),
        space(),
        new Table({
          width: { size: 9360, type: WidthType.DXA },
          columnWidths: [1800, 7560],
          rows: [
            new TableRow({ children: ["Fase", "Entregas"].map(text =>
              new TableCell({ borders: cellBorder(), width: { size: text === "Fase" ? 1800 : 7560, type: WidthType.DXA }, shading: { fill: BLUE_DARK, type: ShadingType.CLEAR }, margins: { top: 80, bottom: 80, left: 120, right: 120 }, children: [new Paragraph({ children: [new TextRun({ text, size: 20, bold: true, font: "Arial", color: WHITE })] })] })
            ) }),
            ...[
              ["Fase 0\nValidacao\n0-3 meses", "Definir modelo de licenca B2B | Mapear processo de producao de conteudo (interno + Formaseg) | Selecionar 3 trilhas piloto: Gestao de Terceiros, Compliance Trabalhista, NRs Prioritarias | Negociar parceria de co-certificacao (LEC ou universidade parceira MEC) | Solicitar documentacao tecnica da Formaseg para validar validade legal dos certificados de NR"],
              ["Fase 1\nMVP\n3-6 meses", "Lançar plataforma com modelos Free e Pro | 5 a 8 cursos gratuitos de entrada + 2 trilhas premium completas | Certificado digital com QR Code + compartilhamento no LinkedIn | Compliance Radar: newsletter semanal + microcurso quinzenal | Sistema de XP e niveis Bronze e Prata | Painel B2B basico (gestao de licencas + relatorio de conclusao)"],
              ["Fase 2\nEscala\n6-12 meses", "Lançar modelo Business com Universidade Corporativa completa | Sistema de progressao completo (todos os niveis) | Piloto de IA de Compliance para 3-5 clientes B2B selecionados | Diretorio de Profissionais Certificados (versao basica) | Integracao com plataforma operacional Demarco | Programa de Embaixadores (nivel Master)"],
              ["Fase 3\nLideranca\n12-24 meses", "Co-certificacao externa consolidada (LEC + universidade) | Marketplace de Talentos Certificados (se Fase 2 validou demanda) | Expansao do portfolio: +10 trilhas tematicas | Oferta in-company (treinamentos ao vivo como upsell premium) | Exploracao de mercado latino-americano"],
            ].map(([fase, entregas]) =>
              new TableRow({ children: [
                new TableCell({ borders: cellBorder(), width: { size: 1800, type: WidthType.DXA }, shading: { fill: BLUE_LIGHT, type: ShadingType.CLEAR }, margins: { top: 80, bottom: 80, left: 120, right: 120 }, verticalAlign: VerticalAlign.CENTER, children: [new Paragraph({ alignment: AlignmentType.CENTER, children: [new TextRun({ text: fase, size: 18, bold: true, font: "Arial", color: BLUE_DARK })] })] }),
                new TableCell({ borders: cellBorder(), width: { size: 7560, type: WidthType.DXA }, shading: { fill: WHITE, type: ShadingType.CLEAR }, margins: { top: 80, bottom: 80, left: 120, right: 120 }, children: entregas.split(" | ").map(item => new Paragraph({ numbering: { reference: "bullets", level: 0 }, spacing: { before: 30, after: 40 }, children: [new TextRun({ text: item.trim(), size: 19, font: "Arial", color: GRAY_TEXT })] })) }),
              ] })
            ),
          ],
        }),
        space(2),
        pageBreak(),

        // ── 14. MÉTRICAS ───────────────────────────────────────────
        heading1("14. Metricas de Sucesso — OKRs por Fase"),
        space(),
        twoColTable([
          ["Metrica", "Por que importa e quando medir", true],
          ["Taxa de conclusao de curso", "Indica qualidade do conteudo e engajamento — medir mensalmente"],
          ["Tempo medio Free > Pro", "Velocidade do funil de conversao B2C — medir nos primeiros 90 dias do MVP"],
          ["% de leads B2B gerados pela Academy", "Prova do ROI do canal gratuito — medir a partir da Fase 1"],
          ["NPS dos alunos", "Sinal de saude do produto e promotores organicos — medir trimestralmente"],
          ["Churn de assinantes Pro", "Sinal de valor percebido da assinatura — medir mensalmente"],
          ["ARPU B2B (receita por empresa)", "Dimensionamento do potencial da Universidade Corporativa"],
          ["Certificados emitidos por mes", "Indicador de crescimento e viralizacao (LinkedIn) — medir semanalmente"],
          ["Engajamento no Compliance Radar", "Abertura de emails + conclusao de microcursos — medir por edicao"],
        ], 3200, 6160),
        space(2),
        pageBreak(),

        // ── 15. BENEFÍCIOS ─────────────────────────────────────────
        heading1("15. Beneficios Estrategicos para a Demarco"),
        space(),
        new Table({
          width: { size: 9360, type: WidthType.DXA },
          columnWidths: [4680, 4680],
          rows: [
            new TableRow({ children: ["Beneficios de Receita e Mercado", "Beneficios de Marca e Relacionamento"].map(text =>
              new TableCell({ borders: cellBorder(), width: { size: 4680, type: WidthType.DXA }, shading: { fill: BLUE_DARK, type: ShadingType.CLEAR }, margins: { top: 80, bottom: 80, left: 120, right: 120 }, children: [new Paragraph({ alignment: AlignmentType.CENTER, children: [new TextRun({ text, size: 20, bold: true, font: "Arial", color: WHITE })] })] })
            ) }),
            new TableRow({ children: [
              ["Nova unidade de receita recorrente (SaaS educacional)", "Geracao continua de leads B2B qualificados", "Expansao da base de clientes para empresas sem relacao previa com a Demarco", "Upsell natural: aluno Pro vira cliente B2B da Universidade Corporativa"],
              ["Autoridade tecnica e posicionamento de marca nacional", "Formacao de comunidade de profissionais do ecossistema Demarco", "Maior retencao de clientes B2B atraves da educacao continua", "Diferenciacao estrutural frente a todos os concorrentes mapeados"],
            ].map(items =>
              new TableCell({ borders: cellBorder(), width: { size: 4680, type: WidthType.DXA }, shading: { fill: WHITE, type: ShadingType.CLEAR }, margins: { top: 80, bottom: 80, left: 120, right: 120 }, children: items.map(item => new Paragraph({ numbering: { reference: "bullets", level: 0 }, spacing: { before: 30, after: 50 }, children: [new TextRun({ text: item, size: 19, font: "Arial", color: GRAY_TEXT })] })) })
            ) }),
          ],
        }),
        space(2),

        // ── 16. VISÃO DE LONGO PRAZO ───────────────────────────────
        heading1("16. Visao de Longo Prazo"),
        space(),
        new Table({
          width: { size: 9360, type: WidthType.DXA },
          columnWidths: [9360],
          rows: [new TableRow({
            children: [new TableCell({
              borders: { top: { style: BorderStyle.SINGLE, size: 12, color: ACCENT }, bottom: { style: BorderStyle.SINGLE, size: 12, color: ACCENT }, left: { style: BorderStyle.SINGLE, size: 12, color: ACCENT }, right: { style: BorderStyle.SINGLE, size: 12, color: ACCENT } },
              shading: { fill: BLUE_DARK, type: ShadingType.CLEAR },
              margins: { top: 240, bottom: 240, left: 280, right: 280 },
              children: [
                new Paragraph({ alignment: AlignmentType.CENTER, spacing: { before: 0, after: 120 }, children: [new TextRun({ text: "Transformar a Demarco Academy na principal referencia brasileira", size: 22, bold: true, font: "Arial", color: WHITE })] }),
                new Paragraph({ alignment: AlignmentType.CENTER, children: [new TextRun({ text: "em educacao aplicada para Compliance, Gestao de Terceiros e Normas Regulatorias,", size: 22, font: "Arial", color: BLUE_LIGHT })] }),
                new Paragraph({ alignment: AlignmentType.CENTER, spacing: { before: 120 }, children: [new TextRun({ text: "conectando profissionais, empresas e conhecimento pratico em um unico ecossistema.", size: 22, font: "Arial", color: WHITE })] }),
              ],
            })],
          })],
        }),
        space(2),
        body("A combinacao de educacao certificada, atualizacao regulatoria continua, experiencia pratica e ecossistema operacional integrado cria um posicionamento que nenhum concorrente atual consegue replicar — e transforma a Demarco Academy em ativo estrategico de geracao de receita, fortalecimento de marca e expansao comercial da Demarco.", { bold: false }),
        space(2),
      ],
    },
  ],
});

Packer.toBuffer(doc).then(buffer => {
  fs.writeFileSync("demarco_academy_projeto.docx", buffer);
  console.log("OK — demarco_academy_projeto.docx gerado");
});
