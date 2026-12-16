/**
 * challenges.js — Bloquinho Modular de Exercícios de Fixação (Módulos 1 a 4) + Arquivos Pré-Carregados
 *
 * Contém:
 * - Factory modular das abas de Exerc_Basico_2016 (Fixa1, Planilha2, Fixa4, Fixa4_8, Fixa5, Fixa6, Fixa7)
 *   e do modelo Lista de filmes
 * - Definições e validação passo a passo automática dos Desafios 1 a 7 (extensível para 8+)
 * - Modal do Bloquinho com scroll suave e botão "↺ Resetar Aba" + Post-it Inteligente com "💡 Dica"
 */

import {
  colIndexToLetter,
  evaluateCell,
  normalizeName,
  parsePtBrNumber
} from './formula-engine.js';
import {
  FIXA8_DATASET_ID,
  FIXA8_TOTAL_ROWS
} from './virtual-dataset.js';

const CHALLENGES_STORAGE_KEY = 'excelCozy3d_challenges_v1';

/* ============================================================================
   FACTORIES DAS PLANILHAS PADRÃO DE Exerc_Basico_2016
   ============================================================================ */
function createSheetFixa1() {
  return {
    id: 'fixa1',
    name: 'Fixa1',
    zoom: 85, // Zoom inicial diferente de 100% para o Desafio 1 Etapa 3!
    defaultRowHeight: 20,
    rowHeights: {},
    colWidths: { 0: 130, 1: 110, 2: 110, 3: 110 },
    colWidthUnits: {},
    cells: {
      A1: 'Introdução ao Excel 2016',
      A3: 'Módulo', B3: 'Tópico', C3: 'Horas', D3: 'Status',
      A4: 'Módulo 1', B4: 'Interface e Zoom', C4: '2', D4: 'Em andamento',
      A5: 'Módulo 2', B5: 'Editando Planilhas', C5: '3', D5: 'Pendente',
      A6: 'Módulo 3', B6: 'Fórmulas PT-BR', C6: '4', D6: 'Pendente',
      A7: 'Total', C7: '=SOMA(C4:C6)'
    },
    styles: {
      A1: { bold: true, color: '#217346' },
      A3: { bold: true, bg: '#e2f2e9', border: true },
      B3: { bold: true, bg: '#e2f2e9', border: true },
      C3: { bold: true, bg: '#e2f2e9', border: true },
      D3: { bold: true, bg: '#e2f2e9', border: true },
      A7: { bold: true },
      C7: { bold: true }
    },
    merges: [],
    tables: []
  };
}

function createSheetPlanilha2() {
  return {
    id: 'planilha2',
    name: 'Planilha2',
    zoom: 100,
    defaultRowHeight: 20,
    rowHeights: {},
    colWidths: { 0: 135, 1: 92, 2: 102, 3: 98, 4: 48, 5: 112 },
    colWidthUnits: {},
    cells: {
      A1: 'Vendedor', B1: 'Data', C1: 'Valor', D1: 'Região', E1: 'UF', F1: 'Cidade',
      A2: 'Carlos Mendes', B2: '14/01/2013', C2: '18.450,00', D2: 'Sudeste', E2: 'SP', F2: 'Campinas',
      A3: 'Mariana Souza', B3: '19/01/2013', C3: '24.120,50', D3: 'Sul', E3: 'PR', F3: 'Curitiba',
      A4: 'João Ferreira', B4: '25/01/2013', C4: '15.890,00', D4: 'Nordeste', E4: 'PE', F4: 'Recife',
      A5: 'Ana Paula Lima', B5: '02/02/2013', C5: '31.200,00', D5: 'Sudeste', E5: 'RJ', F5: 'Niterói',
      A6: 'Pedro Rocha', B6: '08/02/2013', C6: '12.640,75', D6: 'Centro-Oeste', E6: 'GO', F6: 'Goiânia',
      A7: 'Fernanda Alves', B7: '14/02/2013', C7: '27.300,00', D7: 'Nordeste', E7: 'BA', F7: 'Salvador',
      A8: 'Lucas Martins', B8: '20/02/2013', C8: '19.750,20', D8: 'Sul', E8: 'RS', F8: 'Porto Alegre',
      A9: 'Juliana Costa', B9: '27/02/2013', C9: '41.900,00', D9: 'Sudeste', E9: 'MG', F9: 'Belo Horizonte',
      A10: 'Rafael Oliveira', B10: '04/03/2013', C10: '16.520,40', D10: 'Norte', E10: 'AM', F10: 'Manaus',
      A11: 'Patrícia Gomes', B11: '09/03/2013', C11: '29.840,00', D11: 'Sul', E11: 'SC', F11: 'Florianópolis',
      A12: 'Diego Santos', B12: '15/03/2013', C12: '22.110,90', D12: 'Nordeste', E12: 'CE', F12: 'Fortaleza'
    },
    styles: {
      A1: { bold: true, bg: '#217346', color: '#ffffff', border: true },
      B1: { bold: true, bg: '#217346', color: '#ffffff', border: true },
      C1: { bold: true, bg: '#217346', color: '#ffffff', border: true },
      D1: { bold: true, bg: '#217346', color: '#ffffff', border: true },
      E1: { bold: true, bg: '#217346', color: '#ffffff', border: true },
      F1: { bold: true, bg: '#217346', color: '#ffffff', border: true },
      C2: { currency: true }, C3: { currency: true }, C4: { currency: true },
      C5: { currency: true }, C6: { currency: true }, C7: { currency: true },
      C8: { currency: true }, C9: { currency: true }, C10: { currency: true },
      C11: { currency: true }, C12: { currency: true }
    },
    merges: [],
    tables: []
  };
}

function createSheetFixa4() {
  return {
    id: 'fixa4',
    name: 'Fixa4',
    zoom: 100,
    defaultRowHeight: 20,
    rowHeights: {},
    colWidths: { 0: 112, 1: 88, 2: 96, 3: 92, 4: 48, 5: 104 },
    colWidthUnits: {},
    cells: {
      A1: 'Vendedor', B1: 'Data', C1: 'Valor', D1: 'Região', E1: 'UF', F1: 'Cidade',
      A2: 'Rosa Valente', B2: '10/01/2017', C2: '34.800,00', D2: 'Sudeste', E2: 'SP', F2: 'Campinas',
      A3: 'Carlos Mendes', B3: '15/01/2017', C3: '19.250,00', D3: 'Sudeste', E3: 'RJ', F3: 'Niterói',
      A4: 'Rosa Valente', B4: '22/01/2017', C4: '27.450,50', D4: 'Sul', E4: 'PR', F4: 'Curitiba',
      A5: 'Mariana Souza', B5: '02/02/2017', C5: '16.900,00', D5: 'Nordeste', E5: 'BA', F5: 'Salvador',
      A6: 'Rosa Valente', B6: '11/02/2017', C6: '42.100,00', D6: 'Sudeste', E6: 'MG', F6: 'Belo Horizonte',
      A7: 'Pedro Rocha', B7: '18/02/2017', C7: '14.320,80', D7: 'Centro-Oeste', E7: 'GO', F7: 'Goiânia',
      A8: 'Juliana Costa', B8: '25/02/2017', C8: '29.600,00', D8: 'Sudeste', E8: 'ES', F8: 'Vitória',
      A9: 'Rosa Valente', B9: '03/03/2017', C9: '38.920,00', D9: 'Nordeste', E9: 'PE', F9: 'Recife',
      A10: 'Lucas Martins', B10: '09/03/2017', C10: '21.750,40', D10: 'Sul', E10: 'RS', F10: 'Porto Alegre',
      A11: 'Rosa Valente', B11: '17/03/2017', C11: '51.400,00', D11: 'Sudeste', E11: 'SP', F11: 'Santos',
      A12: 'Rafael Oliveira', B12: '24/03/2017', C12: '18.110,00', D12: 'Norte', E12: 'AM', F12: 'Manaus'
    },
    styles: {
      C2: { currency: true }, C3: { currency: true }, C4: { currency: true },
      C5: { currency: true }, C6: { currency: true }, C7: { currency: true },
      C8: { currency: true }, C9: { currency: true }, C10: { currency: true },
      C11: { currency: true }, C12: { currency: true }
    },
    merges: [],
    tables: []
  };
}

function createSheetFixa4_8() {
  return {
    id: 'fixa4_8',
    name: 'Fixa4_8',
    zoom: 100,
    defaultRowHeight: 20,
    rowHeights: {},
    colWidths: { 0: 124, 1: 96, 2: 102, 3: 94, 4: 96 },
    colWidthUnits: {},
    cells: {
      A1: 'Produto', B1: 'Categoria', C1: 'Unidades', D1: 'Unitário', E1: 'Total',
      A2: 'Notebook Pro', B2: 'Informática', C2: '12', D2: '3.200,00', E2: '=C2*D2',
      A3: 'Monitor 24"', B3: 'Periféricos', C3: '18', D3: '890,00', E3: '=C3*D3',
      A4: 'Teclado Mecânico', B4: 'Periféricos', C4: '35', D4: '340,00', E4: '=C4*D4',
      A5: 'Mouse Sem Fio', B5: 'Periféricos', C5: '50', D5: '125,00', E5: '=C5*D5',
      A6: 'Cadeira Cozy', B6: 'Mobiliário', C6: '9', D6: '1.450,00', E6: '=C6*D6',
      A7: 'Headset Studio', B7: 'Áudio', C7: '22', D7: '410,00', E7: '=C7*D7',
      A8: 'Webcam FullHD', B8: 'Periféricos', C8: '28', D8: '290,00', E8: '=C8*D8'
    },
    styles: {
      D2: { currency: true }, D3: { currency: true }, D4: { currency: true },
      D5: { currency: true }, D6: { currency: true }, D7: { currency: true }, D8: { currency: true },
      E2: { currency: true }, E3: { currency: true }, E4: { currency: true },
      E5: { currency: true }, E6: { currency: true }, E7: { currency: true }, E8: { currency: true }
    },
    merges: [],
    tables: [
      {
        id: 'tbl_fixa4_8',
        name: 'TabelaProdutos',
        range: 'A1:E8',
        style: 'light-5',
        filters: {}
      }
    ]
  };
}

function createSheetFixa5() {
  return {
    id: 'fixa5',
    name: 'Fixa5',
    zoom: 100,
    defaultRowHeight: 20,
    rowHeights: {},
    // Larguras propositalmente apertadas em B:G para evidenciar o AutoAjuste da etapa 12
    colWidths: { 0: 96, 1: 68, 2: 64, 3: 68, 4: 66, 5: 44, 6: 68 },
    colWidthUnits: { 0: 13 },
    cells: {
      // A1:G1 livre para "DADOS DE VENDAS"; A2:A11 livre para "RESUMO 2017"
      B2: 'Vendedor', C2: 'Data', D2: 'Valor', E2: 'Região', F2: 'UF', G2: 'Cidade',
      B3: 'Rosa Valente', C3: '10/01/2017', D3: '34.800,00', E3: 'Sudeste', F3: 'SP', G3: 'Campinas',
      B4: 'Carlos Mendes', C4: '18/01/2017', D4: '21.450,00', E4: 'Sul', F4: 'PR', G4: 'Curitiba',
      B5: 'Mariana Souza', C5: '27/01/2017', D5: '18.920,50', E5: 'Nordeste', F5: 'BA', G5: 'Salvador',
      B6: 'João Ferreira', C6: '05/02/2017', D6: '29.300,00', E6: 'Sudeste', F6: 'RJ', G6: 'Niterói',
      B7: 'Ana Paula Lima', C7: '14/02/2017', D7: '41.600,00', E7: 'Sudeste', F7: 'MG', G7: 'Belo Horizonte',
      B8: 'Pedro Rocha', C8: '22/02/2017', D8: '15.840,00', E8: 'Centro-Oeste', F8: 'GO', G8: 'Goiânia',
      B9: 'Fernanda Alves', C9: '03/03/2017', D9: '33.120,80', E9: 'Nordeste', F9: 'PE', G9: 'Recife',
      B10: 'Lucas Martins', C10: '11/03/2017', D10: '26.780,00', E10: 'Sul', F10: 'RS', G10: 'Porto Alegre',
      B11: 'Juliana Costa', C11: '19/03/2017', D11: '38.500,00', E11: 'Norte', F11: 'AM', G11: 'Manaus'
    },
    styles: {
      B2: { bold: true, bg: '#e2f2e9', border: true },
      C2: { bold: true, bg: '#e2f2e9', border: true },
      D2: { bold: true, bg: '#e2f2e9', border: true },
      E2: { bold: true, bg: '#e2f2e9', border: true },
      F2: { bold: true, bg: '#e2f2e9', border: true },
      G2: { bold: true, bg: '#e2f2e9', border: true },
      D3: { currency: true }, D4: { currency: true }, D5: { currency: true },
      D6: { currency: true }, D7: { currency: true }, D8: { currency: true },
      D9: { currency: true }, D10: { currency: true }, D11: { currency: true }
    },
    merges: [],
    tables: [],
    autoFittedCols: []
  };
}

function createSheetFixa6() {
  return {
    id: 'fixa6',
    name: 'Fixa6',
    zoom: 100,
    defaultRowHeight: 20,
    rowHeights: {},
    colWidths: { 0: 118, 1: 88, 2: 96, 3: 92, 4: 48, 5: 108 },
    colWidthUnits: {},
    cells: {
      A1: 'Vendedor', B1: 'Data', C1: 'Valor', D1: 'Região', E1: 'UF', F1: 'Cidade',
      A2: 'Carlos Mendes', B2: '08/01/2017', C2: '19.400,00', D2: 'Nordeste', E2: 'BA', F2: 'Salvador',
      A3: 'Rosa Valente', B3: '15/01/2017', C3: '28.750,00', D3: 'Nordeste', E3: 'BA', F3: 'Saudável',
      A4: 'Mariana Souza', B4: '21/01/2017', C4: '22.310,50', D4: 'Sudeste', E4: 'SP', F4: 'Campinas',
      A5: 'João Ferreira', B5: '02/02/2017', C5: '17.680,00', D5: 'Nordeste', E5: 'PE', F5: 'Recife',
      A6: 'Ana Paula Lima', B6: '11/02/2017', C6: '35.900,00', D6: 'Nordeste', E6: 'BA', F6: 'Saudável',
      A7: 'Pedro Rocha', B7: '19/02/2017', C7: '14.520,00', D7: 'Centro-Oeste', E7: 'GO', F7: 'Goiânia',
      A8: 'Fernanda Alves', B8: '27/02/2017', C8: '31.100,00', D8: 'Sul', E8: 'PR', F8: 'Curitiba',
      A9: 'Lucas Martins', B9: '06/03/2017', C9: '24.890,40', D9: 'Nordeste', E9: 'BA', F9: 'Saudável',
      A10: 'Juliana Costa', B10: '14/03/2017', C10: '40.200,00', D10: 'Sudeste', E10: 'MG', F10: 'Belo Horizonte',
      A11: 'Rafael Oliveira', B11: '22/03/2017', C11: '26.430,00', D11: 'Nordeste', E11: 'BA', F11: 'Saudável',
      A12: 'Patrícia Gomes', B12: '29/03/2017', C12: '29.150,00', D12: 'Sul', E12: 'SC', F12: 'Florianópolis'
    },
    styles: {
      C2: { currency: true }, C3: { currency: true }, C4: { currency: true },
      C5: { currency: true }, C6: { currency: true }, C7: { currency: true },
      C8: { currency: true }, C9: { currency: true }, C10: { currency: true },
      C11: { currency: true }, C12: { currency: true }
    },
    merges: [],
    tables: []
  };
}

function createSheetFixa7() {
  const cities = [
    'Salvador', 'Campinas', 'Curitiba', 'Recife',
    'Niterói', 'Goiânia', 'Belo Horizonte', 'Porto Alegre',
    'Manaus', 'Florianópolis', 'Fortaleza', 'Irecê',
    'Iraquara', 'Vitória', 'Belém', 'Natal'
  ];
  const months = ['Jan', 'Fev', 'Mar', 'Abr', 'Mai', 'Jun', 'Jul', 'Ago', 'Set', 'Out', 'Nov', 'Dez'];
  const cells = {
    A1: 'Cidade',
    O1: 'Indicador', P1: 'Total',
    O2: 'Soma',
    O3: 'Média',
    O4: 'Mínimo',
    O5: 'Máximo'
  };
  const colWidths = { 0: 112, 13: 28, 14: 96, 15: 108 };
  months.forEach((m, idx) => {
    cells[`${colIndexToLetter(idx + 1)}1`] = m;
    colWidths[idx + 1] = 64;
  });

  // Valores determinísticos limpos em B2:M17
  cities.forEach((city, rIdx) => {
    const row = rIdx + 2;
    cells[`A${row}`] = city;
    for (let m = 0; m < 12; m++) {
      const val = 1200 + ((rIdx * 370 + m * 215 + (rIdx % 4) * 140) % 3800);
      cells[`${colIndexToLetter(m + 1)}${row}`] = String(val);
    }
  });

  return {
    id: 'fixa7',
    name: 'Fixa7',
    zoom: 100,
    defaultRowHeight: 20,
    rowHeights: {},
    colWidths,
    colWidthUnits: {},
    cells,
    styles: {
      O1: { bold: true }, P1: { bold: true },
      O2: { bold: true }, O3: { bold: true }, O4: { bold: true }, O5: { bold: true }
    },
    merges: [],
    tables: []
  };
}

function createSheetFixa8() {
  return {
    id: 'fixa8',
    name: 'Fixa8',
    zoom: 100,
    orientation: 'portrait',
    datasetId: FIXA8_DATASET_ID,
    rowCount: FIXA8_TOTAL_ROWS, // A1:F5117 (Virtual Scrolling)
    defaultRowHeight: 20,
    rowHeights: {},
    colWidths: { 0: 132, 1: 88, 2: 124, 3: 98, 4: 48, 5: 112 },
    colWidthUnits: {},
    cells: {}, // Dados gerados deterministicamente via virtual-dataset.js
    cellOverrides: {},
    styles: {},
    merges: [],
    tables: [],
    charts: [],
    sortSpec: [],
    autoFittedCols: []
  };
}

function createSheetFixa9() {
  return {
    id: 'fixa9',
    name: 'Fixa9',
    zoom: 100,
    orientation: 'portrait',
    defaultRowHeight: 20,
    rowHeights: {},
    colWidths: { 0: 128, 1: 98, 2: 52, 3: 116 },
    colWidthUnits: {},
    cells: {
      A1: 'Vendedor', B1: 'Região', C1: 'UF', D1: 'Valor',
      A2: 'Carlos Mendes', B2: 'Sudeste', C2: 'SP', D2: '148.500,00',
      A3: 'Rosa Valente', B3: 'Sudeste', C3: 'SP', D3: '112.300,00',
      A4: 'Ana Paula Lima', B4: 'Sudeste', C4: 'RJ', D4: '165.400,00',
      A5: 'Benjamim Bicudo', B5: 'Sudeste', C5: 'RJ', D5: '94.200,00',
      A6: 'Juliana Costa', B6: 'Sudeste', C6: 'MG', D6: '189.750,00',
      A7: 'Pedro Rocha', B7: 'Sudeste', C7: 'MG', D7: '72.100,00',
      A8: 'Fernanda Alves', B8: 'Nordeste', C8: 'BA', D8: '134.800,00',
      A9: 'Diego Santos', B9: 'Nordeste', C9: 'BA', D9: '88.650,00',
      A10: 'Lucas Martins', B10: 'Sul', C10: 'RS', D10: '154.900,00',
      A11: 'Mariana Souza', B11: 'Sul', C11: 'PR', D11: '126.400,00',
      A12: 'Patrícia Gomes', B12: 'Sul', C12: 'SC', D12: '118.250,00',
      A13: 'João Ferreira', B13: 'Nordeste', C13: 'PE', D13: '142.600,00',
      A14: 'Rafael Oliveira', B14: 'Sul', C14: 'PR', D14: '64.300,00',
      A15: 'Rosa Valente', B15: 'Nordeste', C15: 'PE', D15: '58.900,00',
      A16: 'Carlos Mendes', B16: 'Sul', C16: 'SC', D16: '61.500,00',
      A17: 'Ana Paula Lima', B17: 'Sul', C17: 'RS', D17: '79.400,00'
    },
    styles: {
      A1: { bold: true, bg: '#d9e1f2', border: true },
      B1: { bold: true, bg: '#d9e1f2', border: true },
      C1: { bold: true, bg: '#d9e1f2', border: true },
      D1: { bold: true, bg: '#d9e1f2', border: true },
      D2: { currency: true }, D3: { currency: true }, D4: { currency: true },
      D5: { currency: true }, D6: { currency: true }, D7: { currency: true },
      D8: { currency: true }, D9: { currency: true }, D10: { currency: true },
      D11: { currency: true }, D12: { currency: true }, D13: { currency: true },
      D14: { currency: true }, D15: { currency: true }, D16: { currency: true },
      D17: { currency: true }
    },
    merges: [],
    tables: [],
    charts: [],
    sortSpec: [],
    autoFittedCols: []
  };
}

const SHEET_FACTORIES = {
  fixa1: createSheetFixa1,
  planilha2: createSheetPlanilha2,
  fixa4: createSheetFixa4,
  fixa4_8: createSheetFixa4_8,
  fixa5: createSheetFixa5,
  fixa6: createSheetFixa6,
  fixa7: createSheetFixa7,
  fixa8: createSheetFixa8,
  fixa9: createSheetFixa9
};

/** Cria uma cópia limpa de uma aba específica do Exerc_Basico_2016 pelo ID */
export function createDefaultExercSheetById(sheetId) {
  const fn = SHEET_FACTORIES[sheetId];
  return fn ? fn() : null;
}

/** Cria a pasta de trabalho pré-carregada Exerc_Basico_2016 (Módulos 1 a 5) */
export function createExercBasicoWorkbook() {
  return {
    name: 'Exerc_Basico_2016',
    folder: 'Exercícios do Curso',
    isSystem: true,
    activeSheetIndex: 1, // Inicia em Planilha2 para o jogador ativar Fixa1 no Desafio 1!
    sheets: [
      createSheetFixa1(),
      createSheetPlanilha2(),
      createSheetFixa4(),
      createSheetFixa4_8(),
      createSheetFixa5(),
      createSheetFixa6(),
      createSheetFixa7(),
      createSheetFixa8(),
      createSheetFixa9()
    ]
  };
}

/** Migra um Exerc_Basico_2016 salvo na V1/V2/V3/V4 injetando abas e campos novos sem perder dados */
export function migrateExercBasicoWorkbook(wb) {
  if (!wb || !Array.isArray(wb.sheets)) return createExercBasicoWorkbook();
  if (!wb.folder) wb.folder = 'Exercícios do Curso';
  wb.isSystem = true;

  const existingIds = new Set(wb.sheets.map((s) => s.id));
  const existingNames = new Set(wb.sheets.map((s) => normalizeName(s.name)));

  for (const sh of wb.sheets) {
    if (!sh.merges) sh.merges = [];
    if (!sh.tables) sh.tables = [];
    if (!sh.colWidthUnits) sh.colWidthUnits = {};
    if (!sh.autoFittedCols) sh.autoFittedCols = [];
    if (!sh.charts) sh.charts = [];
    if (!sh.sortSpec) sh.sortSpec = [];
    if (!sh.orientation) sh.orientation = 'portrait';
    if (!sh.condFormats) sh.condFormats = [];
    if (!sh.freeze) sh.freeze = { rows: 0, cols: 0 };
    if (!sh.validations) sh.validations = {};
  }

  const requiredIds = ['fixa4', 'fixa4_8', 'fixa5', 'fixa6', 'fixa7', 'fixa8', 'fixa9'];
  for (const id of requiredIds) {
    const fresh = createDefaultExercSheetById(id);
    if (!fresh) continue;
    if (!existingIds.has(id) && !existingNames.has(normalizeName(fresh.name))) {
      wb.sheets.push(fresh);
    }
  }
  return wb;
}

/* ============================================================================
   V5 — 6 PASTAS DE TRABALHO PRÉ-CARREGADAS EM "Desafios Extras/"
   ============================================================================ */
function makeEmptyExtraSheet(overrides) {
  return {
    zoom: 100,
    orientation: 'portrait',
    defaultRowHeight: 21,
    rowHeights: {},
    colWidths: {},
    colWidthUnits: {},
    cells: {},
    styles: {},
    merges: [],
    tables: [],
    charts: [],
    sortSpec: [],
    autoFittedCols: [],
    condFormats: [],
    freeze: { rows: 0, cols: 0 },
    validations: {},
    ...overrides
  };
}

/** Desafio 10 — Metas_Equipe.xlsx */
export function createMetasEquipeWorkbook() {
  const hdrStyle = { bold: true, bg: '#d9e1f2', border: true };
  return {
    name: 'Metas_Equipe',
    folder: 'Desafios Extras',
    isSystem: true,
    activeSheetIndex: 0,
    sheets: [
      makeEmptyExtraSheet({
        id: 'metas',
        name: 'Metas',
        colWidths: { 0: 132, 1: 96, 2: 106, 3: 106, 4: 100, 5: 108, 6: 76 },
        cells: {
          A1: 'Vendedor', B1: 'Equipe', C1: 'Vendas', D1: 'Comissão', E1: 'Status',
          F1: 'Taxa Fixa', G1: '5%',
          A2: 'Lucas Pereira', B2: 'Norte', C2: '12.500,00',
          A3: 'Camila Duarte', B3: 'Sul', C3: '8.400,00',
          A4: 'Rafael Souza', B4: 'Sudeste', C4: '15.200,00',
          A5: 'Beatriz Nogueira', B5: 'Sudeste', C5: '9.800,00',
          A6: 'Thiago Mendes', B6: 'Nordeste', C6: '11.000,00',
          A7: 'Juliana Castro', B7: 'Centro', C7: '7.200,00',
          A8: 'Marcos Oliveira', B8: 'Sul', C8: '18.600,00'
        },
        styles: {
          A1: hdrStyle, B1: hdrStyle, C1: hdrStyle, D1: hdrStyle, E1: hdrStyle,
          F1: { bold: true, bg: '#fef3c7', border: true },
          G1: { bold: true, bg: '#fef3c7', color: '#b45309', border: true },
          C2: { currency: true }, C3: { currency: true }, C4: { currency: true },
          C5: { currency: true }, C6: { currency: true }, C7: { currency: true }, C8: { currency: true },
          D2: { currency: true }, D3: { currency: true }, D4: { currency: true },
          D5: { currency: true }, D6: { currency: true }, D7: { currency: true }, D8: { currency: true }
        }
      })
    ]
  };
}

/** Desafio 11 — Gastos_Mensais.xlsx */
export function createGastosMensaisWorkbook() {
  const hdrStyle = { bold: true, bg: '#e2f2e9', border: true };
  const sumHdr = { bold: true, bg: '#d9e1f2', border: true };
  return {
    name: 'Gastos_Mensais',
    folder: 'Desafios Extras',
    isSystem: true,
    activeSheetIndex: 0,
    sheets: [
      makeEmptyExtraSheet({
        id: 'gastos',
        name: 'Gastos',
        colWidths: { 0: 140, 1: 112, 2: 96, 3: 24, 4: 112, 5: 76, 6: 110 },
        cells: {
          A1: 'Descrição', B1: 'Categoria', C1: 'Valor',
          A2: 'Supermercado Dia', B2: 'Alimentação', C2: '480,00',
          A3: 'Aluguel Apto', B3: 'Moradia', C3: '1.850,00',
          A4: 'Bilhete Metrô', B4: 'Transporte', C4: '160,00',
          A5: 'Padaria Bairro', B5: 'Alimentação', C5: '95,50',
          A6: 'Conta de Luz', B6: 'Moradia', C6: '210,00',
          A7: 'Combustível', B7: 'Transporte', C7: '290,00',
          A8: 'Feira Livre', B8: 'Alimentação', C8: '142,00',
          A9: 'Condomínio', B9: 'Moradia', C9: '420,00',
          A10: 'App Corrida', B10: 'Transporte', C10: '84,50',
          A11: 'Restaurante Almoço', B11: 'Alimentação', C11: '188,00',
          A12: 'Internet Fibra', B12: 'Moradia', C12: '120,00',
          A13: 'Estacionamento', B13: 'Transporte', C13: '65,00',

          E1: 'Categoria', F1: 'Qtd', G1: 'Total',
          E2: 'Alimentação',
          E3: 'Transporte',
          E4: 'Moradia',
          E5: 'Total Geral'
        },
        styles: {
          A1: hdrStyle, B1: hdrStyle, C1: hdrStyle,
          E1: sumHdr, F1: sumHdr, G1: sumHdr,
          E5: { bold: true, bg: '#f1f5f9', border: true },
          F5: { bold: true, bg: '#f1f5f9', border: true },
          G5: { bold: true, bg: '#f1f5f9', border: true },
          C2: { currency: true }, C3: { currency: true }, C4: { currency: true },
          C5: { currency: true }, C6: { currency: true }, C7: { currency: true },
          C8: { currency: true }, C9: { currency: true }, C10: { currency: true },
          C11: { currency: true }, C12: { currency: true }, C13: { currency: true }
        }
      })
    ]
  };
}

/** Desafio 12 — Catalogo_PROCV.xlsx */
export function createCatalogoProcvWorkbook() {
  const hdrStyle = { bold: true, bg: '#d9e1f2', border: true };
  const prodHdr = { bold: true, bg: '#e2f2e9', border: true };
  return {
    name: 'Catalogo_PROCV',
    folder: 'Desafios Extras',
    isSystem: true,
    activeSheetIndex: 0,
    sheets: [
      makeEmptyExtraSheet({
        id: 'pedido',
        name: 'Pedido',
        colWidths: { 0: 84, 1: 156, 2: 106, 3: 70, 4: 112 },
        cells: {
          A1: 'Código', B1: 'Produto', C1: 'Preço Unit.', D1: 'Qtd', E1: 'Subtotal',
          A2: 'P002', D2: '2',
          A3: 'P005', D3: '1',
          A4: 'P001', D4: '4',
          A5: 'P004', D5: '3',
          D6: 'Total', E6: ''
        },
        styles: {
          A1: hdrStyle, B1: hdrStyle, C1: hdrStyle, D1: hdrStyle, E1: hdrStyle,
          D6: { bold: true, bg: '#fef3c7', border: true },
          E6: { bold: true, bg: '#fef3c7', border: true, currency: true },
          C2: { currency: true }, C3: { currency: true }, C4: { currency: true }, C5: { currency: true },
          E2: { currency: true }, E3: { currency: true }, E4: { currency: true }, E5: { currency: true }
        }
      }),
      makeEmptyExtraSheet({
        id: 'produtos',
        name: 'Produtos',
        colWidths: { 0: 84, 1: 162, 2: 102, 3: 82 },
        cells: {
          A1: 'Código', B1: 'Produto', C1: 'Preço', D1: 'Estoque',
          A2: 'P001', B2: 'Teclado Mecânico', C2: '249,90', D2: '34',
          A3: 'P002', B3: 'Mouse Sem Fio', C3: '129,50', D3: '52',
          A4: 'P003', B4: 'Monitor 24 Pol', C4: '899,00', D4: '15',
          A5: 'P004', B5: 'Headset USB', C5: '189,00', D5: '28',
          A6: 'P005', B6: 'Webcam Full HD', C6: '310,00', D6: '19',
          A7: 'P006', B7: 'Suporte Notebook', C7: '89,90', D7: '41',
          A8: 'P007', B8: 'Hub USB-C 7 em 1', C8: '159,00', D8: '22',
          A9: 'P008', B9: 'Mousepad Desk', C9: '69,00', D9: '60'
        },
        styles: {
          A1: prodHdr, B1: prodHdr, C1: prodHdr, D1: prodHdr,
          C2: { currency: true }, C3: { currency: true }, C4: { currency: true }, C5: { currency: true },
          C6: { currency: true }, C7: { currency: true }, C8: { currency: true }, C9: { currency: true }
        }
      })
    ]
  };
}

/** Desafio 13 (Chefão 1) — Financas_Chefao.xlsx */
export function createFinancasChefaoWorkbook() {
  const hdrStyle = { bold: true, bg: '#e2f2e9', border: true };
  const sumHdr = { bold: true, bg: '#d9e1f2', border: true };
  return {
    name: 'Financas_Chefao',
    folder: 'Desafios Extras',
    isSystem: true,
    activeSheetIndex: 0,
    sheets: [
      makeEmptyExtraSheet({
        id: 'financas',
        name: 'Finanças',
        colWidths: { 0: 136, 1: 108, 2: 96, 3: 22, 4: 108, 5: 100, 6: 102, 7: 98 },
        cells: {
          A1: 'Descrição', B1: 'Categoria', C1: 'Valor',
          A2: 'Aluguel Mensal', B2: 'Moradia', C2: '1.750,00',
          A3: 'Condomínio', B3: 'Moradia', C3: '390,00',
          A4: 'Energia Elétrica', B4: 'Moradia', C4: '180,00',
          A5: 'Supermercado Mês', B5: 'Alimentação', C5: '680,00',
          A6: 'Delivery FDS', B6: 'Alimentação', C6: '340,00',
          A7: 'Cafeteria / Lanches', B7: 'Alimentação', C7: '210,00',
          A8: 'Metrô & Ônibus', B8: 'Transporte', C8: '220,00',
          A9: 'Gasolina', B9: 'Transporte', C9: '310,00',
          A10: 'Cinema & Show', B10: 'Lazer', C10: '290,00',
          A11: 'Streaming & Games', B11: 'Lazer', C11: '185,00',
          A12: 'Passeio Fim de Semana', B12: 'Lazer', C12: '245,00',
          A13: 'Plano de Saúde', B13: 'Saúde', C13: '380,00',
          A14: 'Farmácia', B14: 'Saúde', C14: '115,00',
          A15: 'Internet Casa', B15: 'Moradia', C15: '110,00',
          A16: 'Feira Hortifruti', B16: 'Alimentação', C16: '150,00',

          E1: 'Categoria', F1: 'Orçamento', G1: 'Gasto Real', H1: 'Status',
          E2: 'Moradia', F2: '2.500,00',
          E3: 'Alimentação', F3: '1.100,00',
          E4: 'Transporte', F4: '600,00',
          E5: 'Lazer', F5: '500,00',
          E6: 'Saúde', F6: '550,00'
        },
        styles: {
          A1: hdrStyle, B1: hdrStyle, C1: hdrStyle,
          E1: sumHdr, F1: sumHdr, G1: sumHdr, H1: sumHdr,
          C2: { currency: true }, C3: { currency: true }, C4: { currency: true }, C5: { currency: true },
          C6: { currency: true }, C7: { currency: true }, C8: { currency: true }, C9: { currency: true },
          C10: { currency: true }, C11: { currency: true }, C12: { currency: true }, C13: { currency: true },
          C14: { currency: true }, C15: { currency: true }, C16: { currency: true },
          F2: { currency: true }, F3: { currency: true }, F4: { currency: true }, F5: { currency: true }, F6: { currency: true },
          G2: { currency: true }, G3: { currency: true }, G4: { currency: true }, G5: { currency: true }, G6: { currency: true }
        }
      })
    ]
  };
}

/** Desafio 14 (Chefão 2) — RH_Chefao.xlsx */
export function createRhChefaoWorkbook() {
  const hdrStyle = { bold: true, bg: '#d9e1f2', border: true };
  const cHdr = { bold: true, bg: '#e2f2e9', border: true };
  return {
    name: 'RH_Chefao',
    folder: 'Desafios Extras',
    isSystem: true,
    activeSheetIndex: 0,
    sheets: [
      makeEmptyExtraSheet({
        id: 'folha',
        name: 'Folha',
        colWidths: { 0: 132, 1: 102, 2: 122, 3: 80, 4: 104, 5: 94, 6: 108 },
        cells: {
          A1: 'Funcionário', B1: 'Departamento', C1: 'Cargo', D1: 'Avaliação', E1: 'Salário Base', F1: 'Bônus', G1: 'Salário Final',
          A2: 'Diego Ferreira', B2: 'Tecnologia', C2: 'Dev Sênior', D2: '9,2',
          A3: 'Amanda Costa', B3: 'Vendas', C3: 'Executivo Contas', D3: '8,5',
          A4: 'Bruno Lima', B4: 'Tecnologia', C4: 'Dev Pleno', D4: '7,4',
          A5: 'Carla Nunes', B5: 'Financeiro', C5: 'Analista BI', D5: '8,8',
          A6: 'Eduardo Silva', B6: 'Tecnologia', C6: 'Coordenador', D6: '8,6',
          A7: 'Fernanda Dias', B7: 'RH', C7: 'Analista RH', D7: '9,0',
          A8: 'Gabriel Rocha', B8: 'Tecnologia', C8: 'Dev Pleno', D8: '8,1',
          A9: 'Helena Prado', B9: 'Vendas', C9: 'Coordenador', D9: '7,2',
          A10: 'Igor Santana', B10: 'Financeiro', C10: 'Analista BI', D10: '6,9',
          A11: 'Larissa Melo', B11: 'RH', C11: 'Analista RH', D11: '8,4'
        },
        styles: {
          A1: hdrStyle, B1: hdrStyle, C1: hdrStyle, D1: hdrStyle, E1: hdrStyle, F1: hdrStyle, G1: hdrStyle,
          E2: { currency: true }, E3: { currency: true }, E4: { currency: true }, E5: { currency: true }, E6: { currency: true },
          E7: { currency: true }, E8: { currency: true }, E9: { currency: true }, E10: { currency: true }, E11: { currency: true },
          F2: { currency: true }, F3: { currency: true }, F4: { currency: true }, F5: { currency: true }, F6: { currency: true },
          F7: { currency: true }, F8: { currency: true }, F9: { currency: true }, F10: { currency: true }, F11: { currency: true },
          G2: { currency: true }, G3: { currency: true }, G4: { currency: true }, G5: { currency: true }, G6: { currency: true },
          G7: { currency: true }, G8: { currency: true }, G9: { currency: true }, G10: { currency: true }, G11: { currency: true }
        }
      }),
      makeEmptyExtraSheet({
        id: 'cargos',
        name: 'Cargos',
        colWidths: { 0: 140, 1: 112 },
        cells: {
          A1: 'Cargo', B1: 'Salário Base',
          A2: 'Dev Pleno', B2: '7.500,00',
          A3: 'Dev Sênior', B3: '11.200,00',
          A4: 'Analista BI', B4: '6.800,00',
          A5: 'Executivo Contas', B5: '5.900,00',
          A6: 'Analista RH', B6: '5.400,00',
          A7: 'Coordenador', B7: '12.500,00'
        },
        styles: {
          A1: cHdr, B1: cHdr,
          B2: { currency: true }, B3: { currency: true }, B4: { currency: true },
          B5: { currency: true }, B6: { currency: true }, B7: { currency: true }
        }
      })
    ]
  };
}

/** Desafio 15 (Chefão Final) — Relatorio_Final.xlsx */
export function createRelatorioFinalWorkbook() {
  const hdrStyle = { bold: true, bg: '#e2f2e9', border: true };
  const kpiHdr = { bold: true, bg: '#d9e1f2', border: true };
  const rowsData = [
    ['Jan', 'Lucas Pereira', 'Sudeste', 'Concluída', '24', '42.300,00'],
    ['Fev', 'Camila Duarte', 'Sul', 'Concluída', '21', '38.900,00'],
    ['Mar', 'Rafael Souza', 'Sudeste', 'Concluída', '29', '49.500,00'],
    ['Abr', 'Juliana Castro', 'Nordeste', 'Pendente', '18', '31.200,00'],
    ['Mai', 'Thiago Mendes', 'Sudeste', 'Concluída', '27', '46.800,00'],
    ['Jun', 'Beatriz Nogueira', 'Sul', 'Concluída', '32', '53.400,00'],
    ['Jul', 'Marcos Oliveira', 'Nordeste', 'Pendente', '19', '34.600,00'],
    ['Ago', 'Lucas Pereira', 'Sudeste', 'Concluída', '30', '51.200,00'],
    ['Set', 'Camila Duarte', 'Sul', 'Concluída', '26', '47.900,00'],
    ['Out', 'Rafael Souza', 'Sudeste', 'Concluída', '33', '56.100,00'],
    ['Nov', 'Thiago Mendes', 'Centro', 'Concluída', '35', '59.700,00'],
    ['Dez', 'Beatriz Nogueira', 'Sudeste', 'Concluída', '39', '64.800,00']
  ];

  const painelCells = {
    A1: 'RELATÓRIO EXECUTIVO 2026',
    A2: 'Mês', B2: 'Vendedor', C2: 'Região', D2: 'Status', E2: 'Pedidos', F2: 'Vendas',
    H2: 'Indicador KPI', I2: 'Resultado',
    H3: 'Total Vendas',
    H4: 'Média Mensal',
    H5: 'Maior Venda',
    H6: 'Vendas Concluídas',
    H7: 'Vendedor Destaque'
  };
  const painelStyles = {
    A1: { bold: true },
    A2: hdrStyle, B2: hdrStyle, C2: hdrStyle, D2: hdrStyle, E2: hdrStyle, F2: hdrStyle,
    H2: kpiHdr, I2: kpiHdr,
    H3: { bold: true, border: true }, H4: { bold: true, border: true }, H5: { bold: true, border: true },
    H6: { bold: true, border: true }, H7: { bold: true, border: true },
    I3: { currency: true, border: true }, I4: { currency: true, border: true }, I5: { currency: true, border: true },
    I6: { currency: true, border: true }, I7: { bold: true, border: true }
  };
  const destaquesCells = { A1: 'Venda', B1: 'Vendedor' };
  const destaquesStyles = { A1: kpiHdr, B1: kpiHdr };

  rowsData.forEach((row, idx) => {
    const r = idx + 3;
    painelCells[`A${r}`] = row[0];
    painelCells[`B${r}`] = row[1];
    painelCells[`C${r}`] = row[2];
    painelCells[`D${r}`] = row[3];
    painelCells[`E${r}`] = row[4];
    painelCells[`F${r}`] = row[5];
    painelStyles[`F${r}`] = { currency: true };

    const dr = idx + 2;
    destaquesCells[`A${dr}`] = row[5];
    destaquesCells[`B${dr}`] = row[1];
    destaquesStyles[`A${dr}`] = { currency: true };
  });

  return {
    name: 'Relatorio_Final',
    folder: 'Desafios Extras',
    isSystem: true,
    activeSheetIndex: 0,
    sheets: [
      makeEmptyExtraSheet({
        id: 'painel',
        name: 'Painel',
        // Colunas propositalmente estreitas para destacar o AutoAjuste!
        colWidths: { 0: 56, 1: 72, 2: 64, 3: 66, 4: 58, 5: 72, 6: 22, 7: 132, 8: 124 },
        cells: painelCells,
        styles: painelStyles
      }),
      makeEmptyExtraSheet({
        id: 'destaques',
        name: 'Destaques',
        colWidths: { 0: 112, 1: 148 },
        cells: destaquesCells,
        styles: destaquesStyles
      })
    ]
  };
}

const EXTRA_WORKBOOK_FACTORIES = {
  Metas_Equipe: createMetasEquipeWorkbook,
  Gastos_Mensais: createGastosMensaisWorkbook,
  Catalogo_PROCV: createCatalogoProcvWorkbook,
  Financas_Chefao: createFinancasChefaoWorkbook,
  RH_Chefao: createRhChefaoWorkbook,
  Relatorio_Final: createRelatorioFinalWorkbook
};

/** Retorna mapa com as 6 pastas de trabalho pré-carregadas de Desafios Extras/ */
export function createExtraWorkbooksMap() {
  const out = {};
  for (const [key, fn] of Object.entries(EXTRA_WORKBOOK_FACTORIES)) {
    out[key] = fn();
  }
  return out;
}

/** Cria uma cópia limpa de qualquer pasta de trabalho do sistema pelo nome */
export function createDefaultWorkbookByName(name) {
  const clean = String(name ?? '').replace(/\.xlsx$/i, '');
  if (normalizeName(clean) === 'EXERC_BASICO_2016') return createExercBasicoWorkbook();
  const entry = Object.entries(EXTRA_WORKBOOK_FACTORIES).find(
    ([k]) => normalizeName(k) === normalizeName(clean)
  );
  return entry ? entry[1]() : null;
}

/* ============================================================================
   CONQUISTAS / MARCOS ESTRUTURADOS (PREPARADO PARA A ESTANTE 3D DA V6)
   ============================================================================ */
export const ACHIEVEMENTS_DEF = [
  {
    id: 'mod1_2',
    icon: '🥉',
    title: 'Primeiros Passos no Escritório',
    desc: 'Concluiu os Módulos 1 e 2 (Desafios 1 a 3)',
    requiredChallenges: ['desafio1', 'desafio2', 'desafio3']
  },
  {
    id: 'mod3',
    icon: '🥈',
    title: 'Arquiteto de Tabelas',
    desc: 'Concluiu o Módulo 3 (Desafios 4 a 6)',
    requiredChallenges: ['desafio4', 'desafio5', 'desafio6']
  },
  {
    id: 'official_course',
    icon: '🎓',
    title: 'Certificado Curso Oficial',
    desc: 'Concluiu todos os Módulos 1 a 5 (Desafios 1 a 9)',
    requiredChallenges: ['desafio1', 'desafio2', 'desafio3', 'desafio4', 'desafio5', 'desafio6', 'desafio7', 'desafio8', 'desafio9']
  },
  {
    id: 'formula_master',
    icon: '⚡',
    title: 'Mestre das Fórmulas',
    desc: 'Dominou PROCV, SOMASE, SE e $ (Desafios 10 a 12)',
    requiredChallenges: ['desafio10', 'desafio11', 'desafio12']
  },
  {
    id: 'excel_master',
    icon: '🏆',
    title: 'Excel Master 100%',
    desc: 'Concluiu todos os 15 desafios do Excel Cozy 3D!',
    requiredChallenges: [
      'desafio1', 'desafio2', 'desafio3', 'desafio4', 'desafio5',
      'desafio6', 'desafio7', 'desafio8', 'desafio9', 'desafio10',
      'desafio11', 'desafio12', 'desafio13', 'desafio14', 'desafio15'
    ]
  }
];

export function createEmptyAchievementsMap() {
  const map = {};
  for (const ach of ACHIEVEMENTS_DEF) {
    map[ach.id] = { unlocked: false, unlockedAt: null };
  }
  return map;
}

/** Sincroniza conquistas a partir de progressState.completedChallenges e retorna IDs recém-desbloqueados */
export function syncAchievements(progressState) {
  if (!progressState.achievements) {
    progressState.achievements = createEmptyAchievementsMap();
  }
  const completed = progressState.completedChallenges || {};
  const newlyUnlocked = [];
  for (const ach of ACHIEVEMENTS_DEF) {
    if (!progressState.achievements[ach.id]) {
      progressState.achievements[ach.id] = { unlocked: false, unlockedAt: null };
    }
    const allDone = ach.requiredChallenges.every((id) => Boolean(completed[id]));
    if (allDone && !progressState.achievements[ach.id].unlocked) {
      progressState.achievements[ach.id] = {
        unlocked: true,
        unlockedAt: new Date().toISOString()
      };
      newlyUnlocked.push(ach.id);
    }
  }
  return newlyUnlocked;
}

/** Cria o modelo 'Lista de filmes' (encontrado em Arquivo -> Novo -> Pesquisar Modelos) */
export function createListaDeFilmesTemplate() {
  return {
    name: 'Lista de filmes',
    isTemplate: true,
    activeSheetIndex: 0,
    sheets: [
      {
        id: 'filmes',
        name: 'Lista de filmes',
        zoom: 100,
        defaultRowHeight: 22,
        rowHeights: { 1: 28, 2: 26 },
        colWidths: { 0: 130, 1: 160, 2: 110, 3: 80, 4: 90 },
        colWidthUnits: {},
        cells: {
          A1: 'LISTA DE FILMES',
          A2: 'Família:',
          B2: 'SILVA',
          A4: 'Título do Filme', B4: 'Gênero', C4: 'Diretor', D4: 'Ano', E4: 'Nota',
          A5: 'Interestelar', B5: 'Ficção Científica', C5: 'C. Nolan', D5: '2014', E5: '9,5',
          A6: 'Divertida Mente', B6: 'Animação', C6: 'P. Docter', D6: '2015', E6: '9,0',
          A7: 'O Auto da Compadecida', B7: 'Comédia', C7: 'G. Arraes', D7: '2000', E7: '10'
        },
        styles: {
          A1: { bold: true, color: '#217346' },
          A2: { bold: true, bg: '#fef3c7' },
          B2: { bold: true, bg: '#fef3c7', color: '#b45309', border: true },
          A4: { bold: true, bg: '#e2f2e9', border: true },
          B4: { bold: true, bg: '#e2f2e9', border: true },
          C4: { bold: true, bg: '#e2f2e9', border: true },
          D4: { bold: true, bg: '#e2f2e9', border: true },
          E4: { bold: true, bg: '#e2f2e9', border: true }
        },
        merges: [],
        tables: []
      }
    ]
  };
}

/* ============================================================================
   DEFINIÇÃO MODULAR DOS DESAFIOS (PRONTO PARA PLUGAR DESAFIOS 8+ NO FUTURO)
   ============================================================================ */
export const CHALLENGES_DEF = [
  {
    id: 'desafio1',
    title: 'Desafio 1 — Exercício de Fixação 1',
    subtitle: 'Módulo 1: Introdução',
    resetSheetIds: ['fixa1'],
    steps: [
      { id: 'c1_open', label: '1. Abra a pasta de trabalho Exerc_Basico_2016.', hint: 'Toque em Arquivo → Abrir → Exerc_Basico_2016.xlsx.' },
      { id: 'c1_fixa1', label: '2. Ative a planilha Fixa1.', hint: 'Clique na aba "Fixa1" na Barra de Status (parte inferior esquerda).' },
      { id: 'c1_zoom', label: '3. Configure o zoom para 100%.', hint: 'Clique no botão de porcentagem (85%) no canto inferior direito e digite 100.' },
      { id: 'c1_ribbon', label: '4. Configure a Faixa de Opções para "Exibir somente as guias".', hint: 'Toque no ícone ⌤ no topo direito e escolha "Exibir somente as guias".' },
      { id: 'c1_save_qat', label: '5. Salve a pasta de trabalho no botão de atalho (disquete).', hint: 'Toque no ícone de disquete 💾 no canto superior esquerdo.' },
      { id: 'c1_template', label: '6. Pesquise e abra o modelo Lista de filmes (Arquivo → Novo).', hint: 'Abra Arquivo → Novo, toque na busca e abra o modelo "Lista de filmes".' },
      { id: 'c1_martins', label: '7. Altere o nome da família para MARTINS.', hint: 'Selecione a célula B2 ("SILVA"), abra o mini-teclado ⌨️, digite MARTINS e aperte ENTER.' },
      { id: 'c1_save_as', label: '8. Salve como "Filmes Familia Martins".', hint: 'Toque em Arquivo → Salvar Como e digite Filmes Familia Martins.' }
    ]
  },
  {
    id: 'desafio2',
    title: 'Desafio 2 — Exercício de Fixação 2',
    subtitle: 'Módulo 2: Editando a pasta ou planilha',
    resetSheetIds: ['planilha2'],
    steps: [
      { id: 'c2_open', label: '1. Abra a pasta de trabalho Exerc_Basico_2016.', hint: 'Toque em Arquivo → Abrir → Exerc_Basico_2016.xlsx.' },
      { id: 'c2_rename', label: '2. Renomeie Planilha2 para VendasPorRegião.', hint: 'Segure (ou clique direito) na aba Planilha2 → Renomear Planilha. Use ~ + a para "ã".' },
      { id: 'c2_select_rows', label: '3. Selecione as linhas 7, 9 e 11 juntas usando CTRL.', hint: 'Toque no cabeçalho da linha 7, ative CTRL (2 toques trava 🔒) no mini-teclado e toque em 9 e 11.' },
      { id: 'c2_row_height', label: '4. Altere a altura (das selecionadas ou de todas as linhas) para 25.', hint: 'Toque em Clique Direito ▾ → Altura da Linha... (ou Página Inicial → Formatar → Altura da Linha) e digite 25.' },
      { id: 'c2_insert_row2', label: '5. Adicione uma linha em branco após os títulos (linha 2).', hint: 'Selecione a linha 2 e clique em + Linha (ou Clique Direito → Inserir Linha Acima).' },
      { id: 'c2_save', label: '6. Salve a pasta de trabalho.', hint: 'Clique no disquete 💾 ou pressione Ctrl+B.' }
    ]
  },
  {
    id: 'desafio3',
    title: 'Desafio 3 — Exercício de Fixação 3',
    subtitle: 'Continuação do Módulo 2',
    resetSheetIds: ['planilha2'],
    steps: [
      { id: 'c3_insert_row11', label: '1. Em VendasPorRegião, adicione uma linha após a linha 10.', hint: 'Selecione a linha 10 e toque em + Linha Abaixo (ou selecione a linha 11 → Inserir Linha Acima).' },
      { id: 'c3_fill_row11', label: '2. Preencha A11:F11 (Renata Maldonado | 12/03/2013 | 52.367,88 | Nordeste | BA | Irecê).', hint: 'Digite cada célula da linha 11 no mini-teclado (use ^ + e para "ê" em Irecê).' },
      { id: 'c3_save_close', label: '3. Salve a pasta de trabalho e feche-a (Arquivo → Fechar).', hint: 'Clique em Salvar 💾 e depois em Arquivo → Fechar.' }
    ]
  },
  {
    id: 'desafio4',
    title: 'Desafio 4 — Exercício de Fixação 4',
    subtitle: 'Módulo 3: Formatando tabelas e células',
    resetSheetIds: ['fixa4', 'fixa4_8'],
    steps: [
      { id: 'c4_open', label: '1. Abra a pasta de trabalho Exerc_Basico_2016.', hint: 'Vá em Arquivo → Abrir → Exerc_Basico_2016.xlsx.' },
      { id: 'c4_fixa4', label: '2. Clique na planilha Fixa4 para ativá-la.', hint: 'Toque na aba "Fixa4" na Barra de Status (role as abas para o lado se precisar).' },
      { id: 'c4_table', label: '3. Formate o intervalo atual como Tabela com "Estilo de Tabela Clara 5".', hint: 'Com uma célula da tabela selecionada (ex.: A1), em Página Inicial clique em "Formatar como Tabela" → Estilo de Tabela Clara 5.' },
      { id: 'c4_colwidth', label: '4. Ajuste a largura das colunas para 22.', hint: 'Selecione as colunas A até F (ou clique no canto ◢) → Formatar ▾ → Largura da Coluna... e digite 22.' },
      { id: 'c4_tblname', label: '5. Altere o nome da tabela para VendasPorRegiao.', hint: 'Toque na guia contextual "Design da Tabela" → clique no campo Nome da Tabela → digite VendasPorRegiao e dê ENTER.' },
      { id: 'c4_filter_rosa', label: '6. Filtre todas as vendas de Rosa Valente.', hint: 'Clique na setinha de filtro ▾ no cabeçalho "Vendedor" (A1), marque apenas "Rosa Valente" e clique em OK.' },
      { id: 'c4_filter_sudeste', label: '7. Localize a coluna Região e filtre a região Sudeste.', hint: 'Clique na setinha de filtro ▾ em "Região" (D1), deixe apenas "Sudeste" marcado e clique em OK.' },
      { id: 'c4_fixa4_8', label: '8. Ative a planilha Fixa4_8.', hint: 'Clique na aba "Fixa4_8" na Barra de Status inferior.' },
      { id: 'c4_convert', label: '9. Converta a tabela em intervalo de dados clássico.', hint: 'Clique dentro da tabela (ex.: A1), abra a guia "Design da Tabela" e toque em "Converter em Intervalo".' },
      { id: 'c4_save_close', label: '10. Salve e feche a pasta de trabalho.', hint: 'Toque no disquete 💾 e depois em Arquivo → Fechar.' }
    ]
  },
  {
    id: 'desafio5',
    title: 'Desafio 5 — Exercício de Fixação 5',
    subtitle: 'Módulo 3: Alinhamento, mesclagem e ajuste',
    resetSheetIds: ['fixa5'],
    steps: [
      { id: 'c5_open', label: '1. Abra a pasta de trabalho Exerc_Basico_2016.', hint: 'Vá em Arquivo → Abrir → Exerc_Basico_2016.xlsx.' },
      { id: 'c5_fixa5', label: '2. Clique na planilha Fixa5 para ativá-la.', hint: 'Toque na aba "Fixa5" na Barra de Status.' },
      { id: 'c5_zoom90', label: '3. Configure o zoom para 90%.', hint: 'Toque no botão "100%" do Zoom no canto inferior direito e digite 90 (ou clique 2× em −).' },
      { id: 'c5_merge_title', label: '4. Mescle A1 até G1 e escreva DADOS DE VENDAS.', hint: 'Arraste a alça verde de A1 até G1 (ou toque A1 + SHIFT + G1), clique em "Mesclar Células" em Página Inicial e digite DADOS DE VENDAS.' },
      { id: 'c5_select_a2a11', label: '5. Selecione A2 até A11 e acesse o grupo Alinhamento.', hint: 'Selecione A2:A11 (alça verde ou SHIFT+Clique em A11) e use os botões de Alinhamento em Página Inicial.' },
      { id: 'c5_merge_side', label: '6. Use "Mesclar e Centralizar" em A2:A11 e digite RESUMO 2017.', hint: 'Com A2:A11 selecionado, toque em "Mesclar e Centralizar", digite RESUMO 2017 e aperte ENTER.' },
      { id: 'c5_rotate_up', label: '7. Gire o texto de A2:A11 "Para Cima".', hint: 'Com A2:A11 selecionado, em Página Inicial toque em "Orientação ▾" → "Girar Texto Para Cima".' },
      { id: 'c5_valign_mid', label: '8. Selecione os dois títulos (A1:G1 e A2:A11) e clique em "Alinhar no Meio".', hint: 'Clique em A1:G1, ative CTRL e clique em A2:A11 (ou faça um de cada vez), e toque em "Alinhar no Meio".' },
      { id: 'c5_fill_blue80', label: '9. Aplique o preenchimento "Azul, Ênfase 1, Mais Claro 80%".', hint: 'Em Página Inicial, toque em "Preenchimento ▾" e escolha "Azul, Ênfase 1, Mais Claro 80%" nos dois títulos.' },
      { id: 'c5_row1_h30', label: '10. Usando as Guias do Excel, altere a altura da Linha 1 para 30.', hint: 'Selecione a linha 1 (ou A1), abra Página Inicial → Formatar ▾ → Altura da Linha... e digite 30.' },
      { id: 'c5_colA_w10', label: '11. Altere a largura da Coluna A para 10 usando o botão direito.', hint: 'Clique com botão direito / segure no cabeçalho "A" (ou selecione A e toque em Clique Direito ▾) → Largura da Coluna... → 10.' },
      { id: 'c5_autofit_bg', label: '12. Selecione as colunas B até G e aplique AutoAjuste da Largura.', hint: 'Toque no cabeçalho B, ative SHIFT e toque em G (ou use CTRL em B..G), depois vá em Formatar ▾ → AutoAjuste da Largura da Coluna.' }
    ]
  },
  {
    id: 'desafio6',
    title: 'Desafio 6 — Exercício de Fixação 6',
    subtitle: 'Módulo 3: Tabelas e Localizar/Substituir',
    resetSheetIds: ['fixa6'],
    steps: [
      { id: 'c6_open', label: '1. Abra a pasta de trabalho Exerc_Basico_2016.', hint: 'Vá em Arquivo → Abrir → Exerc_Basico_2016.xlsx.' },
      { id: 'c6_fixa6', label: '2. Clique na planilha Fixa6 para ativá-la.', hint: 'Toque na aba "Fixa6" na Barra de Status.' },
      { id: 'c6_table', label: '3. Formate o intervalo atual como tabela com "Estilo de Tabela Clara 1".', hint: 'Clique em A1 → Página Inicial → Formatar como Tabela → Estilo de Tabela Clara 1.' },
      { id: 'c6_colwidth20', label: '4. Ajuste a largura das colunas para 20 pelo menu suspenso Formatar.', hint: 'Selecione as colunas A até F (ou canto ◢) → Página Inicial → Formatar ▾ → Largura da Coluna... → digite 20.' },
      { id: 'c6_tblname', label: '5. Altere o nome da tabela para Vendas2017.', hint: 'Na guia contextual "Design da Tabela", clique no campo Nome da Tabela, digite Vendas2017 e aperte ENTER.' },
      { id: 'c6_replace', label: '6. Substitua todas as ocorrências de "Saudável" por "Iraquara" com preenchimento "Azul Claro".', hint: 'Abra "Localizar e Substituir" (botão na Página Inicial ou Ctrl+U), preencha Localizar: Saudável, Substituir por: Iraquara, marque Formatar: Azul Claro e clique em "Substituir Tudo".' }
    ]
  },
  {
    id: 'desafio7',
    title: 'Desafio 7 — Exercício de Fixação 7',
    subtitle: 'Módulo 4: Trabalhando com fórmulas',
    resetSheetIds: ['fixa7'],
    steps: [
      { id: 'c7_open', label: '1. Abra a pasta de trabalho Exerc_Basico_2016.', hint: 'Vá em Arquivo → Abrir → Exerc_Basico_2016.xlsx.' },
      { id: 'c7_fixa7', label: '2. Clique na planilha Fixa7 para ativá-la.', hint: 'Toque na aba "Fixa7" na Barra de Status.' },
      { id: 'c7_tbl_resumo', label: '3. Formate o intervalo A1:M17 como Tabela com "Estilo de Tabela Clara 17".', hint: 'Clique em A1 (ou selecione A1:M17) → Formatar como Tabela → Estilo de Tabela Clara 17.' },
      { id: 'c7_name_resumo', label: '4. Renomeie a tabela de A1:M17 para ResumoCidades e pressione ENTER.', hint: 'Na guia "Design da Tabela", clique em Nome da Tabela, digite ResumoCidades e pressione ENTER.' },
      { id: 'c7_tbl_total', label: '5. Formate o intervalo O1:P5 como Tabela com "Estilo de Tabela Clara 17".', hint: 'Role até a coluna O, clique em O1 (ou selecione O1:P5) → Formatar como Tabela → Estilo de Tabela Clara 17.' },
      { id: 'c7_name_total', label: '6. Renomeie a tabela de O1:P5 para TotalGeral e pressione ENTER.', hint: 'Com O1 selecionado, em "Design da Tabela" mude o Nome da Tabela para TotalGeral e dê ENTER.' },
      { id: 'c7_formulas', label: '7. Aplique =SOMA(...), =MÉDIA(...), =MÍNIMO(...) e =MÁXIMO(...) em P2:P5 sobre ResumoCidades.', hint: 'Em P2 digite =SOMA(ResumoCidades) (ou =SOMA(B2:M17)), P3 =MÉDIA(ResumoCidades), P4 =MÍNIMO(ResumoCidades), P5 =MÁXIMO(ResumoCidades). Dica: o autocomplete do teclado sugere ResumoCidades!' }
    ]
  },
  {
    id: 'desafio8',
    title: 'Desafio 8 — Exercício de Fixação 8',
    subtitle: 'Módulo 4: Classificar e Filtrar (5.117 linhas)',
    resetSheetIds: ['fixa8'],
    steps: [
      { id: 'c8_open', label: '1. Abra a pasta de trabalho Exerc_Basico_2016.', hint: 'Vá em Arquivo → Abrir → Exerc_Basico_2016.xlsx.' },
      { id: 'c8_fixa8', label: '2. Clique na planilha Fixa8 para ativá-la.', hint: 'Role as abas na Barra de Status inferior e toque em "Fixa8".' },
      { id: 'c8_table', label: '3. Clique em A1 e converta A1:F5117 em Tabela com "Estilo de Tabela Clara 2" (azul).', hint: 'Com A1 selecionado, clique em Página Inicial → Formatar como Tabela → Estilo de Tabela Clara 2.' },
      { id: 'c8_tblname', label: '4. Altere o nome da tabela para Classificar_Filtrar e pressione ENTER.', hint: 'Na guia "Design da Tabela", clique em Nome da Tabela, digite Classificar_Filtrar e pressione ENTER.' },
      { id: 'c8_sort', label: '5. Classifique por Vendedor (A a Z) e, como 2º nível, por Valor (Maior para o Menor).', hint: 'Vá em Dados (ou Página Inicial) → Classificar → Nível 1: Vendedor (A a Z) → clique "+ Adicionar Nível" → Nível 2: Valor (Maior para o Menor) → OK.' },
      { id: 'c8_filter', label: '6. Filtre Região = Sudeste, Vendedor = Benjamim Bicudo e Valor > 8.500.200,93.', hint: 'Use as setinhas ▾ nos cabeçalhos: Região → Sudeste; Vendedor → Benjamim Bicudo; Valor → Filtros de Número → É Maior do que... → digite 8.500.200,93 e aperte ENTER.' },
      { id: 'c8_save_close', label: '7. Salve e feche a pasta de trabalho.', hint: 'Toque no disquete 💾 e depois em Arquivo → Fechar.' }
    ]
  },
  {
    id: 'desafio9',
    title: 'Desafio 9 — Exercício de Fixação 9',
    subtitle: 'Módulo 5: Gráficos e Impressão',
    resetSheetIds: ['fixa9'],
    steps: [
      { id: 'c9_open', label: '1. Abra a pasta de trabalho Exerc_Basico_2016.', hint: 'Vá em Arquivo → Abrir → Exerc_Basico_2016.xlsx.' },
      { id: 'c9_chart', label: '2. Na planilha de vendas por UF (Fixa9), crie um gráfico de Colunas Agrupadas.', hint: 'Ative a aba "Fixa9", clique em uma célula dos dados e vá em Inserir → 📊 Colunas Agrupadas.' },
      { id: 'c9_data', label: '3. Exiba no gráfico os valores (Valor) relacionados com a UF.', hint: 'Com o gráfico selecionado, abra "Design do Gráfico" → "Selecionar Dados" e confirme Categoria: UF e Valores: Valor.' },
      { id: 'c9_print_landscape', label: '4. Configure a orientação para Paisagem e abra Visualizar Impressão do gráfico.', hint: 'Vá em Layout da Página → Orientação ▾ → Paisagem, depois abra Arquivo → Imprimir (ou 🖨️ Visualizar Impressão em Design do Gráfico).' },
      { id: 'c9_move_sheet', label: '5. Mova o gráfico para uma nova planilha.', hint: 'Selecione o gráfico → guia "Design do Gráfico" → "Mover Gráfico" → escolha "Nova planilha" e clique em OK.' },
      { id: 'c9_save_close', label: '6. Salve e feche a pasta de trabalho.', hint: 'Toque no disquete 💾 e depois em Arquivo → Fechar.' }
    ]
  },
  // ==================== BLOCO A — FÓRMULAS E LÓGICA (MERCADO DE TRABALHO) ====================
  {
    id: 'desafio10',
    title: 'Desafio 10 — Metas e Comissões',
    subtitle: 'Bloco A · Fórmulas & Referência Absoluta ($)',
    openInDeskOS: true,
    resetWorkbookName: 'Metas_Equipe',
    steps: [
      { id: 'c10_open', label: '1. Abra Metas_Equipe.xlsx pelo DeskOS ou Menu Arquivo.', hint: 'No DeskOS abra Meus Arquivos → Desafios Extras → Metas_Equipe.xlsx (ou no Excel: Arquivo → Abrir).' },
      { id: 'c10_comm', label: '2. Em D2 calcule =C2*$G$1 (com $) e use AutoFill até D8.', hint: 'Em D2 digite =C2*$G$1 (use a tecla $ ou F4 no mini-teclado!). Depois ative AutoFill na barra de fórmulas e arraste a alça âmbar até D8.' },
      { id: 'c10_status', label: '3. Em E2:E8 use =SE(C2>=10000;"Bateu";"Abaixo").', hint: 'Em E2 digite =SE(C2>=10000;"Bateu";"Abaixo") e use AutoFill até E8.' },
      { id: 'c10_cf', label: '4. Aplique Formatação Condicional em E2:E8 ("Bateu" Verde e "Abaixo" Vermelho).', hint: 'Selecione E2:E8 → Página Inicial → 🎨 Form. Condicional → Texto que Contém "Bateu" (Verde) → Aplicar; repita para "Abaixo" (Vermelho).' },
      { id: 'c10_save', label: '5. Salve a pasta de trabalho.', hint: 'Clique no disquete 💾 ou use CTRL + B.' }
    ]
  },
  {
    id: 'desafio11',
    title: 'Desafio 11 — Controle por Categoria',
    subtitle: 'Bloco A · CONT.SE, SOMASE e Moeda',
    openInDeskOS: true,
    resetWorkbookName: 'Gastos_Mensais',
    steps: [
      { id: 'c11_open', label: '1. Abra Gastos_Mensais.xlsx.', hint: 'No DeskOS: Meus Arquivos → Desafios Extras → Gastos_Mensais.xlsx (ou Arquivo → Abrir).' },
      { id: 'c11_contse', label: '2. Em F2:F4 use CONT.SE para contar lançamentos por categoria.', hint: 'Em F2 digite =CONT.SE($B$2:$B$13;E2) e preencha até F4 (Alimentação=4, Transporte=4, Moradia=4).' },
      { id: 'c11_somase', label: '3. Em G2:G4 use SOMASE para somar o gasto de cada categoria.', hint: 'Em G2 digite =SOMASE($B$2:$B$13;E2;$C$2:$C$13) e use AutoFill até G4.' },
      { id: 'c11_total_curr', label: '4. Em G5 calcule o Total Geral com SOMA e formate G2:G5 como Moeda (R$).', hint: 'Em G5 digite =SOMA(G2:G4). Depois selecione G2:G5 e clique no botão R$ na guia Página Inicial.' },
      { id: 'c11_save', label: '5. Salve a pasta de trabalho.', hint: 'Clique no disquete 💾 ou pressione CTRL + B.' }
    ]
  },
  {
    id: 'desafio12',
    title: 'Desafio 12 — Consulta de Estoque (PROCV)',
    subtitle: 'Bloco A · PROCV entre Abas',
    openInDeskOS: true,
    resetWorkbookName: 'Catalogo_PROCV',
    steps: [
      { id: 'c12_open', label: '1. Abra Catalogo_PROCV.xlsx (abas Pedido e Produtos).', hint: 'No DeskOS: Meus Arquivos → Desafios Extras → Catalogo_PROCV.xlsx.' },
      { id: 'c12_procv_prod', label: '2. Em Pedido (B2:B5) use PROCV exato para buscar o Nome do Produto.', hint: 'Em B2 digite =PROCV(A2;Produtos!$A$2:$D$9;2;FALSO) (ou 0 no final) e use AutoFill até B5.' },
      { id: 'c12_procv_price', label: '3. Em Pedido (C2:C5) use PROCV exato para buscar o Preço Unitário.', hint: 'Em C2 digite =PROCV(A2;Produtos!$A$2:$D$9;3;FALSO) e use AutoFill até C5.' },
      { id: 'c12_totals', label: '4. Calcule o Subtotal (E2:E5) e o Total do Pedido em E6 (=SOMA(E2:E5)).', hint: 'Em E2 digite =D2*C2 e arraste AutoFill até E5. Em E6 digite =SOMA(E2:E5).' },
      { id: 'c12_save', label: '5. Salve a pasta de trabalho.', hint: 'Clique no disquete 💾 ou pressione CTRL + B.' }
    ]
  },
  // ==================== BLOCO B — DESAFIOS "CHEFÃO" (VIDA REAL) ====================
  {
    id: 'desafio13',
    title: 'Desafio 13 (Chefão 1) — Finanças Pessoais',
    subtitle: 'Bloco B · Congelar Painéis, SOMASE, SE & Pizza',
    openInDeskOS: true,
    resetWorkbookName: 'Financas_Chefao',
    steps: [
      { id: 'c13_open', label: '1. Abra Financas_Chefao.xlsx.', hint: 'No DeskOS: Meus Arquivos → Desafios Extras → Financas_Chefao.xlsx.' },
      { id: 'c13_freeze', label: '2. Congele a Linha Superior (guia Exibir → Congelar Painéis).', hint: 'Vá na guia Exibir → clique em ❄️ Congelar Painéis ▾ → Congelar Linha Superior.' },
      { id: 'c13_formulas', label: '3. Em G2:G6 calcule o Gasto Real com SOMASE e em H2:H6 o Status com SE.', hint: 'Em G2 digite =SOMASE($B$2:$B$16;E2;$C$2:$C$16) até G6. Em H2 digite =SE(G2>F2;"Acima";"OK") até H6.' },
      { id: 'c13_cf', label: '4. Aplique Formatação Condicional em H2:H6 destacando alertas acima do orçamento.', hint: 'Selecione H2:H6 → Página Inicial → 🎨 Form. Condicional → Texto que Contém "Acima" → Vermelho → Aplicar.' },
      { id: 'c13_pie_save', label: '5. Insira um Gráfico de Pizza dos gastos por categoria e salve.', hint: 'Vá em Inserir → 🥧 Gráfico de Pizza (exibindo Categoria × Gasto Real/Valor) e clique no disquete 💾 para salvar.' }
    ]
  },
  {
    id: 'desafio14',
    title: 'Desafio 14 (Chefão 2) — Folha de RH',
    subtitle: 'Bloco B · PROCV, SE, Tabela, Classificar e Filtrar',
    openInDeskOS: true,
    resetWorkbookName: 'RH_Chefao',
    steps: [
      { id: 'c14_open', label: '1. Abra RH_Chefao.xlsx.', hint: 'No DeskOS: Meus Arquivos → Desafios Extras → RH_Chefao.xlsx.' },
      { id: 'c14_procv', label: '2. Em E2:E11 use PROCV na aba Cargos para buscar o Salário Base.', hint: 'Em E2 digite =PROCV(C2;Cargos!$A$2:$B$7;2;FALSO) e use AutoFill até E11.' },
      { id: 'c14_bonus_final', label: '3. Calcule Bônus em F2:F11 (=SE(D2>=8;E2*10%;0)) e Salário Final em G2:G11 (=E2+F2).', hint: 'Em F2 digite =SE(D2>=8;E2*10%;0) até F11; em G2 digite =E2+F2 até G11.' },
      { id: 'c14_tbl_sort_filter', label: '4. Converta em Tabela, classifique (Departamento A→Z + Salário Final Maior→Menor) e filtre Tecnologia.', hint: 'Clique em A1 → Formatar como Tabela → Dados → Classificar (Nível 1: Departamento A→Z; Nível 2: Salário Final Maior→Menor) → filtre Departamento = Tecnologia.' },
      { id: 'c14_save', label: '5. Salve a pasta de trabalho.', hint: 'Clique no disquete 💾 ou pressione CTRL + B.' }
    ]
  },
  {
    id: 'desafio15',
    title: 'Desafio 15 (Chefão Final) — Relatório Executivo',
    subtitle: 'Bloco B · Projeto Completo DeskOS + Excel Master',
    openInDeskOS: true,
    resetWorkbookName: 'Relatorio_Final',
    steps: [
      { id: 'c15_open_deskos', label: '1. Abra Relatorio_Final.xlsx pelo Explorador de Arquivos do DeskOS.', hint: 'Clique em ▬ DeskOS (se estiver no Excel) → abra 📁 Meus Arquivos → pasta Desafios Extras → abra Relatorio_Final.xlsx.' },
      { id: 'c15_title_autofit', label: '2. Mescle e centralize A1:F1 com cor de preenchimento e aplique AutoAjuste nas colunas A:F.', hint: 'Selecione A1:F1 → Mesclar e Centralizar + cor de preenchimento. Depois selecione as colunas A até F (SHIFT+Clique) → Formatar ▾ → AutoAjuste da Largura.' },
      { id: 'c15_kpis', label: '3. Preencha os KPIs em I3:I7 usando SOMA, MÉDIA, MÁXIMO, SOMASE ("Concluída") e PROCV (Destaques).', hint: 'I3: =SOMA(F3:F14) | I4: =MÉDIA(F3:F14) | I5: =MÁXIMO(F3:F14) | I6: =SOMASE(D3:D14;"Concluída";F3:F14) | I7: =PROCV(I5;Destaques!$A$2:$B$13;2;FALSO).' },
      { id: 'c15_line_move', label: '4. Crie um Gráfico de Linhas da evolução mensal (Mês × Vendas) e Mova para uma nova planilha.', hint: 'Vá em Inserir → 📈 Gráfico de Linhas → na guia Design do Gráfico clique em ↗ Mover Gráfico → Nova planilha → OK.' },
      { id: 'c15_print_close', label: '5. Configure Paisagem, abra Visualizar Impressão, salve e feche a pasta de trabalho.', hint: 'Layout da Página → Orientação → Paisagem → Arquivo → Imprimir (Visualizar Impressão) → feche a prévia → Salve 💾 → Arquivo → Fechar.' }
    ]
  }
];

function cleanFileName(name) {
  return normalizeName(String(name ?? '').replace(/\.xlsx$/i, ''));
}

function isRowEmpty(sheet, rowNum) {
  for (let c = 0; c < 10; c++) {
    const colLetter = String.fromCharCode(65 + c);
    if (String(sheet.cells?.[`${colLetter}${rowNum}`] ?? '').trim() !== '') {
      return false;
    }
  }
  return true;
}

function hasMerge(sheet, rangeStr) {
  const target = String(rangeStr).toUpperCase();
  return (sheet?.merges || []).some((m) => String(m.range || '').toUpperCase() === target);
}

function findTableByRange(sheet, expectedRange) {
  const target = String(expectedRange).toUpperCase();
  return (sheet?.tables || []).find((t) => String(t.range || '').toUpperCase() === target) || null;
}

function isBlue80Style(st) {
  if (!st) return false;
  const bg = String(st.bg || '').toLowerCase();
  const bgName = normalizeName(st.bgName || '');
  return bg === '#d9e1f2' || bgName.includes('MAIS CLARO 80');
}

function isLightBlueStyle(st) {
  if (!st) return false;
  const bg = String(st.bg || '').toLowerCase();
  const bgName = normalizeName(st.bgName || '');
  return bg === '#00b0f0' || bg === '#7dd3fc' || bgName === 'AZUL CLARO';
}

function checkColsWidth(sheet, colIndices, expectedUnits) {
  if (!sheet) return false;
  if (Number(sheet.defaultColWidthUnits) === expectedUnits) return true;
  const units = sheet.colWidthUnits || {};
  return colIndices.every((c) => Number(units[c]) === expectedUnits);
}

function computeNumericStats(sheet, minC, maxC, minR, maxR) {
  const nums = [];
  for (let r = minR; r <= maxR; r++) {
    for (let c = minC; c <= maxC; c++) {
      const id = `${colIndexToLetter(c)}${r}`;
      const ev = evaluateCell(id, sheet);
      if (ev.ok && ev.value !== '') {
        const n = typeof ev.value === 'number' ? ev.value : parsePtBrNumber(ev.value);
        if (!Number.isNaN(n)) nums.push(n);
      }
    }
  }
  if (!nums.length) return null;
  const sum = nums.reduce((a, b) => a + b, 0);
  return {
    sum,
    avg: sum / nums.length,
    min: Math.min(...nums),
    max: Math.max(...nums)
  };
}

/**
 * Avaliador puro de progresso dos desafios (usado na UI e nos testes automatizados Node.js).
 * Retorna { newlyCompletedSteps: string[], newlyCompletedChallenges: string[] }
 */
export function evaluateChallengesProgress(progressState, event, snapshot) {
  const newlyCompletedSteps = [];
  const newlyCompletedChallenges = [];

  if (!progressState.meta) progressState.meta = {};

  const markStep = (challengeId, stepId) => {
    if (!progressState.completedSteps[challengeId]) {
      progressState.completedSteps[challengeId] = {};
    }
    if (!progressState.completedSteps[challengeId][stepId]) {
      progressState.completedSteps[challengeId][stepId] = true;
      newlyCompletedSteps.push(stepId);
    }
  };

  const wb = snapshot?.workbook || null;
  const wbName = wb ? cleanFileName(wb.name) : '';
  const activeSheet = wb ? wb.sheets[wb.activeSheetIndex] : null;
  const activeSheetNorm = activeSheet ? normalizeName(activeSheet.name) : '';
  const isExercBasico = wbName === 'EXERC_BASICO_2016';

  const getSheetByNorm = (normName) =>
    wb?.sheets?.find((s) => normalizeName(s.name) === normName) || null;

  // ---------------- DESAFIO 1 ----------------
  if (isExercBasico) {
    markStep('desafio1', 'c1_open');
    if (activeSheetNorm === 'FIXA1') {
      markStep('desafio1', 'c1_fixa1');
      if (Number(activeSheet.zoom) === 100) {
        markStep('desafio1', 'c1_zoom');
      }
    }
    if (snapshot?.ribbonMode === 'tabs-only') {
      markStep('desafio1', 'c1_ribbon');
    }
    if (event?.type === 'save' && event?.source === 'qat') {
      markStep('desafio1', 'c1_save_qat');
    }
  }

  if (
    (event?.type === 'open_template' && normalizeName(event.templateName) === 'LISTA DE FILMES') ||
    wbName === 'LISTA DE FILMES' ||
    wb?.fromTemplate === 'Lista de filmes'
  ) {
    markStep('desafio1', 'c1_template');
  }

  if (wb && (wb.fromTemplate === 'Lista de filmes' || wbName === 'LISTA DE FILMES' || wbName.includes('FILMES'))) {
    const sh = wb.sheets[0];
    const hasMartins = Object.values(sh?.cells || {}).some((val) => {
      const n = normalizeName(val);
      return n === 'MARTINS' || n === 'FAMILIA MARTINS' || n.includes('MARTINS');
    });
    if (hasMartins) {
      markStep('desafio1', 'c1_martins');
    }
  }

  if (event?.type === 'save_as' && cleanFileName(event.fileName) === 'FILMES FAMILIA MARTINS') {
    markStep('desafio1', 'c1_save_as');
  }

  // ---------------- DESAFIO 2 ----------------
  if (isExercBasico) {
    markStep('desafio2', 'c2_open');

    const vendasSheet = getSheetByNorm('VENDASPORREGIAO');
    if (vendasSheet) {
      markStep('desafio2', 'c2_rename');

      if (activeSheet === vendasSheet && Array.isArray(snapshot?.selectedRows)) {
        const rowsSet = new Set(snapshot.selectedRows);
        if (rowsSet.has(7) && rowsSet.has(9) && rowsSet.has(11)) {
          markStep('desafio2', 'c2_select_rows');
        }
      }

      const h7 = vendasSheet.rowHeights?.[7] ?? vendasSheet.defaultRowHeight;
      const h9 = vendasSheet.rowHeights?.[9] ?? vendasSheet.defaultRowHeight;
      const h11 = vendasSheet.rowHeights?.[11] ?? vendasSheet.defaultRowHeight;
      const allRows25 = Number(vendasSheet.defaultRowHeight) === 25;
      const selectedRows25 = Number(h7) === 25 && Number(h9) === 25 && Number(h11) === 25;
      if (allRows25 || selectedRows25) {
        markStep('desafio2', 'c2_row_height');
      }

      if (
        normalizeName(vendasSheet.cells?.A1) === 'VENDEDOR' &&
        isRowEmpty(vendasSheet, 2) &&
        String(vendasSheet.cells?.A3 ?? '').trim() !== ''
      ) {
        markStep('desafio2', 'c2_insert_row2');
      }

      const c2 = progressState.completedSteps.desafio2 || {};
      if (
        (event?.type === 'save' || event?.type === 'save_as') &&
        c2.c2_rename &&
        c2.c2_row_height &&
        c2.c2_insert_row2
      ) {
        markStep('desafio2', 'c2_save');
      }
    }
  }

  // ---------------- DESAFIO 3 ----------------
  if (isExercBasico && activeSheetNorm === 'VENDASPORREGIAO') {
    if (event?.type === 'insert_row' && Number(event.insertedRow) === 11) {
      markStep('desafio3', 'c3_insert_row11');
    }

    const c = activeSheet.cells || {};
    const a11Ok = normalizeName(c.A11) === 'RENATA MALDONADO';
    const b11Ok = String(c.B11 ?? '').trim() === '12/03/2013';
    const c11Num = parsePtBrNumber(c.C11);
    const c11Ok = !Number.isNaN(c11Num) && Math.abs(c11Num - 52367.88) < 0.01;
    const d11Ok = normalizeName(c.D11) === 'NORDESTE';
    const e11Ok = normalizeName(c.E11) === 'BA';
    const f11Ok = normalizeName(c.F11) === 'IRECE';

    if (a11Ok && b11Ok && c11Ok && d11Ok && e11Ok && f11Ok) {
      markStep('desafio3', 'c3_fill_row11');
    }

    if ((event?.type === 'save' || event?.type === 'save_as') && progressState.completedSteps.desafio3?.c3_fill_row11) {
      progressState.meta.c3SavedWithData = true;
    }
  }

  if (
    event?.type === 'close_workbook' &&
    cleanFileName(event.fileName) === 'EXERC_BASICO_2016' &&
    progressState.completedSteps.desafio3?.c3_fill_row11 &&
    progressState.meta.c3SavedWithData
  ) {
    markStep('desafio3', 'c3_save_close');
  }

  // ---------------- DESAFIO 4 (Módulo 3: Tabelas, Filtros e Converter em Intervalo) ----------------
  if (isExercBasico) {
    markStep('desafio4', 'c4_open');
    if (activeSheetNorm === 'FIXA4') markStep('desafio4', 'c4_fixa4');
    if (activeSheetNorm === 'FIXA4_8') markStep('desafio4', 'c4_fixa4_8');

    const fixa4 = getSheetByNorm('FIXA4');
    if (fixa4) {
      const tbl = (fixa4.tables || []).find((t) => t.style === 'light-5') || (fixa4.tables || [])[0];
      if (tbl && tbl.style === 'light-5') {
        markStep('desafio4', 'c4_table');
      }
      if (checkColsWidth(fixa4, [0, 1, 2, 3, 4, 5], 22)) {
        markStep('desafio4', 'c4_colwidth');
      }
      if (tbl && normalizeName(tbl.name) === 'VENDASPORREGIAO') {
        markStep('desafio4', 'c4_tblname');
      }
      if (tbl && tbl.filters) {
        const f0 = tbl.filters[0];
        if (Array.isArray(f0) && f0.length === 1 && normalizeName(f0[0]) === 'ROSA VALENTE') {
          markStep('desafio4', 'c4_filter_rosa');
        }
        const f3 = tbl.filters[3];
        if (Array.isArray(f3) && f3.length === 1 && normalizeName(f3[0]) === 'SUDESTE') {
          markStep('desafio4', 'c4_filter_sudeste');
        }
      }
    }

    const fixa4_8 = getSheetByNorm('FIXA4_8');
    if (fixa4_8) {
      if (
        (event?.type === 'convert_to_range' && activeSheetNorm === 'FIXA4_8') ||
        (fixa4_8.convertedFromTable && (fixa4_8.tables || []).length === 0)
      ) {
        markStep('desafio4', 'c4_convert');
      }
    }

    const c4 = progressState.completedSteps.desafio4 || {};
    if (
      (event?.type === 'save' || event?.type === 'save_as') &&
      c4.c4_table &&
      c4.c4_tblname &&
      c4.c4_convert
    ) {
      progressState.meta.c4SavedReady = true;
    }
  }

  if (
    event?.type === 'close_workbook' &&
    cleanFileName(event.fileName) === 'EXERC_BASICO_2016' &&
    progressState.completedSteps.desafio4?.c4_convert &&
    progressState.meta.c4SavedReady
  ) {
    markStep('desafio4', 'c4_save_close');
  }

  // ---------------- DESAFIO 5 (Módulo 3: Mesclar, Girar, Cor, Largura e AutoAjuste) ----------------
  if (isExercBasico) {
    markStep('desafio5', 'c5_open');
    if (activeSheetNorm === 'FIXA5') markStep('desafio5', 'c5_fixa5');

    const fixa5 = getSheetByNorm('FIXA5');
    if (fixa5) {
      if (Number(fixa5.zoom) === 90) {
        markStep('desafio5', 'c5_zoom90');
      }
      if (hasMerge(fixa5, 'A1:G1') && normalizeName(fixa5.cells?.A1) === 'DADOS DE VENDAS') {
        markStep('desafio5', 'c5_merge_title');
      }

      // Etapa 5: selecionou A2:A11 (ou clicou em Alinhamento / Mesclar com A2:A11)
      if (activeSheet === fixa5) {
        const selRange = snapshot?.selectedRange ? String(snapshot.selectedRange).toUpperCase() : '';
        if (selRange === 'A2:A11' || selRange === 'A11:A2') {
          markStep('desafio5', 'c5_select_a2a11');
        }
      }

      // Etapa 6: Mesclar e Centralizar A2:A11 + "RESUMO 2017"
      if (
        hasMerge(fixa5, 'A2:A11') &&
        normalizeName(fixa5.cells?.A2) === 'RESUMO 2017'
      ) {
        markStep('desafio5', 'c5_select_a2a11');
        markStep('desafio5', 'c5_merge_side');
      }

      // Etapa 7: Girar Texto Para Cima em A2:A11
      if (fixa5.styles?.A2?.rotate === 'up') {
        markStep('desafio5', 'c5_rotate_up');
      }

      // Etapa 8: Alinhar no Meio os dois títulos (A1:G1 e A2:A11 — aceita juntos com CTRL ou sequencial!)
      if (fixa5.styles?.A1?.vAlign === 'middle' && fixa5.styles?.A2?.vAlign === 'middle') {
        markStep('desafio5', 'c5_valign_mid');
      }

      // Etapa 9: Preenchimento Azul, Ênfase 1, Mais Claro 80% nos dois títulos
      if (isBlue80Style(fixa5.styles?.A1) && isBlue80Style(fixa5.styles?.A2)) {
        markStep('desafio5', 'c5_fill_blue80');
      }

      // Etapa 10: Altura da Linha 1 = 30
      if (Number(fixa5.rowHeights?.[1]) === 30) {
        markStep('desafio5', 'c5_row1_h30');
      }

      // Etapa 11: Largura da Coluna A = 10
      if (Number(fixa5.colWidthUnits?.[0]) === 10) {
        markStep('desafio5', 'c5_colA_w10');
      }

      // Etapa 12: AutoAjuste nas colunas B até G (índices 1..6)
      const autoSet = new Set(fixa5.autoFittedCols || []);
      if ([1, 2, 3, 4, 5, 6].every((c) => autoSet.has(c))) {
        markStep('desafio5', 'c5_autofit_bg');
      }
    }
  }

  // ---------------- DESAFIO 6 (Módulo 3: Tabela Clara 1, Largura 20, Localizar/Substituir) ----------------
  if (isExercBasico) {
    markStep('desafio6', 'c6_open');
    if (activeSheetNorm === 'FIXA6') markStep('desafio6', 'c6_fixa6');

    const fixa6 = getSheetByNorm('FIXA6');
    if (fixa6) {
      const tbl = (fixa6.tables || []).find((t) => t.style === 'light-1') || (fixa6.tables || [])[0];
      if (tbl && tbl.style === 'light-1') {
        markStep('desafio6', 'c6_table');
      }
      if (checkColsWidth(fixa6, [0, 1, 2, 3, 4, 5], 20)) {
        markStep('desafio6', 'c6_colwidth20');
      }
      if (tbl && normalizeName(tbl.name) === 'VENDAS2017') {
        markStep('desafio6', 'c6_tblname');
      }

      // Etapa 6: Substituiu todas as ocorrências de "Saudável" por "Iraquara" com preenchimento "Azul Claro"
      let remainingSaudavel = 0;
      let coloredIraquara = 0;
      for (const [cellId, val] of Object.entries(fixa6.cells || {})) {
        const n = normalizeName(val);
        if (n === 'SAUDAVEL' || n.includes('SAUDAVEL')) remainingSaudavel++;
        if (n === 'IRAQUARA' && isLightBlueStyle(fixa6.styles?.[cellId])) {
          coloredIraquara++;
        }
      }
      if (remainingSaudavel === 0 && coloredIraquara >= 3) {
        markStep('desafio6', 'c6_replace');
      }
    }
  }

  // ---------------- DESAFIO 7 (Módulo 4: Duas Tabelas Clara 17 + Fórmulas em P2:P5) ----------------
  if (isExercBasico) {
    markStep('desafio7', 'c7_open');
    if (activeSheetNorm === 'FIXA7') markStep('desafio7', 'c7_fixa7');

    const fixa7 = getSheetByNorm('FIXA7');
    if (fixa7) {
      const tblResumo = findTableByRange(fixa7, 'A1:M17');
      if (tblResumo && tblResumo.style === 'light-17') {
        markStep('desafio7', 'c7_tbl_resumo');
        if (normalizeName(tblResumo.name) === 'RESUMOCIDADES') {
          markStep('desafio7', 'c7_name_resumo');
        }
      }

      const tblTotal = findTableByRange(fixa7, 'O1:P5');
      if (tblTotal && tblTotal.style === 'light-17') {
        markStep('desafio7', 'c7_tbl_total');
        if (normalizeName(tblTotal.name) === 'TOTALGERAL') {
          markStep('desafio7', 'c7_name_total');
        }
      }

      // Etapa 7: P2=SOMA, P3=MÉDIA, P4=MÍNIMO, P5=MÁXIMO (aceita tanto B2:M17 quanto ResumoCidades!)
      const stats = computeNumericStats(fixa7, 1, 12, 2, 17);
      if (stats) {
        const p2Raw = normalizeName(fixa7.cells?.P2 || '');
        const p3Raw = normalizeName(fixa7.cells?.P3 || '');
        const p4Raw = normalizeName(fixa7.cells?.P4 || '');
        const p5Raw = normalizeName(fixa7.cells?.P5 || '');

        const p2Ev = evaluateCell('P2', fixa7);
        const p3Ev = evaluateCell('P3', fixa7);
        const p4Ev = evaluateCell('P4', fixa7);
        const p5Ev = evaluateCell('P5', fixa7);

        const p2Ok = p2Raw.startsWith('=') && p2Raw.includes('SOMA(') && p2Ev.ok && Math.abs(Number(p2Ev.value) - stats.sum) < 0.1;
        const p3Ok = p3Raw.startsWith('=') && p3Raw.includes('MEDIA(') && p3Ev.ok && Math.abs(Number(p3Ev.value) - stats.avg) < 0.1;
        const p4Ok = p4Raw.startsWith('=') && p4Raw.includes('MINIMO(') && p4Ev.ok && Math.abs(Number(p4Ev.value) - stats.min) < 0.1;
        const p5Ok = p5Raw.startsWith('=') && p5Raw.includes('MAXIMO(') && p5Ev.ok && Math.abs(Number(p5Ev.value) - stats.max) < 0.1;

        if (p2Ok && p3Ok && p4Ok && p5Ok) {
          markStep('desafio7', 'c7_formulas');
        }
      }
    }
  }

  // ---------------- DESAFIO 8 (Módulo 4: Fixa8 A1:F5117, Clara 2, Classificar 2 níveis, Filtro Numérico) ----------------
  if (isExercBasico) {
    markStep('desafio8', 'c8_open');
    if (activeSheetNorm === 'FIXA8') markStep('desafio8', 'c8_fixa8');

    const fixa8 = getSheetByNorm('FIXA8');
    if (fixa8) {
      const tbl8 = findTableByRange(fixa8, 'A1:F5117') || (fixa8.tables || [])[0];
      if (tbl8 && tbl8.style === 'light-2' && String(tbl8.range || '').toUpperCase() === 'A1:F5117') {
        markStep('desafio8', 'c8_table');
      }
      if (tbl8 && normalizeName(tbl8.name) === 'CLASSIFICAR_FILTRAR') {
        markStep('desafio8', 'c8_tblname');
      }

      // Etapa 5: Classificar 2 níveis: Nível 1 Vendedor (col 0, asc) + Nível 2 Valor (col 2, desc)
      const spec = fixa8.sortSpec || [];
      if (
        spec.length >= 2 &&
        Number(spec[0].col) === 0 && spec[0].dir === 'asc' &&
        Number(spec[1].col) === 2 && spec[1].dir === 'desc'
      ) {
        markStep('desafio8', 'c8_sort');
      }

      // Etapa 6: Região = Sudeste (col 3), Vendedor = Benjamim Bicudo (col 0), Valor > 8.500.200,93 (col 2)
      if (tbl8) {
        const fReg = tbl8.filters?.[3];
        const fVend = tbl8.filters?.[0];
        const nfVal = tbl8.numFilters?.[2];
        const regOk = Array.isArray(fReg) && fReg.length === 1 && normalizeName(fReg[0]) === 'SUDESTE';
        const vendOk = Array.isArray(fVend) && fVend.length === 1 && normalizeName(fVend[0]) === 'BENJAMIM BICUDO';
        const valOk =
          nfVal &&
          nfVal.op === 'gt' &&
          typeof nfVal.value === 'number' &&
          Math.abs(nfVal.value - 8500200.93) < 0.02;

        if (regOk && vendOk && valOk) {
          markStep('desafio8', 'c8_filter');
        }
      }

      const c8 = progressState.completedSteps.desafio8 || {};
      if (
        (event?.type === 'save' || event?.type === 'save_as') &&
        c8.c8_table &&
        c8.c8_tblname &&
        c8.c8_sort &&
        c8.c8_filter
      ) {
        progressState.meta.c8SavedReady = true;
      }
    }
  }

  if (
    event?.type === 'close_workbook' &&
    cleanFileName(event.fileName) === 'EXERC_BASICO_2016' &&
    progressState.completedSteps.desafio8?.c8_filter &&
    progressState.meta.c8SavedReady
  ) {
    markStep('desafio8', 'c8_save_close');
  }

  // ---------------- DESAFIO 9 (Módulo 5: Gráfico Colunas Agrupadas Valor x UF, Paisagem + Imprimir, Mover) ----------------
  if (isExercBasico) {
    markStep('desafio9', 'c9_open');

    // Coleta todos os gráficos existentes em planilhas ou em abas dedicadas de gráfico
    const allCharts = [];
    for (const sh of wb.sheets || []) {
      if (sh.type === 'chart' && sh.chart) {
        allCharts.push({ chart: sh.chart, sheet: sh, isDedicatedSheet: true });
      }
      for (const ch of sh.charts || []) {
        allCharts.push({ chart: ch, sheet: sh, isDedicatedSheet: false });
      }
    }

    const colChartEntry = allCharts.find((entry) => entry.chart?.type === 'column-clustered');
    if (colChartEntry) {
      markStep('desafio9', 'c9_chart');

      const catOk = normalizeName(colChartEntry.chart.categoryLabel) === 'UF';
      const valOk = normalizeName(colChartEntry.chart.valueLabel) === 'VALOR';
      if (catOk && valOk) {
        markStep('desafio9', 'c9_data');
      }
    }

    // Etapa 4: Orientação Paisagem + Visualizar Impressão do gráfico
    if (
      event?.type === 'print_preview' &&
      event.orientation === 'landscape' &&
      (event.hasChart || Boolean(colChartEntry))
    ) {
      markStep('desafio9', 'c9_print_landscape');
    }

    // Etapa 5: Mover gráfico para nova planilha dedicada
    const movedEntry = allCharts.find((entry) => entry.isDedicatedSheet && entry.chart?.type === 'column-clustered');
    if (movedEntry || event?.type === 'move_chart_new_sheet') {
      markStep('desafio9', 'c9_move_sheet');
    }

    const c9 = progressState.completedSteps.desafio9 || {};
    if (
      (event?.type === 'save' || event?.type === 'save_as') &&
      c9.c9_chart &&
      c9.c9_data &&
      c9.c9_print_landscape &&
      c9.c9_move_sheet
    ) {
      progressState.meta.c9SavedReady = true;
    }
  }

  if (
    event?.type === 'close_workbook' &&
    cleanFileName(event.fileName) === 'EXERC_BASICO_2016' &&
    progressState.completedSteps.desafio9?.c9_move_sheet &&
    progressState.meta.c9SavedReady
  ) {
    markStep('desafio9', 'c9_save_close');
  }

  // Helper: checa se existe regra de formatação condicional que cubra determinada célula/intervalo
  const hasCondFormatMatch = (sh, colLetter, predicate) => {
    const rules = sh?.condFormats || [];
    return rules.some((rule) => {
      const rangeStr = String(rule.range || '').toUpperCase();
      const coversCol = rangeStr.includes(colLetter);
      return coversCol && predicate(rule);
    });
  };

  // ---------------- DESAFIO 10 (Metas_Equipe: $G$1 + AutoFill, SE, Formatação Condicional) ----------------
  if (wbName === 'METAS_EQUIPE') {
    markStep('desafio10', 'c10_open');
    const sh = getSheetByNorm('METAS') || activeSheet;
    if (sh) {
      const d2Raw = String(sh.cells?.D2 ?? '').toUpperCase();
      const hasAbsG1 = d2Raw.includes('$G$1') || d2Raw.includes('G$1') || d2Raw.includes('$G1');
      let commOk = hasAbsG1;
      for (let r = 2; r <= 8 && commOk; r++) {
        const raw = String(sh.cells?.[`D${r}`] ?? '').trim();
        const cVal = parsePtBrNumber(sh.cells?.[`C${r}`]);
        const ev = evaluateCell(`D${r}`, sh, new Set(), wb);
        if (!raw.startsWith('=') || !ev.ok || Number.isNaN(cVal) || Math.abs(Number(ev.value) - cVal * 0.05) > 0.1) {
          commOk = false;
        }
      }
      if (commOk) markStep('desafio10', 'c10_comm');

      let statusOk = true;
      for (let r = 2; r <= 8 && statusOk; r++) {
        const raw = normalizeName(sh.cells?.[`E${r}`] ?? '');
        const cVal = parsePtBrNumber(sh.cells?.[`C${r}`]);
        const ev = evaluateCell(`E${r}`, sh, new Set(), wb);
        const expected = cVal >= 10000 ? 'BATEU' : 'ABAIXO';
        if (!raw.startsWith('=') || !raw.includes('SE(') || !ev.ok || normalizeName(ev.value) !== expected) {
          statusOk = false;
        }
      }
      if (statusOk) markStep('desafio10', 'c10_status');

      const hasGreenBateu = hasCondFormatMatch(
        sh,
        'E',
        (rule) => rule.preset === 'green' && normalizeName(rule.value).includes('BATEU')
      );
      const hasRedAbaixo = hasCondFormatMatch(
        sh,
        'E',
        (rule) => rule.preset === 'red' && normalizeName(rule.value).includes('ABAIXO')
      );
      if (hasGreenBateu && hasRedAbaixo) markStep('desafio10', 'c10_cf');

      const c10 = progressState.completedSteps.desafio10 || {};
      if ((event?.type === 'save' || event?.type === 'save_as') && c10.c10_comm && c10.c10_status && c10.c10_cf) {
        markStep('desafio10', 'c10_save');
      }
    }
  }

  // ---------------- DESAFIO 11 (Gastos_Mensais: CONT.SE, SOMASE, SOMA + Moeda) ----------------
  if (wbName === 'GASTOS_MENSAIS') {
    markStep('desafio11', 'c11_open');
    const sh = getSheetByNorm('GASTOS') || activeSheet;
    if (sh) {
      const expectedCounts = [4, 4, 4];
      const expectedSums = [905.5, 599.5, 2600];
      let contOk = true;
      for (let i = 0; i < 3 && contOk; i++) {
        const r = i + 2;
        const raw = normalizeName(sh.cells?.[`F${r}`] ?? '');
        const ev = evaluateCell(`F${r}`, sh, new Set(), wb);
        if (!raw.startsWith('=') || !raw.includes('CONT.SE(') || !ev.ok || Number(ev.value) !== expectedCounts[i]) {
          contOk = false;
        }
      }
      if (contOk) markStep('desafio11', 'c11_contse');

      let somaSeOk = true;
      for (let i = 0; i < 3 && somaSeOk; i++) {
        const r = i + 2;
        const raw = normalizeName(sh.cells?.[`G${r}`] ?? '');
        const ev = evaluateCell(`G${r}`, sh, new Set(), wb);
        if (!raw.startsWith('=') || !raw.includes('SOMASE(') || !ev.ok || Math.abs(Number(ev.value) - expectedSums[i]) > 0.1) {
          somaSeOk = false;
        }
      }
      if (somaSeOk) markStep('desafio11', 'c11_somase');

      const g5Raw = normalizeName(sh.cells?.G5 ?? '');
      const g5Ev = evaluateCell('G5', sh, new Set(), wb);
      const totalOk = g5Raw.startsWith('=') && g5Raw.includes('SOMA(') && g5Ev.ok && Math.abs(Number(g5Ev.value) - 4105) < 0.1;
      const currOk = ['G2', 'G3', 'G4', 'G5'].every((id) => Boolean(sh.styles?.[id]?.currency));
      if (totalOk && currOk) markStep('desafio11', 'c11_total_curr');

      const c11 = progressState.completedSteps.desafio11 || {};
      if ((event?.type === 'save' || event?.type === 'save_as') && c11.c11_contse && c11.c11_somase && c11.c11_total_curr) {
        markStep('desafio11', 'c11_save');
      }
    }
  }

  // ---------------- DESAFIO 12 (Catalogo_PROCV: PROCV entre abas, Subtotal, Total) ----------------
  if (wbName === 'CATALOGO_PROCV') {
    markStep('desafio12', 'c12_open');
    const sh = getSheetByNorm('PEDIDO') || activeSheet;
    if (sh) {
      const expectedProds = ['MOUSE SEM FIO', 'WEBCAM FULL HD', 'TECLADO MECANICO', 'HEADSET USB'];
      const expectedPrices = [129.5, 310, 249.9, 189];
      const expectedSubs = [259, 310, 999.6, 567];

      let prodOk = true;
      for (let i = 0; i < 4 && prodOk; i++) {
        const r = i + 2;
        const raw = normalizeName(sh.cells?.[`B${r}`] ?? '');
        const ev = evaluateCell(`B${r}`, sh, new Set(), wb);
        if (!raw.startsWith('=') || !raw.includes('PROCV(') || !ev.ok || normalizeName(ev.value) !== expectedProds[i]) {
          prodOk = false;
        }
      }
      if (prodOk) markStep('desafio12', 'c12_procv_prod');

      let priceOk = true;
      for (let i = 0; i < 4 && priceOk; i++) {
        const r = i + 2;
        const raw = normalizeName(sh.cells?.[`C${r}`] ?? '');
        const ev = evaluateCell(`C${r}`, sh, new Set(), wb);
        if (!raw.startsWith('=') || !raw.includes('PROCV(') || !ev.ok || Math.abs(Number(ev.value) - expectedPrices[i]) > 0.05) {
          priceOk = false;
        }
      }
      if (priceOk) markStep('desafio12', 'c12_procv_price');

      let subOk = true;
      for (let i = 0; i < 4 && subOk; i++) {
        const r = i + 2;
        const raw = String(sh.cells?.[`E${r}`] ?? '').trim();
        const ev = evaluateCell(`E${r}`, sh, new Set(), wb);
        if (!raw.startsWith('=') || !ev.ok || Math.abs(Number(ev.value) - expectedSubs[i]) > 0.1) {
          subOk = false;
        }
      }
      const e6Raw = normalizeName(sh.cells?.E6 ?? '');
      const e6Ev = evaluateCell('E6', sh, new Set(), wb);
      const totOk = e6Raw.startsWith('=') && e6Raw.includes('SOMA(') && e6Ev.ok && Math.abs(Number(e6Ev.value) - 2135.6) < 0.1;
      if (subOk && totOk) markStep('desafio12', 'c12_totals');

      const c12 = progressState.completedSteps.desafio12 || {};
      if ((event?.type === 'save' || event?.type === 'save_as') && c12.c12_procv_prod && c12.c12_procv_price && c12.c12_totals) {
        markStep('desafio12', 'c12_save');
      }
    }
  }

  // ---------------- DESAFIO 13 (Chefão 1 — Financas_Chefao: Congelar, SOMASE, SE, CF, Pizza) ----------------
  if (wbName === 'FINANCAS_CHEFAO') {
    markStep('desafio13', 'c13_open');
    const sh = getSheetByNorm('FINANCAS') || activeSheet;
    if (sh) {
      if ((sh.freeze?.rows || 0) >= 1) {
        markStep('desafio13', 'c13_freeze');
      }

      const expectedReal = [2430, 1380, 530, 720, 495];
      let somaseOk = true;
      for (let i = 0; i < 5 && somaseOk; i++) {
        const r = i + 2;
        const raw = normalizeName(sh.cells?.[`G${r}`] ?? '');
        const ev = evaluateCell(`G${r}`, sh, new Set(), wb);
        if (!raw.startsWith('=') || !raw.includes('SOMASE(') || !ev.ok || Math.abs(Number(ev.value) - expectedReal[i]) > 0.1) {
          somaseOk = false;
        }
      }

      let seOk = true;
      const statusVals = [];
      for (let i = 0; i < 5 && seOk; i++) {
        const r = i + 2;
        const raw = normalizeName(sh.cells?.[`H${r}`] ?? '');
        const ev = evaluateCell(`H${r}`, sh, new Set(), wb);
        if (!raw.startsWith('=') || !raw.includes('SE(') || !ev.ok || String(ev.value ?? '').trim() === '') {
          seOk = false;
        } else {
          statusVals.push(normalizeName(ev.value));
        }
      }
      // Linhas 3 (Alimentação) e 5 (Lazer) ultrapassam o orçamento -> devem diferir das linhas OK (2, 4, 6)
      if (somaseOk && seOk && statusVals.length === 5) {
        const okMatch = statusVals[0] === statusVals[2] && statusVals[0] === statusVals[4];
        const overMatch = statusVals[1] === statusVals[3] && statusVals[1] !== statusVals[0];
        if (okMatch && overMatch) markStep('desafio13', 'c13_formulas');
      }

      const cfOk = hasCondFormatMatch(sh, 'H', () => true);
      if (cfOk) markStep('desafio13', 'c13_cf');

      const hasPie = (wb.sheets || []).some(
        (s) => (s.type === 'chart' && s.chart?.type === 'pie') || (s.charts || []).some((ch) => ch.type === 'pie')
      );
      const c13 = progressState.completedSteps.desafio13 || {};
      if ((event?.type === 'save' || event?.type === 'save_as') && hasPie && c13.c13_freeze && c13.c13_formulas && c13.c13_cf) {
        markStep('desafio13', 'c13_pie_save');
      }
    }
  }

  // ---------------- DESAFIO 14 (Chefão 2 — RH_Chefao: PROCV, SE, Tabela, Classificar 2 níveis, Filtrar Tecnologia) ----------------
  if (wbName === 'RH_CHEFAO') {
    markStep('desafio14', 'c14_open');
    const folha = getSheetByNorm('FOLHA') || activeSheet;
    const cargos = getSheetByNorm('CARGOS');
    if (folha && cargos) {
      const salaryByRole = new Map();
      for (let r = 2; r <= 7; r++) {
        const role = normalizeName(cargos.cells?.[`A${r}`]);
        const sal = parsePtBrNumber(cargos.cells?.[`B${r}`]);
        if (role && !Number.isNaN(sal)) salaryByRole.set(role, sal);
      }

      let procvOk = true;
      let bonusFinalOk = true;
      for (let r = 2; r <= 11; r++) {
        const role = normalizeName(folha.cells?.[`C${r}`]);
        const expectedSal = salaryByRole.get(role);
        const evalScore = parsePtBrNumber(folha.cells?.[`D${r}`]);

        const eRaw = normalizeName(folha.cells?.[`E${r}`] ?? '');
        const eEv = evaluateCell(`E${r}`, folha, new Set(), wb);
        if (!eRaw.startsWith('=') || !eRaw.includes('PROCV(') || !eEv.ok || expectedSal === undefined || Math.abs(Number(eEv.value) - expectedSal) > 0.5) {
          procvOk = false;
        }

        const fRaw = normalizeName(folha.cells?.[`F${r}`] ?? '');
        const fEv = evaluateCell(`F${r}`, folha, new Set(), wb);
        const expectedBonus = !Number.isNaN(evalScore) && evalScore >= 8 && expectedSal ? expectedSal * 0.1 : 0;
        if (!fRaw.startsWith('=') || !fRaw.includes('SE(') || !fEv.ok || Math.abs(Number(fEv.value) - expectedBonus) > 0.5) {
          bonusFinalOk = false;
        }

        const gRaw = String(folha.cells?.[`G${r}`] ?? '').trim();
        const gEv = evaluateCell(`G${r}`, folha, new Set(), wb);
        if (!gRaw.startsWith('=') || !gEv.ok || expectedSal === undefined || Math.abs(Number(gEv.value) - (expectedSal + expectedBonus)) > 0.5) {
          bonusFinalOk = false;
        }
      }
      if (procvOk) markStep('desafio14', 'c14_procv');
      if (bonusFinalOk) markStep('desafio14', 'c14_bonus_final');

      const tbl14 = (folha.tables || [])[0] || null;
      const spec14 = folha.sortSpec || [];
      const sortOk =
        spec14.length >= 2 &&
        Number(spec14[0].col) === 1 && spec14[0].dir === 'asc' &&
        Number(spec14[1].col) === 6 && spec14[1].dir === 'desc';
      const fDept = tbl14?.filters?.[1];
      const filterOk = Array.isArray(fDept) && fDept.length === 1 && normalizeName(fDept[0]) === 'TECNOLOGIA';
      if (tbl14 && sortOk && filterOk) markStep('desafio14', 'c14_tbl_sort_filter');

      const c14 = progressState.completedSteps.desafio14 || {};
      if ((event?.type === 'save' || event?.type === 'save_as') && c14.c14_procv && c14.c14_bonus_final && c14.c14_tbl_sort_filter) {
        markStep('desafio14', 'c14_save');
      }
    }
  }

  // ---------------- DESAFIO 15 (Chefão Final — Relatorio_Final: DeskOS, Mesclar+AutoAjuste, KPIs, Linhas movido, Paisagem+Imprimir+Fechar) ----------------
  if (
    event?.type === 'open_workbook' &&
    event?.source === 'deskos' &&
    cleanFileName(event.fileName || wb?.name) === 'RELATORIO_FINAL'
  ) {
    markStep('desafio15', 'c15_open_deskos');
  }

  if (wbName === 'RELATORIO_FINAL') {
    const painel = getSheetByNorm('PAINEL') || wb.sheets[0];
    if (painel) {
      const mergedA1F1 = hasMerge(painel, 'A1:F1');
      const a1Style = painel.styles?.A1 || {};
      const titleStyled = Boolean(a1Style.bg) && (a1Style.align === 'center' || mergedA1F1);
      const autoFitted = new Set(painel.autoFittedCols || []);
      const colsAF = [0, 1, 2, 3, 4, 5].every((c) => autoFitted.has(c));
      if (mergedA1F1 && titleStyled && colsAF) {
        markStep('desafio15', 'c15_title_autofit');
      }

      const i3Raw = normalizeName(painel.cells?.I3 ?? '');
      const i4Raw = normalizeName(painel.cells?.I4 ?? '');
      const i5Raw = normalizeName(painel.cells?.I5 ?? '');
      const i6Raw = normalizeName(painel.cells?.I6 ?? '');
      const i7Raw = normalizeName(painel.cells?.I7 ?? '');

      const i3Ev = evaluateCell('I3', painel, new Set(), wb);
      const i4Ev = evaluateCell('I4', painel, new Set(), wb);
      const i5Ev = evaluateCell('I5', painel, new Set(), wb);
      const i6Ev = evaluateCell('I6', painel, new Set(), wb);
      const i7Ev = evaluateCell('I7', painel, new Set(), wb);

      const i3Ok = i3Raw.startsWith('=') && i3Raw.includes('SOMA(') && i3Ev.ok && Math.abs(Number(i3Ev.value) - 576400) < 1;
      const i4Ok = i4Raw.startsWith('=') && i4Raw.includes('MEDIA(') && i4Ev.ok && Math.abs(Number(i4Ev.value) - 576400 / 12) < 1;
      const i5Ok = i5Raw.startsWith('=') && i5Raw.includes('MAXIMO(') && i5Ev.ok && Math.abs(Number(i5Ev.value) - 64800) < 1;
      const i6Ok = i6Raw.startsWith('=') && i6Raw.includes('SOMASE(') && i6Ev.ok && Math.abs(Number(i6Ev.value) - 510600) < 1;
      const i7Ok = i7Raw.startsWith('=') && i7Raw.includes('PROCV(') && i7Ev.ok && normalizeName(i7Ev.value) === 'BEATRIZ NOGUEIRA';

      if (i3Ok && i4Ok && i5Ok && i6Ok && i7Ok) {
        markStep('desafio15', 'c15_kpis');
      }

      const movedLineSheet = (wb.sheets || []).find((s) => s.type === 'chart' && s.chart?.type === 'line');
      if (movedLineSheet) {
        markStep('desafio15', 'c15_line_move');
      }

      if (event?.type === 'print_preview' && event.orientation === 'landscape') {
        progressState.meta.c15PrintOk = true;
      }

      const c15 = progressState.completedSteps.desafio15 || {};
      if (
        (event?.type === 'save' || event?.type === 'save_as') &&
        c15.c15_title_autofit &&
        c15.c15_kpis &&
        c15.c15_line_move &&
        progressState.meta.c15PrintOk
      ) {
        progressState.meta.c15SavedReady = true;
      }
    }
  }

  if (
    event?.type === 'close_workbook' &&
    cleanFileName(event.fileName) === 'RELATORIO_FINAL' &&
    progressState.completedSteps.desafio15?.c15_line_move &&
    progressState.meta.c15PrintOk &&
    progressState.meta.c15SavedReady
  ) {
    markStep('desafio15', 'c15_print_close');
  }

  // Verifica desafios recém-completados (totalmente genérico para N desafios!)
  for (const ch of CHALLENGES_DEF) {
    const map = progressState.completedSteps[ch.id] || {};
    const allDone = ch.steps.every((s) => Boolean(map[s.id]));
    if (allDone && !progressState.completedChallenges[ch.id]) {
      progressState.completedChallenges[ch.id] = true;
      newlyCompletedChallenges.push(ch.id);
    }
  }

  // Sincroniza conquistas estruturadas (preparadas para a estante 3D da V6)
  const newlyUnlockedAchievements = syncAchievements(progressState);

  return { newlyCompletedSteps, newlyCompletedChallenges, newlyUnlockedAchievements };
}

function createEmptyCompletedMap() {
  const map = {};
  for (const ch of CHALLENGES_DEF) map[ch.id] = {};
  return map;
}

export class ChallengesManager {
  constructor(audio, { onEnterPc, onOpenDeskOS, onAchievementsChanged } = {}) {
    this.audio = audio;
    this.onEnterPc = onEnterPc;
    this.onOpenDeskOS = onOpenDeskOS;
    this.onAchievementsChanged = onAchievementsChanged;
    this.excel = null;
    this.state = this.loadState();

    this.dom = {
      modal: document.getElementById('challenges-modal'),
      cards: document.getElementById('challenges-cards'),
      postit: document.getElementById('challenge-postit'),
      postitTitle: document.getElementById('postit-title'),
      postitSteps: document.getElementById('postit-steps'),
      postitHintBox: document.getElementById('postit-hint-box'),
      achToast: document.getElementById('achievement-toast'),
      achToastTitle: document.getElementById('ach-toast-title'),
      achToastDesc: document.getElementById('ach-toast-desc'),
      achToastIcon: document.getElementById('ach-toast-icon')
    };

    this.hintVisible = false;
    this.achToastTimer = null;
    this.bindEvents();
    this.renderAll();
  }

  attachExcel(excel) {
    this.excel = excel;
  }

  loadState() {
    const defaults = {
      activeChallengeId: null,
      completedSteps: createEmptyCompletedMap(),
      completedChallenges: {},
      achievements: createEmptyAchievementsMap(),
      meta: {
        c3SavedWithData: false,
        c4SavedReady: false,
        c8SavedReady: false,
        c9SavedReady: false,
        c15PrintOk: false,
        c15SavedReady: false
      }
    };
    try {
      const raw = localStorage.getItem(CHALLENGES_STORAGE_KEY);
      if (!raw) return defaults;
      const parsed = JSON.parse(raw);
      const merged = {
        ...defaults,
        ...parsed,
        completedSteps: { ...defaults.completedSteps, ...(parsed.completedSteps || {}) },
        completedChallenges: { ...(parsed.completedChallenges || {}) },
        achievements: { ...defaults.achievements, ...(parsed.achievements || {}) },
        meta: { ...defaults.meta, ...(parsed.meta || {}) }
      };
      // Sincroniza conquistas retroativamente para jogadores vindos da V1–V4
      syncAchievements(merged);
      return merged;
    } catch {
      return defaults;
    }
  }

  saveState() {
    try {
      localStorage.setItem(CHALLENGES_STORAGE_KEY, JSON.stringify(this.state));
    } catch {
      // ignora
    }
  }

  bindEvents() {
    document.getElementById('btn-hud-challenges')?.addEventListener('click', () => this.openModal());
    document.getElementById('btn-pc-challenges')?.addEventListener('click', () => this.openModal());
    document.getElementById('btn-deskos-challenges')?.addEventListener('click', () => this.openModal());

    document.querySelectorAll('[data-close-overlay="challenges-modal"]').forEach((el) => {
      el.addEventListener('click', () => this.closeModal());
    });

    document.getElementById('btn-free-mode')?.addEventListener('click', () => {
      this.audio?.playClick();
      this.state.activeChallengeId = null;
      this.saveState();
      this.closeModal();
      this.renderPostit();
      this.onEnterPc?.();
    });

    document.getElementById('btn-reset-challenges')?.addEventListener('click', () => {
      this.audio?.playClick();
      this.resetAll();
      this.excel?.resetFilesToDefault();
      this.excel?.showToast('Arquivos e desafios restaurados ao estado inicial.');
    });

    document.getElementById('btn-postit-hint')?.addEventListener('click', (e) => {
      e.stopPropagation();
      this.audio?.playClick();
      this.toggleHint();
    });

    document.getElementById('btn-postit-collapse')?.addEventListener('click', (e) => {
      e.stopPropagation();
      this.audio?.playClick();
      this.setPostitCollapsed(!this.dom.postit?.classList.contains('collapsed'));
    });

    document.getElementById('btn-postit-close')?.addEventListener('click', (e) => {
      e.stopPropagation();
      this.audio?.playClick();
      this.state.activeChallengeId = null;
      this.hintVisible = false;
      this.saveState();
      this.renderPostit();
    });

    this.bindPostitDrag();
  }

  toggleHint() {
    this.hintVisible = !this.hintVisible;
    if (this.hintVisible && this.dom.postit?.classList.contains('collapsed')) {
      this.setPostitCollapsed(false);
    }
    this.renderPostitHint();
  }

  renderPostitHint() {
    const box = this.dom.postitHintBox;
    if (!box) return;
    const ch = CHALLENGES_DEF.find((c) => c.id === this.state.activeChallengeId);
    if (!this.hintVisible || !ch) {
      box.classList.add('hidden');
      return;
    }
    const doneMap = this.state.completedSteps[ch.id] || {};
    const nextStep = ch.steps.find((s) => !doneMap[s.id]);
    box.textContent = nextStep
      ? `💡 Dica: ${nextStep.hint || nextStep.label}`
      : '🏆 Todas as etapas deste desafio já foram concluídas!';
    box.classList.remove('hidden');
  }

  setPostitCollapsed(collapsed) {
    if (!this.dom.postit || this.dom.postit.classList.contains('hidden')) return;
    this.dom.postit.classList.toggle('collapsed', Boolean(collapsed));
    const btn = document.getElementById('btn-postit-collapse');
    if (btn) btn.textContent = collapsed ? '▸' : '▾';
  }

  bindPostitDrag() {
    const postit = this.dom.postit;
    const header = postit?.querySelector('.postit-header');
    const stage = document.getElementById('excel-sheet-stage');
    if (!postit || !header || !stage) return;

    let pointerId = null;
    let startX = 0;
    let startY = 0;
    let origLeft = 0;
    let origTop = 0;
    let moved = false;

    header.addEventListener('pointerdown', (e) => {
      if (e.target.closest('button')) return;
      pointerId = e.pointerId;
      moved = false;
      header.setPointerCapture?.(e.pointerId);

      const pRect = postit.getBoundingClientRect();
      const sRect = stage.getBoundingClientRect();
      origLeft = pRect.left - sRect.left;
      origTop = pRect.top - sRect.top;
      startX = e.clientX;
      startY = e.clientY;
    });

    header.addEventListener('pointermove', (e) => {
      if (e.pointerId !== pointerId) return;
      const dx = e.clientX - startX;
      const dy = e.clientY - startY;
      if (!moved && Math.hypot(dx, dy) > 6) {
        moved = true;
        postit.classList.add('dragging');
      }
      if (!moved) return;

      const sRect = stage.getBoundingClientRect();
      const maxL = Math.max(4, sRect.width - postit.offsetWidth - 4);
      const maxT = Math.max(4, sRect.height - postit.offsetHeight - 4);
      const nextL = Math.max(4, Math.min(maxL, origLeft + dx));
      const nextT = Math.max(4, Math.min(maxT, origTop + dy));
      postit.style.left = `${Math.round(nextL)}px`;
      postit.style.top = `${Math.round(nextT)}px`;
      postit.style.right = 'auto';
    });

    const endDrag = (e) => {
      if (e.pointerId !== pointerId) return;
      pointerId = null;
      postit.classList.remove('dragging');
      if (!moved && postit.classList.contains('collapsed')) {
        this.audio?.playClick();
        this.setPostitCollapsed(false);
      }
    };
    header.addEventListener('pointerup', endDrag);
    header.addEventListener('pointercancel', endDrag);
  }

  openModal() {
    this.audio?.playPageFlip();
    this.renderModalCards();
    this.dom.modal?.classList.remove('hidden');
  }

  closeModal() {
    this.audio?.playClick();
    this.dom.modal?.classList.add('hidden');
  }

  activateChallenge(challengeId) {
    const ch = CHALLENGES_DEF.find((c) => c.id === challengeId);
    this.audio?.playClick();
    this.state.activeChallengeId = challengeId;
    this.hintVisible = false;
    this.saveState();
    this.closeModal();
    this.dom.postit?.classList.remove('collapsed');
    this.renderAll();

    if (ch?.openInDeskOS && this.onOpenDeskOS) {
      this.onOpenDeskOS(ch);
    } else {
      this.onEnterPc?.();
    }
  }

  /** Restaura apenas a(s) aba(s) ou pasta de trabalho e o checklist de um desafio específico sem afetar os demais */
  resetChallengeSheet(challengeId) {
    const ch = CHALLENGES_DEF.find((c) => c.id === challengeId);
    if (!ch) return;
    this.audio?.playClick();
    this.state.completedSteps[challengeId] = {};
    delete this.state.completedChallenges[challengeId];
    if (challengeId === 'desafio3') this.state.meta.c3SavedWithData = false;
    if (challengeId === 'desafio4') this.state.meta.c4SavedReady = false;
    if (challengeId === 'desafio8') this.state.meta.c8SavedReady = false;
    if (challengeId === 'desafio9') this.state.meta.c9SavedReady = false;
    if (challengeId === 'desafio15') {
      this.state.meta.c15PrintOk = false;
      this.state.meta.c15SavedReady = false;
    }
    this.saveState();

    if (this.excel) {
      if (ch.resetWorkbookName) {
        this.excel.resetWorkbookByName(ch.resetWorkbookName);
      } else if (Array.isArray(ch.resetSheetIds)) {
        this.excel.resetExercSheets(ch.resetSheetIds, { removeChartSheets: challengeId === 'desafio9' });
      }
    }
    this.renderAll();
    this.excel?.showToast(`Arquivo/aba do ${ch.title.split('—')[0].trim()} restaurado!`);
  }

  showAchievementToast(achievementId) {
    const ach = ACHIEVEMENTS_DEF.find((a) => a.id === achievementId);
    if (!ach || !this.dom.achToast) return;
    if (this.dom.achToastIcon) this.dom.achToastIcon.textContent = ach.icon;
    if (this.dom.achToastTitle) this.dom.achToastTitle.textContent = `Conquista Desbloqueada: ${ach.title}`;
    if (this.dom.achToastDesc) this.dom.achToastDesc.textContent = ach.desc;
    this.dom.achToast.classList.remove('hidden');
    clearTimeout(this.achToastTimer);
    this.achToastTimer = setTimeout(() => this.dom.achToast?.classList.add('hidden'), 4600);
  }

  notify(event, snapshot) {
    const { newlyCompletedSteps, newlyCompletedChallenges, newlyUnlockedAchievements } = evaluateChallengesProgress(
      this.state,
      event,
      snapshot
    );
    if (
      newlyCompletedSteps.length > 0 ||
      newlyCompletedChallenges.length > 0 ||
      newlyUnlockedAchievements.length > 0
    ) {
      this.saveState();
      this.renderAll();
      if (newlyUnlockedAchievements.length > 0) {
        this.audio?.playChallengeComplete();
        this.showAchievementToast(newlyUnlockedAchievements[0]);
        this.onAchievementsChanged?.(this.state.achievements);
      } else if (newlyCompletedChallenges.length > 0) {
        const ch = CHALLENGES_DEF.find((c) => c.id === newlyCompletedChallenges[0]);
        this.audio?.playChallengeComplete();
        this.excel?.showToast(`🏆 ${ch?.title || 'Desafio'} concluído com sucesso!`);
      } else {
        this.audio?.playStepDone();
      }
    }
  }

  resetAll() {
    this.state = {
      activeChallengeId: null,
      completedSteps: createEmptyCompletedMap(),
      completedChallenges: {},
      achievements: createEmptyAchievementsMap(),
      meta: {
        c3SavedWithData: false,
        c4SavedReady: false,
        c8SavedReady: false,
        c9SavedReady: false,
        c15PrintOk: false,
        c15SavedReady: false
      }
    };
    this.hintVisible = false;
    this.saveState();
    this.renderAll();
    this.onAchievementsChanged?.(this.state.achievements);
  }

  renderAll() {
    this.renderModalCards();
    this.renderPostit();
  }

  renderModalCards() {
    if (!this.dom.cards) return;
    this.dom.cards.innerHTML = '';

    // Faixa resumida de Conquistas / Marcos (dados prontos para a Estante 3D da V6)
    const achWrap = document.createElement('div');
    achWrap.className = 'achievements-strip';
    const unlockedCount = ACHIEVEMENTS_DEF.filter((a) => this.state.achievements?.[a.id]?.unlocked).length;
    achWrap.innerHTML = `
      <div class="ach-strip-head">
        <span>🏆 Conquistas (${unlockedCount}/${ACHIEVEMENTS_DEF.length})</span>
        <span class="ach-strip-sub">Troféus salvos para a Estante 3D</span>
      </div>
      <div class="ach-badges-row">
        ${ACHIEVEMENTS_DEF.map((a) => {
          const ok = Boolean(this.state.achievements?.[a.id]?.unlocked);
          return `<span class="ach-pill ${ok ? 'unlocked' : ''}" title="${a.desc}">${a.icon} ${a.title}</span>`;
        }).join('')}
      </div>
    `;
    this.dom.cards.appendChild(achWrap);

    for (const ch of CHALLENGES_DEF) {
      const doneMap = this.state.completedSteps[ch.id] || {};
      const doneCount = ch.steps.filter((s) => doneMap[s.id]).length;
      const isComplete = Boolean(this.state.completedChallenges[ch.id]);

      const card = document.createElement('div');
      card.className = `challenge-card ${isComplete ? 'completed' : ''} ${ch.openInDeskOS ? 'extra-challenge' : ''}`;
      card.innerHTML = `
        <div class="challenge-card-head">
          <span class="challenge-module">${ch.subtitle || ''}</span>
          <span class="challenge-badge">${isComplete ? '✓ Concluído' : `${doneCount}/${ch.steps.length} etapas`}</span>
        </div>
        <h3>${ch.title}</h3>
        <ul>
          ${ch.steps
            .map((s) => `<li class="${doneMap[s.id] ? 'done' : ''}">${doneMap[s.id] ? '✓' : '○'} ${s.label}</li>`)
            .join('')}
        </ul>
      `;

      const actions = document.createElement('div');
      actions.className = 'challenge-card-actions';

      const btn = document.createElement('button');
      btn.type = 'button';
      btn.className = 'excel-primary-btn';
      btn.setAttribute('data-start-challenge', ch.id);
      btn.textContent = isComplete
        ? 'Revisar no PC'
        : (ch.openInDeskOS ? 'Ativar no DeskOS' : 'Ativar e Ir ao PC');
      btn.addEventListener('click', () => this.activateChallenge(ch.id));
      actions.appendChild(btn);

      if ((Array.isArray(ch.resetSheetIds) && ch.resetSheetIds.length > 0) || ch.resetWorkbookName) {
        const resetBtn = document.createElement('button');
        resetBtn.type = 'button';
        resetBtn.className = 'excel-secondary-btn challenge-reset-sheet-btn';
        resetBtn.setAttribute('data-reset-sheet', ch.id);
        resetBtn.title = 'Restaurar apenas a aba/arquivo e o checklist deste desafio';
        resetBtn.textContent = '↺ Resetar Aba';
        resetBtn.addEventListener('click', () => this.resetChallengeSheet(ch.id));
        actions.appendChild(resetBtn);
      }

      card.appendChild(actions);
      this.dom.cards.appendChild(card);
    }
  }

  renderPostit() {
    if (!this.dom.postit) return;
    const ch = CHALLENGES_DEF.find((c) => c.id === this.state.activeChallengeId);
    const deskBanner = document.getElementById('deskos-challenge-pill');
    if (!ch) {
      this.dom.postit.classList.add('hidden');
      deskBanner?.classList.add('hidden');
      return;
    }

    const doneMap = this.state.completedSteps[ch.id] || {};
    const doneCount = ch.steps.filter((s) => doneMap[s.id]).length;
    const shortTitle = ch.title.split('—')[0].trim();
    this.dom.postitTitle.textContent = `${shortTitle} (${doneCount}/${ch.steps.length})`;
    this.dom.postitSteps.innerHTML = ch.steps
      .map(
        (s) => `
        <li class="postit-step ${doneMap[s.id] ? 'done' : ''}">
          <span>${doneMap[s.id] ? '✓' : '☐'}</span>
          <span>${s.label}</span>
        </li>
      `
      )
      .join('');
    this.dom.postit.classList.remove('hidden');
    this.renderPostitHint();

    // Mostra lembrete compacto no DeskOS quando um desafio está ativo
    if (deskBanner) {
      const nextStep = ch.steps.find((s) => !doneMap[s.id]);
      deskBanner.textContent = nextStep
        ? `📋 ${shortTitle} (${doneCount}/${ch.steps.length}): ${nextStep.label}`
        : `🏆 ${shortTitle} concluído!`;
      deskBanner.classList.remove('hidden');
    }
  }
}
