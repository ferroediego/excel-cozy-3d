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

/** Migra um Exerc_Basico_2016 salvo na V1/V2/V3 injetando apenas as abas novas (Fixa4..Fixa9) sem perder dados */
export function migrateExercBasicoWorkbook(wb) {
  if (!wb || !Array.isArray(wb.sheets)) return createExercBasicoWorkbook();
  const existingIds = new Set(wb.sheets.map((s) => s.id));
  const existingNames = new Set(wb.sheets.map((s) => normalizeName(s.name)));

  // Garante campos V3/V4 em todas as abas existentes
  for (const sh of wb.sheets) {
    if (!sh.merges) sh.merges = [];
    if (!sh.tables) sh.tables = [];
    if (!sh.colWidthUnits) sh.colWidthUnits = {};
    if (!sh.autoFittedCols) sh.autoFittedCols = [];
    if (!sh.charts) sh.charts = [];
    if (!sh.sortSpec) sh.sortSpec = [];
    if (!sh.orientation) sh.orientation = 'portrait';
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

  // Verifica desafios recém-completados (totalmente genérico para N desafios!)
  for (const ch of CHALLENGES_DEF) {
    const map = progressState.completedSteps[ch.id] || {};
    const allDone = ch.steps.every((s) => Boolean(map[s.id]));
    if (allDone && !progressState.completedChallenges[ch.id]) {
      progressState.completedChallenges[ch.id] = true;
      newlyCompletedChallenges.push(ch.id);
    }
  }

  return { newlyCompletedSteps, newlyCompletedChallenges };
}

function createEmptyCompletedMap() {
  const map = {};
  for (const ch of CHALLENGES_DEF) map[ch.id] = {};
  return map;
}

export class ChallengesManager {
  constructor(audio, { onEnterPc } = {}) {
    this.audio = audio;
    this.onEnterPc = onEnterPc;
    this.excel = null;
    this.state = this.loadState();

    this.dom = {
      modal: document.getElementById('challenges-modal'),
      cards: document.getElementById('challenges-cards'),
      postit: document.getElementById('challenge-postit'),
      postitTitle: document.getElementById('postit-title'),
      postitSteps: document.getElementById('postit-steps'),
      postitHintBox: document.getElementById('postit-hint-box')
    };

    this.hintVisible = false;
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
      meta: { c3SavedWithData: false, c4SavedReady: false, c8SavedReady: false, c9SavedReady: false }
    };
    try {
      const raw = localStorage.getItem(CHALLENGES_STORAGE_KEY);
      if (!raw) return defaults;
      const parsed = JSON.parse(raw);
      return {
        ...defaults,
        ...parsed,
        completedSteps: { ...defaults.completedSteps, ...(parsed.completedSteps || {}) },
        completedChallenges: { ...(parsed.completedChallenges || {}) },
        meta: { ...defaults.meta, ...(parsed.meta || {}) }
      };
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
    this.audio?.playClick();
    this.state.activeChallengeId = challengeId;
    this.hintVisible = false;
    this.saveState();
    this.closeModal();
    this.dom.postit?.classList.remove('collapsed');
    this.renderAll();
    this.onEnterPc?.();
  }

  /** Restaura apenas a(s) aba(s) e o checklist de um desafio específico sem afetar os demais */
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
    this.saveState();

    if (this.excel && Array.isArray(ch.resetSheetIds)) {
      this.excel.resetExercSheets(ch.resetSheetIds, { removeChartSheets: challengeId === 'desafio9' });
    }
    this.renderAll();
    this.excel?.showToast(`Aba(s) do ${ch.title.split('—')[0].trim()} restaurada(s)!`);
  }

  notify(event, snapshot) {
    const { newlyCompletedSteps, newlyCompletedChallenges } = evaluateChallengesProgress(
      this.state,
      event,
      snapshot
    );
    if (newlyCompletedSteps.length > 0 || newlyCompletedChallenges.length > 0) {
      this.saveState();
      this.renderAll();
      if (newlyCompletedChallenges.length > 0) {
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
      meta: { c3SavedWithData: false, c4SavedReady: false, c8SavedReady: false, c9SavedReady: false }
    };
    this.hintVisible = false;
    this.saveState();
    this.renderAll();
  }

  renderAll() {
    this.renderModalCards();
    this.renderPostit();
  }

  renderModalCards() {
    if (!this.dom.cards) return;
    this.dom.cards.innerHTML = '';

    for (const ch of CHALLENGES_DEF) {
      const doneMap = this.state.completedSteps[ch.id] || {};
      const doneCount = ch.steps.filter((s) => doneMap[s.id]).length;
      const isComplete = Boolean(this.state.completedChallenges[ch.id]);

      const card = document.createElement('div');
      card.className = `challenge-card ${isComplete ? 'completed' : ''}`;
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
      btn.textContent = isComplete ? 'Revisar no PC' : 'Ativar e Ir ao PC';
      btn.addEventListener('click', () => this.activateChallenge(ch.id));
      actions.appendChild(btn);

      if (Array.isArray(ch.resetSheetIds) && ch.resetSheetIds.length > 0) {
        const resetBtn = document.createElement('button');
        resetBtn.type = 'button';
        resetBtn.className = 'excel-secondary-btn challenge-reset-sheet-btn';
        resetBtn.setAttribute('data-reset-sheet', ch.id);
        resetBtn.title = 'Restaurar apenas a aba e o checklist deste desafio';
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
    if (!ch) {
      this.dom.postit.classList.add('hidden');
      return;
    }

    const doneMap = this.state.completedSteps[ch.id] || {};
    const doneCount = ch.steps.filter((s) => doneMap[s.id]).length;
    this.dom.postitTitle.textContent = `${ch.title.split('—')[0].trim()} (${doneCount}/${ch.steps.length})`;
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
  }
}
