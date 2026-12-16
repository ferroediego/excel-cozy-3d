/**
 * shortcuts-book.js — Caderno de Atalhos do Excel PT-BR
 * Inclui todas as categorias essenciais + guia visual de navegação (guia de atalhos.jpg).
 */

const SHORTCUT_CATEGORIES = [
  {
    id: 'navegacao',
    label: 'Navegação',
    items: [
      { keys: 'CTRL + →', desc: 'Ir para a última coluna com dados' },
      { keys: 'CTRL + ←', desc: 'Ir para a primeira coluna da planilha' },
      { keys: 'CTRL + ↑', desc: 'Ir para a primeira linha com dados' },
      { keys: 'CTRL + ↓', desc: 'Ir para a última linha com dados' },
      { keys: 'CTRL + Home', desc: 'Ir para a primeira célula (A1)' },
      { keys: 'CTRL + End', desc: 'Ir para a última célula com conteúdo' },
      { keys: 'TAB', desc: 'Avançar uma coluna para a direita' },
      { keys: 'SHIFT + TAB', desc: 'Retroceder uma coluna para a esquerda' },
      { keys: 'ENTER', desc: 'Confirmar e avançar uma linha para baixo' },
      { keys: 'SHIFT + ENTER', desc: 'Confirmar e retroceder uma linha para cima' },
      { keys: 'Home', desc: 'Ir para o início da linha atual' },
      { keys: 'Page Up / Down', desc: 'Retroceder ou avançar uma tela' }
    ]
  },
  {
    id: 'selecao',
    label: 'Seleção',
    items: [
      { keys: 'CTRL + Clique', desc: 'Selecionar linhas, colunas ou células não adjacentes (ex.: 7, 9 e 11)' },
      { keys: 'SHIFT + Clique', desc: 'Selecionar intervalo contínuo de células ou colunas (ex.: B até G)' },
      { keys: 'SHIFT + Setas', desc: 'Expandir seleção de células sequenciais' },
      { keys: 'SHIFT + Espaço', desc: 'Selecionar a linha inteira' },
      { keys: 'CTRL + Espaço', desc: 'Selecionar a coluna inteira' },
      { keys: 'CTRL + T', desc: 'Selecionar toda a tabela / planilha' },
      { keys: 'Canto ◢', desc: 'Selecionar todas as linhas e colunas da planilha' }
    ]
  },
  {
    id: 'edicao',
    label: 'Edição',
    items: [
      { keys: 'F2', desc: 'Entrar no modo de edição da célula ativa' },
      { keys: 'ESC', desc: 'Cancelar edição atual sem alterar a célula' },
      { keys: 'ALT + ENTER', desc: 'Inserir quebra de linha dentro da mesma célula' },
      { keys: 'DEL', desc: 'Limpar conteúdo das células selecionadas' },
      { keys: 'CTRL + U', desc: 'Abrir Localizar e Substituir (PT-BR)' },
      { keys: 'CTRL + C', desc: 'Copiar célula ou seleção' },
      { keys: 'CTRL + X', desc: 'Recortar célula ou seleção' },
      { keys: 'CTRL + V', desc: 'Colar conteúdo na célula ativa' },
      { keys: 'CTRL + Z', desc: 'Desfazer a última ação' },
      { keys: 'CTRL + Y', desc: 'Refazer ação desfeita' }
    ]
  },
  {
    id: 'formatacao',
    label: 'Formatação',
    items: [
      { keys: 'CTRL + N', desc: 'Aplicar ou remover Negrito (PT-BR)' },
      { keys: 'CTRL + I', desc: 'Aplicar ou remover Itálico' },
      { keys: 'Formatar Tabela', desc: 'Criar tabela com estilos, filtros e guia Design da Tabela' },
      { keys: 'Form. Condicional', desc: 'Destacar células por regra (Maior que, Contém, Escala de Cor)' },
      { keys: 'Congelar Painéis', desc: 'Fixar Linha Superior ou Primeira Coluna ao rolar (guia Exibir)' },
      { keys: 'Validação de Dados', desc: 'Criar Lista Suspensa clicável na célula (guia Dados)' },
      { keys: 'Mesclar / Girar', desc: 'Mesclar células, Alinhar no Meio e Girar Texto Para Cima' },
      { keys: 'Formatar ▾', desc: 'Altura da Linha, Largura da Coluna e AutoAjuste' },
      { keys: 'R$ (Moeda)', desc: 'Formatar valor numérico como Reais (R$)' },
      { keys: 'Quebrar Texto', desc: 'Ajustar texto longo em várias linhas na célula' }
    ]
  },
  {
    id: 'formulas',
    label: 'Fórmulas',
    items: [
      { keys: '= (Igual)', desc: 'Sinal obrigatório no início de qualquer fórmula' },
      { keys: 'F4 / $ (Cifrão)', desc: 'Trava referência absoluta ($G$1) ao usar AutoFill' },
      { keys: '; (Ponto e vírgula)', desc: 'Separador oficial de argumentos em PT-BR' },
      { keys: ': (Dois pontos)', desc: 'Define intervalo contínuo (ex.: C2:C12)' },
      { keys: 'Aba!A2:D9', desc: 'Referencia células ou matrizes em outra aba (ex.: Produtos!$A$2:$D$9)' },
      { keys: '=PROCV(A2;Produtos!$A$2:$D$9;2;FALSO)', desc: 'Busca valor exato na 1ª coluna da tabela' },
      { keys: '=SOMASE(B2:B13;E2;C2:C13)', desc: 'Soma valores que atendem a um critério' },
      { keys: '=MÉDIASE(B2:B13;E2;C2:C13)', desc: 'Calcula média condicional por critério' },
      { keys: '=SE(C2>=10000;"Bateu";"Abaixo")', desc: 'Teste lógico (aceita E(), OU() e SE aninhado)' },
      { keys: '=SOMA(ResumoCidades)', desc: 'Soma intervalo ou nome de Tabela diretamente' },
      { keys: '=MÉDIA / MÁXIMO / MÍNIMO', desc: 'Estatísticas básicas de um intervalo' },
      { keys: '=CONT.SE / CONT.VALORES', desc: 'Conta por critério ou células preenchidas' },
      { keys: '=MAIOR / MENOR / ARRED / HOJE()', desc: 'Ranking numérico, arredondamento e data atual' }
    ]
  },
  {
    id: 'arquivo',
    label: 'Arquivo',
    items: [
      { keys: 'DeskOS · Meus Arquivos', desc: 'Navegar em Exercícios do Curso, Desafios Extras e Documentos' },
      { keys: 'Botão ▬ DeskOS', desc: 'Minimizar o Excel e voltar para a Área de Trabalho do PC' },
      { keys: 'CTRL + B', desc: 'Salvar pasta de trabalho (atalho PT-BR)' },
      { keys: 'CTRL + P', desc: 'Visualizar Impressão (Retrato ou Paisagem)' },
      { keys: 'Dados → Classificar', desc: 'Ordenar em múltiplos níveis (+ Adicionar Nível)' },
      { keys: 'Inserir → Gráficos', desc: 'Colunas Agrupadas, Linhas e Pizza 100% offline' },
      { keys: 'Botão Disquete', desc: 'Salvar rapidamente pela Barra de Acesso Rápido' },
      { keys: 'Arquivo → Abrir', desc: 'Abrir pasta de trabalho salva' },
      { keys: 'Arquivo → Novo', desc: 'Criar pasta em branco ou pesquisar modelos (Lista de filmes)' },
      { keys: 'Arquivo → Salvar Como', desc: 'Salvar cópia com novo nome em Documentos' },
      { keys: 'Arquivo → Imprimir', desc: 'Abrir prévia de impressão da planilha ou gráfico' },
      { keys: 'Arquivo → Fechar', desc: 'Fechar a pasta de trabalho ativa' },
      { keys: 'CTRL + F1', desc: 'Alternar Faixa de Opções (somente guias / completa)' }
    ]
  }
];

export class ShortcutsBook {
  constructor(audio) {
    this.audio = audio;
    this.activeCategory = 'navegacao';
    this.modal = document.getElementById('shortcuts-modal');
    this.tabsEl = document.getElementById('shortcuts-tabs');
    this.listEl = document.getElementById('shortcuts-list');

    this.bindEvents();
    this.render();
  }

  bindEvents() {
    document.getElementById('btn-hud-book')?.addEventListener('click', () => this.open());
    document.getElementById('btn-pc-book')?.addEventListener('click', () => this.open());

    document.querySelectorAll('[data-close-overlay="shortcuts-modal"]').forEach((el) => {
      el.addEventListener('click', () => this.close());
    });
  }

  open() {
    this.audio?.playPageFlip();
    this.render();
    this.modal?.classList.remove('hidden');
  }

  close() {
    this.audio?.playClick();
    this.modal?.classList.add('hidden');
  }

  isOpen() {
    return Boolean(this.modal && !this.modal.classList.contains('hidden'));
  }

  render() {
    if (!this.tabsEl || !this.listEl) return;

    this.tabsEl.innerHTML = '';
    for (const cat of SHORTCUT_CATEGORIES) {
      const btn = document.createElement('button');
      btn.type = 'button';
      btn.className = `nb-tab ${cat.id === this.activeCategory ? 'active' : ''}`;
      btn.textContent = cat.label;
      btn.setAttribute('role', 'tab');
      btn.setAttribute('aria-selected', String(cat.id === this.activeCategory));
      btn.addEventListener('click', () => {
        this.audio?.playPageFlip();
        this.activeCategory = cat.id;
        this.render();
      });
      this.tabsEl.appendChild(btn);
    }

    const current = SHORTCUT_CATEGORIES.find((c) => c.id === this.activeCategory) || SHORTCUT_CATEGORIES[0];
    this.listEl.innerHTML = current.items
      .map(
        (item) => `
        <div class="shortcut-row">
          <span class="shortcut-keys">${item.keys}</span>
          <span class="shortcut-desc">${item.desc}</span>
        </div>
      `
      )
      .join('');
  }
}
