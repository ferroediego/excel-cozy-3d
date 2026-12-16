# Excel Cozy 3D — Quarto Interativo, DeskOS & Excel Desktop PT-BR

Jogo 3D interativo em primeira pessoa otimizado para **celular na horizontal (`landscape`)**, desenvolvido em HTML5, CSS3, JavaScript puro (ES Modules) e **Three.js** — 100% compatível com GitHub Pages e empacotamento offline (APK).

Explore um quarto aconchegante *Low-Poly Cozy* com ciclo **Dia/Noite**, **clima de chuva na janela**, luz volumétrica com partículas de poeira, **Relógio Pomodoro 3D**, monitor que espelha o **DeskOS** ou sua planilha/gráfico ao vivo e café fumegante ao som de música lo-fi + chuva. Sente-se no computador para usar o **DeskOS** e um **Excel Desktop PT-BR completo** em modo livre ou resolvendo **15 Desafios Práticos (Módulos 1–5 + 6 Desafios Extras e Chefões)**.

## Recursos (V5)

- **Quarto 3D Low-Poly Cozy (`scene3d.js` + `controls3d.js`):** Texturas procedurais (carvalho, tapete geométrico, 4 céus atmosféricos), sombras nítidas, feixe de luz volumétrico com poeira, **Chuva animada na janela (Limpo ↔ Chuva)**, objetos interativos (**Abajur**, **Janela**, **Relógio Pomodoro 3D**, **Xícara de Café**, **Caderno**, **Bloquinho** e **Computador**), **Monitor 3D ao vivo** espelhando o **DeskOS** ou sua planilha/gráfico, **Modo Eco** e pausa absoluta do WebGL ao entrar no PC.
- **DeskOS — Sistema Operacional Simulado (`deskos.js`):**
  - Área de trabalho aconchegante com relógio/data ao vivo, barra de tarefas com menu **Iniciar** (*Excel*, *Meus Arquivos*, *Levantar do PC*) e apenas 2 ícones principais (**Excel** e **Meus Arquivos**).
  - **Explorador de Arquivos ("Meus Arquivos"):** pastas simuladas `Exercícios do Curso/`, `Desafios Extras/` e `Documentos/`, com abertura direta no Excel, criação de novas planilhas em branco e renomeação/exclusão de arquivos do usuário 100% pelo mini-teclado customizado (zero teclado nativo).
  - Botão **`▬ DeskOS`** na barra do Excel para minimizar e voltar ao sistema a qualquer momento.
- **Excel Desktop PT-BR Completo (`excel-app.js`, `formula-engine.js`, `virtual-dataset.js`, `charts.js`):**
  - **Motor de Fórmulas Intermediário PT-BR:** coordenadas até `Z10000`, separador `;`, referências entre abas (`Produtos!$A$2:$D$9`), referências estruturadas de tabela, referência absoluta (`$`) com alternância **`F4`** no AutoFill e funções **`PROCV`** (exato `FALSO`/`0` e aproximado `VERDADEIRO`/`1`), **`SOMASE`**, **`MÉDIASE`**, **`SE`** aninhado, **`E`**, **`OU`**, **`SOMA`**, **`MÉDIA`**, **`MÁXIMO`**, **`MÍNIMO`**, **`CONT.SE`**, **`CONT.VALORES`**, **`CONT.NÚM`**, **`MAIOR`**, **`MENOR`**, **`ARRED`**, **`CONCATENAR`** / `&` e **`HOJE()`**.
  - **Virtual Scrolling de Alta Performance (`Fixa8` — `A1:F5117`):** 5.117 linhas determinísticas mantendo apenas ~26 linhas no DOM e < 3 KB no `localStorage`.
  - **Formatação Condicional (`Página Inicial → 🎨 Form. Condicional`):** *É Maior do que*, *É Menor do que*, *Texto que Contém* e *Escala de Cor* com presets Verde, Vermelho e Amarelo.
  - **Congelar Painéis (`Exibir → ❄️ Congelar Painéis ▾`):** `position: sticky` real para *Linha Superior*, *Primeira Coluna* ou ambos.
  - **Validação de Dados (`Dados → ✓ Validação de Dados`):** criação de **Lista Suspensa** separada por `;` com setinha clicável diretamente na célula.
  - **Tabelas, Classificação Multi-Nível & Filtro Numérico:** estilos *Clara 1*, *Clara 2 (Azul)*, *Clara 5* e *Clara 17*, **Classificar** com `+ Adicionar Nível` (preservando fórmulas via `shiftFormula`) e **Filtros de Número** em PT-BR (`> 8.500.200,93`).
  - **Gráficos Interativos 100% Offline em SVG (`charts.js`):** **Colunas Agrupadas**, **Linhas** e **Pizza** (com percentuais e legenda), todos compatíveis com *Selecionar Dados*, *Mover Gráfico* para nova planilha e **Visualizar Impressão** (*Retrato* / *Paisagem*, `Ctrl+P`).
  - **Mesclagem, Alinhamento, AutoAjuste, Localizar/Substituir (`Ctrl+U`) & AutoFill** com migração automática segura no `localStorage`.
- **Mouse Híbrido + Mini-Teclado PC Retrátil (`input-overlay.js`):** Toque direto, Clique Direito + Long-Press, Trackpad Virtual e mini-teclado QWERTY PT-BR compartilhado entre Excel e DeskOS, com **faixa de símbolos de fórmula (`F4 $ " < > ! & % [ ]`)**, **Autocomplete PT-BR + Tabelas**, teclas `CTRL`, `SHIFT`, `ALT` sticky e acentos — sem nunca abrir o teclado nativo do celular.
- **15 Desafios + Conquistas V6-Ready (`challenges.js` + `shortcuts-book.js`):** Módulos 1–5 (Desafios 1–9) + Bloco A Fórmulas (Desafios 10–12) + Bloco B Chefões (Desafios 13–15), com botão `↺ Resetar Aba`, `💡 Dica` por etapa e **5 Conquistas** salvas no `localStorage` prontas para a estante de troféus 3D da V6.

## Como Executar Localmente

```bash
python3 -m http.server 8090
```

Abra `http://localhost:8090` no navegador (modo paisagem no celular).
