# Excel Cozy 3D — Quarto Interativo & Excel Desktop PT-BR

Jogo 3D interativo em primeira pessoa otimizado para **celular na horizontal (`landscape`)**, desenvolvido em HTML5, CSS3, JavaScript puro (ES Modules) e **Three.js** — 100% compatível com GitHub Pages e empacotamento offline (APK).

Explore um quarto aconchegante *Low-Poly Cozy* com ciclo **Dia/Noite**, **clima de chuva na janela**, luz volumétrica com partículas de poeira, **Relógio Pomodoro 3D**, monitor que espelha sua planilha ou gráfico ao vivo e café fumegante ao som de música lo-fi + som de chuva. Consulte o **Caderno de Atalhos** e sente-se no computador com transição suave de câmera para usar um **Excel Desktop PT-BR funcional** em modo livre ou resolvendo os **9 Exercícios de Fixação (Módulos 1 a 5)**.

## Recursos (V4)

- **Quarto 3D Low-Poly Cozy (`scene3d.js` + `controls3d.js`):** Texturas procedurais (assoalho em carvalho, tapete geométrico, 4 céus atmosféricos), sombras nítidas, feixe de luz volumétrico com partículas flutuantes, **Chuva animada na janela (Limpo ↔ Chuva)**, objetos interativos clicáveis (**Abajur**, **Janela**, **Relógio Pomodoro 3D 25:00/05:00**, **Xícara de Café**, **Caderno**, **Bloquinho** e **Computador**), **Monitor 3D ao vivo** espelhando sua planilha ou gráfico real, transição suave de câmera ao sentar/levantar, **Modo Eco** e pausa automática do WebGL ao entrar no PC.
- **Excel Desktop PT-BR Funcional (`excel-app.js`, `formula-engine.js`, `virtual-dataset.js`, `charts.js`):**
  - **Virtual Scrolling de Alta Performance (`Fixa8` — `A1:F5117`):** grade virtualizada para 5.117 linhas determinísticas mantendo apenas ~26 linhas no DOM e < 3 KB no `localStorage`, rodando a 60fps no celular.
  - **Motor Real de Fórmulas PT-BR:** coordenadas até `Z10000`, ponto e vírgula (`;`), funções `SOMA`, `MÉDIA`, `MÁXIMO`, `MÍNIMO`, `SE`, `CONT.SE`, `CONT.NÚM` e **referências estruturadas de tabela** (`=SOMA(ResumoCidades)`, `ResumoCidades[Jan]:ResumoCidades[Dez]`).
  - **Formatar como Tabela & Guia Contextual `Design da Tabela`:** estilos *Clara 1*, *Clara 2 (Azul)*, *Clara 5* e *Clara 17*, campo **Nome da Tabela** editável + `ENTER`, **Filtros de Texto e Filtros de Número** (*É Maior do que...*, *É Menor do que...*, *Igual a...* aceitando formato PT-BR como `8.500.200,93`) e **Converter em Intervalo**.
  - **Classificação em Múltiplos Níveis (`Página Inicial` / `Dados → Classificar`):** modal customizado com `+ Adicionar Nível` (ex.: `Vendedor` A→Z + `Valor` Maior→Menor) usando `Intl.Collator('pt-BR')`.
  - **Gráficos Interativos 100% Offline (`charts.js` + Guia Contextual `Design do Gráfico`):** gráficos de **Colunas Agrupadas** em SVG nativo (sem CDN externa), agregação automática `Valor × UF`, **Selecionar Dados** e **Mover Gráfico** para **Nova planilha** dedicada (`Gráfico1`).
  - **Layout da Página & Visualizar Impressão (`Ctrl+P` / `Arquivo → Imprimir`):** controle funcional de **Orientação** (*Retrato* / *Paisagem*) e prévia fiel de impressão para planilhas e gráficos.
  - **Alinhamento, Mesclagem, Tamanho da Célula & Localizar/Substituir:** **Mesclar Células**, **Mesclar e Centralizar**, **Girar Texto Para Cima** (`-90deg`), **Alinhar no Meio**, **Formatar ▾** (*Altura da Linha*, *Largura da Coluna*, *AutoAjuste*), **Localizar e Substituir (`Ctrl+U`)** com cor de preenchimento e **AutoFill** alternável na alça tátil.
  - Migração automática e segura no `localStorage` preservando abas/progresso anteriores.
- **Mouse Híbrido + Mini-Teclado PC Retrátil (`input-overlay.js`):** Toque direto, Clique Direito + Long-Press (`450ms`), Trackpad Virtual e mini-teclado QWERTY PT-BR com **Autocomplete de Fórmulas PT-BR + Nomes de Tabelas**, teclas `CTRL`, `SHIFT` e `ALT` sticky, tecla dedicada `_`, acentos (`~`, `´`, `^`), `Ç` e atalhos reais — sem nunca abrir o teclado nativo do celular.
- **Bloquinho Modular (Desafios 1–9, extensível para V5+) & Caderno (`challenges.js` + `shortcuts-book.js`):** 9 Exercícios de Fixação dos Módulos 1–5 com scroll suave, botão **`↺ Resetar Aba`** por desafio, Post-it Inteligente arrastável com botão **`💡 Dica`** por etapa e Caderno de Atalhos em 6 categorias.
- **Áudio Ambiente, Chuva & Háptica (`audio.js`):** Música `assets/audio/bgm.mp3` em loop + **som de chuva sintetizado via Web Audio API**, troca de faixa local, efeitos sonoros e feedback tátil (`navigator.vibrate`).

## Como Executar Localmente

```bash
python3 -m http.server 8090
```

Abra `http://localhost:8090` no navegador (modo paisagem no celular).
