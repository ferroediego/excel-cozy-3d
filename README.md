# Excel Cozy 3D — Quarto Interativo & Excel Desktop PT-BR

Jogo 3D interativo em primeira pessoa otimizado para **celular na horizontal (`landscape`)**, desenvolvido em HTML5, CSS3, JavaScript puro (ES Modules) e **Three.js**.

Explore um quarto aconchegante *Low-Poly Cozy* com ciclo **Dia/Noite**, **clima de chuva na janela**, luz volumétrica com partículas de poeira, **Relógio Pomodoro 3D**, monitor que espelha sua planilha ao vivo e café fumegante ao som de música lo-fi + som de chuva. Consulte o **Caderno de Atalhos** e sente-se no computador com transição suave de câmera para usar um **Excel Desktop PT-BR funcional** em modo livre ou resolvendo os **7 Exercícios de Fixação (Módulos 1 a 4)**.

## Recursos (V3)

- **Quarto 3D Low-Poly Cozy (`scene3d.js` + `controls3d.js`):** Texturas procedurais (assoalho em carvalho, tapete geométrico, 4 céus atmosféricos), sombras nítidas, feixe de luz volumétrico com partículas flutuantes, **Chuva animada na janela (Limpo ↔ Chuva)**, objetos interativos clicáveis (**Abajur**, **Janela**, **Relógio Pomodoro 3D 25:00/05:00**, **Xícara de Café**, **Caderno**, **Bloquinho** e **Computador**), **Monitor 3D ao vivo** espelhando sua planilha real, transição suave de câmera ao sentar/levantar, **Modo Eco** e pausa automática do WebGL ao entrar no PC.
- **Excel Desktop PT-BR Funcional (`excel-app.js` + `formula-engine.js`):**
  - Grade `A–Z × 1–50`, motor real de fórmulas PT-BR com `;` (`SOMA`, `MÉDIA`, `MÁXIMO`, `MÍNIMO`, `SE`, `CONT.SE`, `CONT.NÚM`) suportando tanto intervalos clássicos (`B2:M17`) quanto **referências estruturadas de tabela** (`=SOMA(ResumoCidades)`, `ResumoCidades[Jan]:ResumoCidades[Dez]`).
  - **Formatar como Tabela & Guia Contextual `Design da Tabela`:** estilos *Clara 1*, *Clara 5* e *Clara 17*, campo **Nome da Tabela** editável + `ENTER`, **Filtros clicáveis** nos cabeçalhos e **Converter em Intervalo**.
  - **Alinhamento, Mesclagem & Cores:** **Mesclar Células**, **Mesclar e Centralizar** (horizontal e vertical), **Girar Texto Para Cima** (`-90deg`), **Alinhar no Meio**, seleção múltipla com `CTRL` e paleta nomeada (*Azul, Ênfase 1, Mais Claro 80%*, *Azul Claro*, etc.).
  - **Tamanho da Célula & Localizar/Substituir:** menu suspenso **Formatar ▾** (*Altura da Linha*, *Largura da Coluna*, *AutoAjuste*), seleção de múltiplas colunas (`SHIFT`/`CTRL`), modal **Localizar e Substituir (`Ctrl+U`)** com formatação de preenchimento e **AutoFill** alternável na alça tátil.
  - Migração automática e segura no `localStorage` preservando abas/progresso anteriores.
- **Mouse Híbrido + Mini-Teclado PC Retrátil (`input-overlay.js`):** Toque direto, Clique Direito + Long-Press (`450ms`), Trackpad Virtual e mini-teclado QWERTY PT-BR com **Autocomplete de Fórmulas PT-BR + Nomes de Tabelas**, teclas `CTRL`, `SHIFT` e `ALT` sticky, acentos (`~`, `´`, `^`), `Ç` e atalhos reais — sem nunca abrir o teclado nativo do celular.
- **Bloquinho Modular (Desafios 1–7, extensível para 8+) & Caderno (`challenges.js` + `shortcuts-book.js`):** 7 Exercícios de Fixação dos Módulos 1–4 com scroll suave, botão **`↺ Resetar Aba`** por desafio, Post-it Inteligente arrastável com botão **`💡 Dica`** por etapa e Caderno de Atalhos em 6 categorias.
- **Áudio Ambiente, Chuva & Háptica (`audio.js`):** Música `assets/audio/bgm.mp3` em loop + **som de chuva sintetizado via Web Audio API**, troca de faixa local, efeitos sonoros e feedback tátil (`navigator.vibrate`).

## Como Executar Localmente

```bash
python3 -m http.server 8090
```

Abra `http://localhost:8090` no navegador (modo paisagem no celular).
