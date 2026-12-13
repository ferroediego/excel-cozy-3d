# Excel Cozy 3D — Quarto Interativo & Excel Desktop PT-BR

Jogo 3D interativo em primeira pessoa otimizado para **celular na horizontal (`landscape`)**, desenvolvido em HTML5, CSS3, JavaScript puro (ES Modules) e **Three.js**.

Explore um quarto aconchegante *Low-Poly Cozy* com ciclo **Dia/Noite**, **clima de chuva na janela**, luz volumétrica com partículas de poeira, **Relógio Pomodoro 3D**, monitor que espelha sua planilha ao vivo e café fumegante ao som de música lo-fi + som de chuva. Consulte o **Caderno de Atalhos** e sente-se no computador com transição suave de câmera para usar um **Excel Desktop PT-BR funcional** em modo livre ou resolvendo os **3 Exercícios de Fixação**.

## Recursos (V2)

- **Quarto 3D Low-Poly Cozy (`scene3d.js` + `controls3d.js`):** Texturas procedurais (assoalho em carvalho, tapete geométrico, 4 céus atmosféricos), sombras nítidas, feixe de luz volumétrico com partículas flutuantes, **Chuva animada na janela (Limpo ↔ Chuva)**, objetos interativos clicáveis (**Abajur**, **Janela**, **Relógio Pomodoro 3D 25:00/05:00**, **Xícara de Café**, **Caderno**, **Bloquinho** e **Computador**), **Monitor 3D ao vivo** espelhando sua planilha real, transição suave de câmera ao sentar/levantar, **Modo Eco** (persistido no `localStorage`) e pausa automática do WebGL ao entrar no PC.
- **Excel Desktop PT-BR Funcional (`excel-app.js` + `formula-engine.js`):** Grade `A–Z × 1–50`, motor real de fórmulas em PT-BR com `;` (`SOMA`, `MÉDIA`, `MÁXIMO`, `MÍNIMO`, `SE`, `CONT.SE`, `CONT.NÚM`), seleção de intervalo por **alça tátil arrastável (`A1:C5`)** ou `SHIFT+Clique` com **Média · Cont · Soma** ao vivo na Barra de Status, **Long-Press (~450ms)** para menu de contexto, Faixa de Opções configurável (*Exibir somente as guias*), Backstage *Arquivo* com `Exerc_Basico_2016` e modelo `Lista de filmes`, seleção múltipla de linhas com `CTRL`, Altura da Linha exata, Zoom e persistência em `localStorage`.
- **Mouse Híbrido + Mini-Teclado PC Retrátil (`input-overlay.js`):** Toque direto, botão de Clique Direito + Long-Press, Trackpad Virtual alternável e mini-teclado QWERTY PT-BR com **barra de Autocomplete de Fórmulas PT-BR** (ao digitar `=`), teclas `CTRL`, `SHIFT` e `ALT` sticky, acentos (`~`, `´`, `^`), `Ç` e atalhos reais — sem nunca abrir o teclado nativo do celular.
- **Post-it Inteligente, Caderno de Atalhos & 3 Exercícios (`challenges.js` + `shortcuts-book.js`):** Post-it arrastável que se recolhe automaticamente em pílula compacta quando o teclado ou trackpad abre, consulta rápida em 6 categorias e checklist passo a passo automático.
- **Áudio Ambiente, Chuva & Háptica (`audio.js`):** Música `assets/audio/bgm.mp3` em loop + **som de chuva sintetizado via Web Audio API** (com volume e toggle independentes), troca de faixa local, efeitos sonoros e feedback tátil (`navigator.vibrate`).

## Como Executar Localmente

```bash
python3 -m http.server 8090
```

Abra `http://localhost:8090` no navegador (modo paisagem no celular).
