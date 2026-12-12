# Excel Cozy 3D — Quarto Interativo & Excel Desktop PT-BR

Jogo 3D interativo em primeira pessoa otimizado para **celular na horizontal (`landscape`)**, desenvolvido em HTML5, CSS3, JavaScript puro (ES Modules) e **Three.js**.

Explore um quarto aconchegante *Low-Poly Cozy* com ciclo Dia/Noite, tome um gole de café fumegante ao som de música lo-fi, consulte o **Caderno de Atalhos** e sente-se no computador para usar um **Excel Desktop PT-BR funcional** em modo livre ou resolvendo os **3 Exercícios de Fixação**.

## Recursos

- **Quarto 3D Low-Poly Cozy (`scene3d.js` + `controls3d.js`):** Movimentação em 1ª pessoa com joystick virtual multi-touch, arraste de câmera, ciclo **Dia/Noite**, xícara de café com fumaça animada e **pausa automática do WebGL** ao sentar no PC para manter 60fps e economizar bateria.
- **Excel Desktop PT-BR Funcional (`excel-app.js` + `formula-engine.js`):** Grade `A–Z × 1–50`, motor real de fórmulas em PT-BR com `;` (`SOMA`, `MÉDIA`, `MÁXIMO`, `MÍNIMO`, `SE`, `CONT.SE`), Faixa de Opções configurável (*Exibir somente as guias*), Backstage *Arquivo* com `Exerc_Basico_2016` e modelo `Lista de filmes`, seleção múltipla de linhas com `CTRL`, Altura da Linha exata, Zoom e persistência em `localStorage`.
- **Mouse Híbrido + Mini-Teclado PC Retrátil (`input-overlay.js`):** Toque direto, botão de Clique Direito, Trackpad Virtual alternável e mini-teclado QWERTY PT-BR com teclas `CTRL`, `SHIFT` e `ALT` sticky, acentos (`~`, `´`, `^`), `Ç` e atalhos reais — sem nunca abrir o teclado nativo do celular.
- **Caderno de Atalhos & 3 Exercícios de Fixação (`shortcuts-book.js` + `challenges.js`):** Consulta rápida em 6 categorias e checklist passo a passo automático.
- **Áudio Ambiente (`audio.js`):** Música `assets/audio/bgm.mp3` em loop com controle de volume, mudo e troca de faixa local + efeitos sonoros via Web Audio API.

## Como Executar Localmente

```bash
python3 -m http.server 8090
```

Abra `http://localhost:8090` no navegador (modo paisagem no celular).
