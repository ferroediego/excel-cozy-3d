# Excel Cozy 3D — Casa Interativa PBR, Estante de Troféus, DeskOS & Excel Desktop PT-BR

Jogo 3D interativo em primeira pessoa otimizado para **celular na horizontal (`landscape`)**, desenvolvido em HTML5, CSS3, JavaScript puro (ES Modules) e **Three.js** — 100% compatível com GitHub Pages e empacotamento offline (APK).

Explore um **Quarto Cozy** e uma **Sala de Estar + Cozinha Integrada** renderizados com materiais **PBR reais (`512×512` PNG offline: Albedo + Normal + Roughness)** e reflexos via `PMREMGenerator` sincronizados com o ciclo **Dia/Noite** e **Chuva na janela**. Acompanhe seu progresso na **Estante de Troféus 3D** com **Certificado personalizável na parede**, passe um café fresquinho na cozinha, controle a música na caixa de som da mesa e sente-se no computador para usar o **DeskOS** e um **Excel Desktop PT-BR completo** em modo livre ou resolvendo **15 Desafios Práticos (Módulos 1–5 + 6 Desafios Extras e Chefões)**.

## Recursos (V7 — Casa 100% Interativa, Inventário 3D & Impressora Funcional)

- **Sistema de Inventário 3D, Hotbar & Reorganização Livre (`inventory3d.js`):**
  - **Hotbar compacta de 5 slots** na base da tela + visualização em 1ª pessoa na mão + botão contextual **`✋ Pegar`** ao mirar em qualquer objeto portátil (8 itens da escrivaninha, 5 alimentos da geladeira e até 5 folhas impressas).
  - **Posicionamento livre com Prévia Fantasma & Rotação (`↻ 45°`):** transporte objetos entre o **Quarto** e a **Sala & Cozinha**, apoie em qualquer superfície plana (escrivaninha, mesinha da impressora, bancada da cozinha, mesa bistrô, mesa de centro, cama, prateleiras da geladeira aberta ou piso) com proteção anti-sobreposição e salvamento automático no `localStorage` (com botão **`↺ Resetar Posições dos Objetos`** no menu de Áudio).
- **Geladeira Funcional & 5 Alimentos 3D (`rooms/living-kitchen.js`):**
  - Porta articulada com abertura/fechamento animados, luz interna e 2 prateleiras de vidro abrigando **Sanduíche Natural**, **Maçã Vermelha**, **Suco de Laranja**, **Fatia de Bolo** e **Água Gelada** — todos pegáveis, posicionáveis em qualquer cômodo e consumíveis (com som e animação), reabastecidos automaticamente ao **dormir na cama** ou pelo botão interno da geladeira.
- **Impressora 3D Funcional & Folhas Físicas (`printer3d.js` + `excel-app.js`):**
  - Mesinha auxiliar + Impressora Multifuncional PBR ao lado da escrivaninha. Em **Excel → Arquivo → Imprimir**, o botão **`🖨️ Imprimir na Impressora 3D`** gera até **5 folhas físicas 3D** com miniatura real da planilha ou gráfico deslizando da bandeja — pegáveis, posicionáveis em qualquer mesa e legíveis em tela cheia (`#printed-sheet-modal`, com opção de descartar).
- **Playlist MP3 Persistente em IndexedDB (`audio.js`):**
  - Importe múltiplos arquivos `.mp3` / `.ogg` / `.wav` do dispositivo direto para o **IndexedDB** (permanecem salvos após recarregar ou reiniciar o APK), com controles **`⏮ Anterior` / `▶-⏸` / `⏭ Próxima`**, remoção individual e integração com a Caixa de Som 3D.
- **Dormir na Cama & Iluminação Noturna com Interruptores (`scene3d.js`):**
  - Interaja com a **Cama** para descansar com fade suave (*"💤 Descansando..."*), alternando **Dia ↔ Noite** e reabastecendo alimentos consumidos na geladeira.
  - **Luminárias de teto PBR + 5 interruptores estratégicos** (2 no Quarto, 1 na Sala e 2 na Cozinha) com iluminação escalada nos níveis **`🔋 Eco` / `⚡ Alto` / `✨ Ultra`** e contador opcional de FPS.
- **Salto Gráfico PBR 100% Offline (`textures-pbr.js` + `assets/textures/`):**
  - 15 mapas PNG estáticos `512×512` sem emenda (*Albedo + Normal + Roughness*) para **Madeira**, **Tecido Tramado**, **Reboco**, **Metal Escovado** e **Cerâmica Brilhante**, com `ACESFilmicToneMapping`, `PCFSoftShadowMap` e `PMREMGenerator` Dia/Noite.
- **Estante de Troféus 3D & Certificado Personalizável (`trophies3d.js`):**
  - Conectada em tempo real às 5 conquistas da campanha (`mod1_2`, `mod3`, `official_course`, `formula_master`, `excel_master`) com edição do nome no Certificado via `#pc-keyboard` (zero teclado nativo).
- **DeskOS — Sistema Operacional Simulado (`deskos.js`):**
  - Área de trabalho aconchegante com relógio/data ao vivo, barra de tarefas com menu **Iniciar** (*Excel*, *Meus Arquivos*, *Levantar do PC*) e **Explorador de Arquivos** (`Exercícios do Curso/`, `Desafios Extras/`, `Documentos/`).
- **Excel Desktop PT-BR Completo (`excel-app.js`, `formula-engine.js`, `virtual-dataset.js`, `charts.js`):**
  - **Motor de Fórmulas PT-BR (`;`):** `PROCV`, `SOMASE`, `MÉDIASE`, `SE` aninhado, `E`, `OU`, `SOMA`, `MÉDIA`, `MÁXIMO`, `MÍNIMO`, `CONT.SE`, `CONT.VALORES`, `CONT.NÚM`, `MAIOR`, `MENOR`, `ARRED`, `CONCATENAR` / `&`, `HOJE()`, referências entre abas, tabelas estruturadas e referência absoluta `$` com **`F4`** no AutoFill.
  - **Virtual Scrolling (`Fixa8` — `A1:F5117`),** Formatação Condicional, Congelar Painéis, Validação de Dados (Lista Suspensa), Classificação Multi-Nível, Filtros Numéricos, Mesclagem, AutoAjuste, Localizar/Substituir (`Ctrl+U`) e **Gráficos 100% Offline em SVG** (*Colunas Agrupadas*, *Linhas* e *Pizza*) com *Mover Gráfico* e *Visualizar Impressão* (*Retrato*/*Paisagem*).
- **Mouse Híbrido + Mini-Teclado PC Retrátil (`input-overlay.js`):** Toque direto, Clique Direito + Long-Press, Trackpad Virtual e mini-teclado QWERTY PT-BR compartilhado entre Excel, DeskOS e Certificado — sem nunca abrir o teclado nativo do celular.

## Como Executar Localmente

```bash
python3 -m http.server 8090
```

Abra `http://localhost:8090` no navegador (modo paisagem no celular).
