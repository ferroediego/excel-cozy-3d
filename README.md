# Excel Cozy 3D — Casa Interativa PBR, Estante de Troféus, DeskOS & Excel Desktop PT-BR

Jogo 3D interativo em primeira pessoa otimizado para **celular na horizontal (`landscape`)**, desenvolvido em HTML5, CSS3, JavaScript puro (ES Modules) e **Three.js** — 100% compatível com GitHub Pages e empacotamento offline (APK).

Explore um **Quarto Cozy** e uma **Sala de Estar + Cozinha Integrada** renderizados com materiais **PBR reais (`512×512` PNG offline: Albedo + Normal + Roughness)** e reflexos via `PMREMGenerator` sincronizados com o ciclo **Dia/Noite** e **Chuva na janela**. Acompanhe seu progresso na **Estante de Troféus 3D** com **Certificado personalizável na parede**, passe um café fresquinho na cozinha, controle a música na caixa de som da mesa e sente-se no computador para usar o **DeskOS** e um **Excel Desktop PT-BR completo** em modo livre ou resolvendo **15 Desafios Práticos (Módulos 1–5 + 6 Desafios Extras e Chefões)**.

## Recursos (V6 — Versão Definitiva)

- **Salto Gráfico PBR 100% Offline (`textures-pbr.js` + `assets/textures/`):**
  - 15 mapas PNG estáticos `512×512` sem emenda (*Albedo + Normal + Roughness*) para **Madeira**, **Tecido Tramado**, **Reboco**, **Metal Escovado** e **Cerâmica Brilhante** (zero custo de geração no boot, 100% offline no APK e GitHub Pages).
  - `ACESFilmicToneMapping` + `SRGBColorSpace` + `PCFSoftShadowMap` + **`PMREMGenerator`** gerando reflexos reais Dia/Noite no monitor, cerâmica, metais, vidro da janela e troféus.
  - **Seletor de Qualidade Gráfica em 3 Níveis no HUD:** `🔋 Eco` (`pixelRatio 1.0`, sombras `512px`), `⚡ Alto` (padrão, `pixelRatio <= 1.5`, sombras `1024px`) e `✨ Ultra` (`pixelRatio <= 2.0`, sombras `2048px`, feixe volumétrico e partículas extras), além de **contador opcional de FPS** (`#fps-badge`).
- **Estante de Troféus 3D & Certificado Personalizável (`trophies3d.js`):**
  - Conectada em tempo real às 5 conquistas da campanha (`mod1_2`, `mod3`, `official_course`, `formula_master`, `excel_master`): exibe silhuetas translúcidas quando bloqueadas e materializa troféus PBR brilhantes (Bronze, Prata, Cristal Esmeralda e Ouro Supremo) + **Quadro de Certificado Emoldurado na parede** quando desbloqueados.
  - **Modal Galeria de Conquistas & Certificado em Tela Cheia:** mostra barra de progresso `X/15`, grade dos 5 troféus e visualização do Certificado com **edição do nome do aluno via mini-teclado virtual `#pc-keyboard`** (zero teclado nativo), persistido no `localStorage` e refletido ao vivo no quadro 3D.
- **Quarto Vivo (`scene3d.js` + `controls3d.js`):**
  - **Caixa de Som Bluetooth clicável na mesa** (liga/pausa a música lo-fi com LED verde/âmbar), **Relógio de Parede 3D funcional** sincronizado com a hora real do dispositivo, **Gabinete PC** com vidro lateral, LED e ventoinha giratória, suporte com fone de ouvido, livros empilhados, pôsteres `512×640` nítidos, **Abajur**, **Janela**, **Timer Pomodoro 3D**, **Xícara de Café**, **Caderno**, **Bloquinho** e **Monitor 3D ao vivo** (pausa total do WebGL ao entrar no PC).
- **Sala de Estar + Cozinha Integrada (`rooms/living-kitchen.js`):**
  - **Transição segura por Porta com fade suave (~350ms):** alterna entre **Quarto** e **Sala & Cozinha** mantendo estritamente **1 cômodo ativo na GPU** e trocando colisões AABB e limites de forma isolada.
  - **Objetos interativos:** **Cafeteira Elétrica PBR** (animação/som de passar café fresquinho e enche a xícara do quarto com mais vapor), **TV 3D da Sala** (cicla *Lofi Cozy* → *Dicas de Fórmulas PT-BR* → *Standby*), **Geladeira Inox**, **Janelas sincronizadas (Dia/Noite + Chuva)** e **Porta de volta ao Quarto**.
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
