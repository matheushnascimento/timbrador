---
title: 'Cabeçalho de configuração no .md'
type: feature
ticket: ''
created: '2026-12-27'
status: built
baseline_revision: '3cf9f73489fe2bddfc68d8102e48531c24282a3e'
route: 'oneshot'
route_source: 'auto'
risk: 'low'
review: 'none'
review_source: 'pinned'
lenses_ran: []
review_loop_iteration: 0
context: []
---

<frozen-after-approval reason="human-owned intent — do not modify unless human renegotiates">

## Intent

**Problem:** A página lê só o texto do `.md`; tipo, área, projeto e os demais campos são preenchidos à mão, e um cabeçalho `---` vira o título do documento.

**Approach:** Ler um cabeçalho `---` no começo do texto (.md, .txt ou colado) com empresa, tipo, area, projeto, estado, classificacao, elaborado_por e data_emissao, preencher o formulário e tirar o bloco do corpo. Valor inválido gera aviso e não muda o campo. OFICIAL e OBSOLETO não entram pelo cabeçalho.

</frozen-after-approval>

## Implementation Notes

- Caminho curto: mudança pequena, só na página. O gerador não lê `.md`, então não há espelho nele.
- Ao atualizar um documento existente, empresa, tipo, área e projeto continuam os da ficha; o cabeçalho só avisa se divergir.
- Linhas `---` sem nenhum campo conhecido continuam sendo texto.
- O que o cabeçalho de um arquivo preencheu é desfeito ao carregar outro, se ninguém mudou o campo.
- Sem revisão por subagente: conferência feita na própria sessão, com os testes e um documento gerado no Chromium.

## Verification

**Commands:**
- `bash testes/fumaca.sh` -- expected: "Tudo certo"
- `NODE_PATH=<jsdom> bash testes/pagina.sh` -- expected: sem FALHA e sem "pulado"
