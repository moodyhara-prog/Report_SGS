# Controle de RI: plano de implementação

**Goal:** painel local que entrega números RI, acompanha relatório até o cliente e monta a cobrança dos BMs.
**Architecture:** pacote `salobo/` (leitura da MASTER → regras puras → plano de mudanças → gravação) servido em 127.0.0.1.
**Tech Stack:** Python 3.9+, openpyxl, pypdf, HTML/JS sem dependências.
**Spec:** docs/superpowers/specs/2026-12-22-controle-ri-design.md

## Global Constraints
- Gravação na MASTER só por `xlsx_patch`; célula com fórmula é recusada.
- Nenhum dado real em git; testes usam planilha sintética.

## Review Focus
- MASTER aberta no Excel → mensagem clara, nada gravado.
- Mesmo RI entregue duas vezes → recusado.
- Falha no meio da gravação → MASTER e controle voltam ao estado anterior.
- PDF sem texto (digitalizado) → "Revisar", sem chute.
- Nome de arquivo com caminho (`..\`) → recusado.

## Tasks
- [x] 1. `xlsx_patch.gravar(origem, destino, {(aba, ref): valor})`
- [x] 2. `master.carregar(caminho)`, `controle_ri.carregar/salvar`
- [x] 3. `regras.analisar(master, ris, config, hoje)`: relatórios, bloqueios, saldo de RI, BMs, cobrança
- [x] 4. `leitura.ler_relatorio`, `leitura.ler_despesa`
- [x] 5. `acoes.planejar(nome, dados)` e `acoes.aplicar(plano)`
- [x] 6. `cobranca.gerar`, `paineis.gerar`
- [x] 7. `servidor`, painel HTML, .bat, LEIA-ME
- [x] 8. Ensaio completo com cópia dos arquivos reais e teste em navegador
