# Controle geral de RI, relatórios e BM: desenho aprovado

**Porquê:** o coordenador precisa decidir rápido e cobrar o BM sem surpresa. Processo novo.

**Decisões do coordenador**
- Um número RI vale para **um relatório de visita** (não para o pacote).
- Status: Disponível → Número enviado → Recebido → Enviado ao cliente.
- Tudo dentro de um painel, com pasta de entrada lida por Python e conferida contra a planilha MASTER.
- A cobrança pode reunir vários BMs, com data de corte.

**Regras**
- MASTER é a fonte oficial. Só células de digitação são gravadas; fórmulas nunca.
- Prévia → confirmação → backup → gravação. Se uma gravação falhar, tudo volta.
- "Recebido" exige o PDF; "Enviado" exige data e comprovante do e-mail.
- Bloqueia o BM: sem relatório, sem envio registrado, status vencido, sem inspetor, sem ticket, sem comprovante.
- Só indicador: entrega fora de 24 h (não se corrige depois), RI não vinculado, custo previsto vazio.
- O que não puder ser lido vai para revisão, sem dedução.
- Nenhum dado de contrato no repositório.

**Abordagens consideradas**
1. HTML + servidor local em Python (escolhida): permite entregar números pelo painel.
2. HTML somente leitura + digitação no Excel: mais simples, mas duplica trabalho.
3. Sistema web hospedado: expõe dado contratual e depende de TI.

**Calls do construtor:** painel da equipe continua em arquivo separado, sem valores; cobrança consolidada com lista de BMs e data de corte em `config.json`.

**Acréscimo do coordenador:** relatórios já emitidos como RD serão adequados para RI, começando por dois recentes; o passado vem depois. O RD segue como chave na MASTER até o PDF adequado ser recebido; aí o RI o substitui e o RD vira referência interna.
