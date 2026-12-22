# Controle de RI, relatórios e BM

## Começar
1. Extraia a pasta inteira em um local seu (ex.: junto da MASTER). Não rode de dentro do ZIP.
2. Dê dois cliques em **ABRIR PAINEL.bat**. O painel abre no navegador; deixe a janela preta aberta enquanto usa.
3. A pasta traz uma cópia da MASTER. Para usar a oficial, troque o caminho em `config.json`, na linha `"master"`, usando barras normais: `"C:/pasta/MASTER.xlsx"`.

## Rotina de cada relatório
1. **Numeração RI → Entregar:** escolha a visita e o número. O painel monta a mensagem para o inspetor.
2. Salve o PDF recebido em **ENTRADA** e clique em **Reler pasta e planilhas**.
3. **Entrada → Receber:** abra o PDF, confira as páginas e grave. O arquivo é renomeado e guardado em RELATORIOS.
4. Envie ao cliente pelo Outlook e use **Registrar envio**, com o e-mail salvo na ENTRADA ou a descrição da prova.

## Relatórios antigos (RD)
Entregue um RI à visita do RD. O RD continua valendo até você receber o PDF com o número RI; então o RI o substitui na MASTER e o RD fica como referência.

## Despesas e BM
- Coloque o comprovante na ENTRADA e use **Lançar despesa**. Foto não é lida: digite data e valor.
- **BM e cobrança** mostra os BMs da cobrança. A lista de BMs e a data de corte ficam em `config.json`.
- **Gerar planilha de cobrança** salva em COBRANCA. Remova a aba Pendencias antes de enviar ao cliente.

## Segurança
- Feche a MASTER e o controle de RI no Excel antes de gravar.
- Para trocar inspetor ou data de uma visita, use **Conferência → Editar**. Para uma visita nova, **Hoje → Incluir diária**.
- Toda gravação mostra prévia e faz backup em BACKUPS. `historico.txt` registra o que mudou.
- O sistema só grava células de digitação da MASTER; nunca fórmulas.
- PAINEL_COORDENACAO.html tem valores: uso interno. PAINEL_EQUIPE.html não tem valores.
