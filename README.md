# Automações para contabilidade

Três programas em Python feitos para um escritório de contabilidade, para tirar trabalho repetitivo às pessoas. Correm no próprio computador do escritório.

Esta é uma cópia para portefólio: sem nomes, NIFs nem ficheiros de clientes. Os exemplos abaixo são inventados.

## 1. Alertas de balancetes

[`alertas-balancetes/`](alertas-balancetes/)

**Problema:** o contabilista tinha de abrir os balancetes de dezenas de empresas e compará-los à mão com o ano anterior.

**O que faz:** lê os balancetes exportados do eticadata, compara cada período com o mesmo período do ano anterior e envia um email só quando os gastos ou os rendimentos variam mais do que o limite definido.

- Os limites e as exceções mudam-se num ficheiro Excel, sem mexer no código.
- Antes de usar um ficheiro, confirma que a soma das contas bate com a linha Total.
- Um alerta marcado com OK não volta a aparecer, a não ser que os valores mudem.

> Exemplo: *Empresa A, junho: rendimentos +14% face a junho do ano anterior.*

## 2. Conferência de despesas Revolut

[`conferencia-despesas/`](conferencia-despesas/)

**Problema:** todos os meses era preciso confirmar, uma a uma, se cada pagamento com cartão tinha a fatura certa.

**O que faz:** arrasta-se o zip do Revolut Business para cima do programa. Ele lê o QR fiscal e o texto de cada recibo (também em fotografias), liga-o à transação e cria um Excel com as despesas conferidas, as dúvidas e os problemas, mais um PDF por recibo.

## 3. Separação de faturas Coverflex

[`separar-faturas/`](separar-faturas/)

**Problema:** a exportação vinha com as faturas da empresa, das pessoas, repetidas e outros documentos, todos misturados.

**O que faz:** arrasta-se o zip e saem quatro pastas (Empresa, Pessoas, Dúvidas, Lixo) e um Excel que diz porque cada fatura ficou onde ficou. Nada é apagado.

Num teste com uma exportação real de 131 faturas demorou cerca de 30 segundos, com o mesmo resultado da separação feita à mão.

## Tecnologia

Python, openpyxl e xlrd (Excel), pypdfium2 (PDF), zxing-cpp (QR fiscal), RapidOCR (texto em fotografias). Para quem usa, basta arrastar um ficheiro: a versão entregue no escritório leva o Python incluído.

## Como foi feito

Projetos desenvolvidos em equipa, com apoio de IA (Claude) na escrita do código. As regras de cada programa foram definidas com quem os usa.
