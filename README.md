# Robô de comissões de repasse

Robô em Python e Selenium que automatiza o pagamento de comissões de venda de imóveis condicionadas ao repasse. Ele lê uma planilha com as unidades vendidas, confere cada proposta no CRM, calcula quanto vai para cada imobiliária e só libera a comissão quando todos os dados batem.

Criei a versão original para a minha rotina na área comercial de uma incorporadora, usando IA como parceira para escrever o código. Minha parte foi entender o processo, definir as regras de negócio, testar com casos reais e corrigir até funcionar.

> **Esta é uma versão de demonstração.** A original rodava no CRM real da empresa e não é publicada. Aqui, o robô roda num **CRM fictício** (pasta `crm_demo`) com empreendimentos, imobiliárias e valores **inventados**, mas segue a mesma lógica e as mesmas travas de segurança.

## O problema

Toda semana chegava uma lista de unidades com comissão a pagar. Para cada uma, era preciso:

1. Abrir a proposta no CRM, uma por uma.
2. Conferir se empreendimento, torre e unidade batiam com a planilha.
3. Ver se a venda era condicionada ao repasse (as outras eram pagas pela imobiliária).
4. Ler a tabela de comissão e calcular o boleto de cada imobiliária.
5. Validar a pendência, escriturar e liberar a comissão.
6. Anotar os valores na planilha para o pagamento.

Tudo manual, tela por tela, e qualquer distração podia virar pagamento errado.

## Como o robô funciona

Para cada linha da planilha, o robô:

1. **Pesquisa e abre a proposta** no CRM.
2. **Confere empreendimento, torre e unidade.** Se algo não bate, anota na aba `ERROS` e não mexe na proposta.
3. **Separa vendas fifty** (divididas entre duas imobiliárias) para conferência manual (aba `PREMIOS_E_FIFTY`).
4. **Confere o tipo de venda.** Se não for repasse, marca `PADRÃO` na planilha e segue para a próxima.
5. **Calcula os valores:**
   - Boleto de terceiros = total da comissão − valor da empresa de vendas
   - Se houver imobiliária parceira: parceira = valor dela + prêmios, e boleto house = boleto de terceiros − parceira
6. **Trava de segurança:** se algum valor não puder ser lido, vier zerado ou negativo, a unidade **não é escriturada nem liberada** e vai para conferência.
7. **Valida a pendência** "condicionado ao repasse", **escritura** e **libera a comissão**, esperando a confirmação do sistema a cada passo.
8. **Só então grava os valores** na planilha. Se a unidade parar no meio, a linha fica vazia e é tentada de novo na próxima execução.
9. **Registra o tempo** de cada unidade na aba `TEMPOS`, com um resumo da execução.

Propostas que já estavam escrituradas vão para a aba `ALERTAS`, com os valores calculados.

## Cuidados que aprendi na prática

- **Anotações na planilha:** às vezes havia observações abaixo da tabela, com números na coluna do código. O robô ignora linhas sem empreendimento e unidade, para não escriturar outra proposta por engano.
- **Unidade escrita de jeitos diferentes:** `0104`, `104` e o número 104 são tratados como a mesma unidade.
- **Tabela carregando:** o robô só lê os totais quando eles ficam iguais em duas leituras seguidas.
- **Planilha aberta no Excel:** em vez de travar, o robô pede para fechar e tenta salvar de novo.
- **Erro em uma unidade não derruba as outras:** ele registra onde parou e segue para a próxima.

## Como rodar a demonstração

1. Instale o Python 3 e o Google Chrome.
2. Instale as bibliotecas: `pip install -r requirements.txt`
3. Rode: `python robo_comissoes.py`

Na primeira vez, o robô cria `exemplo/planilha_exemplo.xlsx` com 7 propostas fictícias, cada uma testando um caminho diferente: duas dão certo, uma tem a torre errada, uma é venda padrão, uma já estava escriturada, uma é fifty (dividida entre duas imobiliárias) e uma tem valor ilegível. No fim, abra a planilha e veja as abas preenchidas.

No Windows, dá para abrir direto o `rodar.bat`: ele roda devagar e com uma legenda na tela explicando cada passo, bom para mostrar o robô funcionando. Antes, faça os passos 1 e 2.

Para usar outra planilha: `python robo_comissoes.py caminho/da/planilha.xlsx`

## Estrutura

```
robo_comissoes.py     o robô
rodar.bat             demonstração mais lenta, com legendas (Windows)
crm_demo/index.html   CRM fictício usado na demonstração
exemplo/              planilha de exemplo (criada pelo robô)
```

## Tecnologias

Python · Selenium · openpyxl · Excel

---

Nenhum dado real, endereço de sistema ou senha da empresa faz parte deste repositório.
