# Salesforce Opportunity Formatter

Lê um Excel com clientes, cruza com CSVs de contas e usuários do CS, agrupa as linhas por cliente e gera um Excel pronto para importação de oportunidades no Salesforce.

## Estrutura de pastas

```
salesforce-opportunity-formatter/
├── input/          ← Coloque o Excel de entrada aqui (qualquer nome .xlsx)
├── data/
│   ├── contas.csv  ← CSV com: Nome da conta, ID da conta, Proprietário CS
│   └── usuarios.csv← CSV com: ID do usuário (primeira coluna), demais dados
├── output/         ← Excel gerado aparece aqui
├── process.py
├── run.bat
├── Dockerfile
└── docker-compose.yml
```

## Formato dos CSVs

### data/contas.csv
```
Nome da conta,ID da conta,Proprietário CS
Empresa ABC,001XXXXXXXXXXXX,005XXXXXXXXXXXX
```

### data/usuarios.csv
```
Nome Completo,ID do usuário
João Silva,005XXXXXXXXXXXX
```

## Como usar

1. Coloque o Excel com as colunas **"Cliente"**, **"Contrato"** e **"Valor Líquido"** na pasta `input/`
2. Coloque `contas.csv` e `usuarios.csv` na pasta `data/`
3. Execute:

```bash
docker compose up --build
```

Depois que usar o comando acima uma vez, para gerar as oportunidades depois é só rodar o .bat:
```bat
run.bat
```

4. O arquivo `oportunidades_salesforce.xlsx` estará na pasta `output/`

## Colunas geradas no Excel de saída

| Coluna | Descrição |
|--------|-----------|
| Nome da oportunidade | Nome do cliente |
| ID da Conta | ID da conta no Salesforce |
| Proprietário da oportunidade | ID do Proprietário CS |
| Data de Fechamento | 1 mês a partir de hoje |
| Fase | Oportunidade Criada |
| Descrição | Oportunidade de renovação para os contratos agrupados do cliente |
| Amount | Soma da coluna Valor Líquido para o cliente |
| Type | Renovação |
