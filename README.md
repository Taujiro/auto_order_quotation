# Pedido Distribuidor

Aplicativo local para automatizar a preparação, conferência e acompanhamento de pedidos feitos a distribuidores. O projeto nasceu de uma necessidade prática: reduzir trabalho manual com planilhas, evitar perda de arquivos importantes e transformar automações locais em um repositório de backup e portfólio profissional.

## O Que O App Faz

O Pedido Distribuidor ajuda a:

- importar uma planilha base de pedido;
- gerar modelos de cotação para fornecedores;
- importar respostas de distribuidores;
- consolidar o menor preço por item;
- separar pedidos por fornecedor e localidade;
- gerar uma planilha final de compra;
- conferir recebimento a partir de XMLs de NF-e;
- identificar pendências, divergências de preço, divergências de fornecedor e itens recebidos parcialmente.

## Problema Resolvido

Antes deste app, o fluxo dependia de muitas ações manuais em Excel: separar itens por tipo de cotação, comparar preços, montar pedidos por fornecedor, acompanhar o que chegou e o que ficou pendente. Além de consumir tempo, esse processo aumentava o risco de erro e deixava o histórico preso ao computador local.

Este projeto organiza esse fluxo em uma ferramenta local, com testes automatizados e estrutura pronta para versionamento no GitHub.

## Por Que Criei Esta Solução

Eu vinha criando aplicativos locais para resolver problemas reais do meu trabalho. Com o tempo, percebi um risco importante: se o computador parasse de funcionar, eu poderia perder ferramentas úteis e aprendizados acumulados.

Decidi então usar o GitHub como:

- backup dos projetos;
- histórico de evolução das soluções;
- portfólio de automações e ferramentas criadas por mim;
- forma de mostrar meu raciocínio prático na solução de problemas operacionais.

## Tecnologias Usadas

- Python
- Streamlit
- OpenPyXL
- Unittest
- XML ElementTree
- Batch scripts para execução local no Windows

## Como Instalar

Requisitos:

- Windows
- Python instalado ou runtime Python disponível

Clone o repositório e instale as dependências:

```bat
pip install -r requirements.txt
```

Também é possível usar o arquivo `run_app.bat`, que tenta preparar o ambiente local automaticamente.

## Como Executar

No Windows, execute:

```bat
run_app.bat
```

Ou manualmente:

```bat
streamlit run app.py
```

Depois, acesse a URL local exibida pelo Streamlit no navegador.

## Como Rodar Os Testes

```bat
run_tests.bat
```

Ou:

```bat
python -m unittest discover -s tests -v
```

## Estrutura Do Projeto

```text
.
├── app.py
├── pedido_app/
│   ├── config.py
│   ├── domain.py
│   ├── excel_io.py
│   ├── nfe_xml.py
│   ├── pricing.py
│   ├── receiving.py
│   ├── ui.py
│   └── whatsapp.py
├── tests/
│   ├── test_receiving.py
│   └── test_workflow.py
├── requirements.txt
├── run_app.bat
└── run_tests.bat
```

## Principais Funcionalidades

### Pedido E Cotação

- Leitura da planilha base de pedido.
- Geração de modelos de cotação GO e GO ES.
- Importação de respostas dos fornecedores.
- Consolidação automática pelo menor preço.
- Detecção de pendências e divergências relevantes.

### Exportação

- Planilha final com abas de consolidação.
- Aba por distribuidor formatada para print.
- Aba crua com preços unitários e totais por fornecedor.
- Base técnica de recebimento para uso posterior.

### Recebimento Por XML

- Upload da planilha de pedido já gerada pelo app.
- Upload de múltiplos XMLs de NF-e.
- Conferência de itens recebidos.
- Identificação de:
  - recebido OK;
  - parcial;
  - pendente;
  - sem cotação;
  - divergência de preço;
  - divergência de fornecedor;
  - item a mais;
  - provável mesmo item.
- Exportação de uma planilha de conferência de recebimento.

## Cuidados Com Dados

O repositório foi preparado para não versionar planilhas, XMLs, logs, ambientes virtuais, caches, credenciais ou dados privados. Arquivos reais de pedido, cotação e notas fiscais devem ficar fora do Git.

## Próximos Passos

- Melhorar a interface visual da etapa de recebimento.
- Adicionar exemplos fictícios sem dados sensíveis.
- Permitir cadastro manual de equivalências entre códigos diferentes do mesmo item.
- Criar relatórios resumidos por fornecedor.
- Adicionar empacotamento ou instalador local mais simples.

## Transparência Sobre IA

Este projeto foi desenvolvido com apoio de IA/Codex como ferramenta de desenvolvimento, revisão e aceleração. A definição do problema, validação do fluxo, decisões de produto, testes práticos e direção da solução foram conduzidos por mim.

O objetivo do repositório é mostrar uma solução real de automação criada para uma necessidade concreta, com uso transparente de ferramentas modernas de apoio ao desenvolvimento.
