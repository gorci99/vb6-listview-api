# Consumo de API REST em VB6 com ListView

Este projeto demonstra como consumir uma API REST no VB6 usando:

## Tecnologias utilizadas
- MSXML2.XMLHTTP (requisições HTTP)
- JsonConverter.bas (parse de JSON)
- ListView (exibição de produtos)

## Como executar
- Abra o arquivo `Project1.vbp` no VB6
- Pressione `F5` para rodar
- Clique no botão "Carregar Produtos"

## O ListView exibe
- Nome do produto
- Preço formatado

## Requisitos
### Project → References
- Microsoft XML (v3.0 ou v6.0)
- Microsoft Scripting Runtime

### Project → Components
- Microsoft Windows Common Controls 6.0 (SP6)

## API usada
- [Fake Store API](https://fakestoreapi.com/products)