# BOMCompare

BOMCompare é uma ferramenta desenvolvida em Python que permite comparar e analisar as divergências entre duas listas de materiais (BOMs). Ela utiliza a biblioteca Tkinter para criar uma interface gráfica de usuário (GUI) amigável.

## Recursos

- Seleção de arquivos Excel contendo as BOMs a serem comparadas, conforme o padrão das SOP's e exemplos
- Solicitação do nome do cliente para cada BOM
- Comparação das BOMs e identificação das divergências
- Geração de relatório em formato PDF ou Excel com as divergências encontradas
- Interface gráfica intuitiva para facilitar a interação do usuário

## Requisitos

- Python 3.x
- Bibliotecas Python: `tkinter`, `pandas`, `reportlab`, `openpyxl`

## Uso

1. Execute o script `BOMsreporter.py`.
2. A janela principal da aplicação será exibida.
3. Clique no botão "Selecionar 1ª BOM" para escolher o arquivo Excel contendo a primeira BOM.
4. Digite o nome do cliente correspondente à primeira BOM quando solicitado.
5. Clique no botão "Selecionar 2ª BOM" para escolher o arquivo Excel contendo a segunda BOM.
6. Digite o nome do cliente correspondente à segunda BOM quando solicitado.
7. Selecione o formato desejado para o relatório (PDF ou Excel) na caixa de seleção.
8. Clique no botão "Gerar relatório" para iniciar a comparação e gerar o relatório.
9. O resultado da geração do relatório será exibido na janela principal.
10. O relatório será salvo no diretório atual com o nome "Divergências entre BOM's_[data].pdf" ou "Divergências entre BOM's_[data].xlsx", dependendo do formato selecionado.

## Autores

João Eduardo Figueiredo Fortes

## Contribuição

Contribuições são bem-vindas! Se você encontrar algum problema ou tiver sugestões de melhorias, sinta-se à vontade para enviar uma mensagem para o Time de Lean - Contagem ou para o Time de Inovação.

## Licença

Este projeto está licenciado sob a [MIT License](LICENSE).