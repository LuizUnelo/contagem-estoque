# Contagem de estoque

Página de contagem de estoque das casas, para o celular do estoquista.

- Link por casa: `https://<usuario>.github.io/contagem-estoque/?casa=FPC`
- Lista de itens: `listas/<CASA>.json` (sem preços nem fornecedores).
- Leitura de código de barras pela câmera (html5-qrcode) ou por leitor Bluetooth (digita o código no campo de busca e Enter).
- Código novo: o estoquista escolhe o item uma vez e o código fica cadastrado.
- Envio: vai para um Google Apps Script que confere o PIN e grava numa planilha privada. Nenhum PIN fica neste repositório.
