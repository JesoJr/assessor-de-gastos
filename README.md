# Assessor de gastos

App pessoal de controle de gastos para iPhone, ligado a uma planilha do Google.
Abre com Face ID, aceita lançamentos falados (microfone do teclado) e mostra
entradas, gastos, investimentos e o retorno dos investimentos.

## Como funciona

- `index.html`: o app (hospedado no GitHub Pages).
- `apps-script/Code.gs`: a ponte que lê e grava na planilha. Fica dentro da própria planilha.
- O endereço da ponte e a chave secreta ficam guardados só no aparelho, nunca neste repositório.

## Instalação

1. Na planilha: **Extensões > Apps Script**. Cole o `Code.gs` (com a sua chave).
2. **Implantar > Nova implantação > App da Web**. Executar como: *Eu*. Quem pode acessar: *Qualquer pessoa*.
3. Autorize e copie a URL que termina em `/exec`.
4. No iPhone, abra o endereço do GitHub Pages no Safari: **Compartilhar > Adicionar à Tela de Início**.
5. Abra pelo ícone, cole a URL e a chave, e cadastre o Face ID.

Categorias novas: edite a aba **Listas** da planilha (Categoria, Tipo, Grupo).
