# Estimativas de automação RPA

Calculadora de horas para automações RPA por pontos de complexidade. Cada passo do robô vira uma ação; a ação recebe pontos pelo tamanho e por onde o robô trabalha (navegador, programa instalado, Citrix ou sem tela), e os pontos viram horas de desenvolvimento, testes, homologação e implantação.

## Como usar

1. Abra o site. Ele começa com um projeto de exemplo.
2. Para trabalhar num cliente, clique em **Importar projeto** e escolha o arquivo `.json` do projeto.
3. Edite os processos e as ações. Tudo fica salvo no navegador de quem está usando.
4. Ao terminar, clique em **Exportar projeto**: o site baixa um `.json` com tudo (processos, ações, pesos e parâmetros). Guarde esse arquivo; ele é o backup do projeto.
5. **Novo projeto** começa um projeto em branco com a mesma Referência. **Restaurar exemplo** volta ao projeto de demonstração.

## Juntar estimativas de mais de uma pessoa

Cada analista estima a sua parte e exporta o próprio `.json`. Para juntar:

- **Importar projeto** com dois ou mais arquivos selecionados de uma vez: o site junta todos num projeto só. O cliente, o nome do projeto e a Referência (pesos e parâmetros) vêm do primeiro arquivo.
- **Juntar outro projeto**: acrescenta os processos de um ou mais arquivos ao projeto que já está aberto, mantendo a Referência dele.

A lista fica sempre ordenada pelo campo Processo (número e nome no mesmo campo, como "EX-001 - Lançamentos de planilha"), e a coluna ID numera as linhas nessa ordem. Se algum arquivo tiver pesos diferentes, ou se houver processos com o mesmo nome, o site avisa na barra de mensagens.

O site guarda só um projeto por vez no navegador. Exporte o atual antes de importar ou criar outro.

## Publicar no GitHub Pages

1. Coloque `index.html` na raiz do repositório.
2. Em **Settings › Pages**, escolha a branch e a pasta raiz.
3. O site fica em `https://<usuário>.github.io/<repositório>/`.

Não há servidor nem dependência para instalar: é um único arquivo HTML. O gerador de Excel é carregado sob demanda do cdnjs.

