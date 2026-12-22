# Estimativas de automação RPA

Calcule quantas horas leva para automatizar um processo com RPA. Você descreve os passos do robô e o site calcula as horas de desenvolvimento, testes, homologação e implantação.

**[Abrir o site](https://wellingtonrsc.github.io/estimativas-rpa/)**

Não precisa instalar nada nem criar conta. O site funciona direto no navegador.

## Seus dados ficam com você

Nada do que você digita é enviado para a nuvem ou para outro servidor. O projeto fica salvo só no navegador do seu computador.

Por isso, **sempre clique em Exportar projeto ao terminar**. O site baixa um arquivo `.json`, que é o seu backup. Sem ele, o projeto se perde se o histórico do navegador for limpo ou se você abrir o site em outro computador.

## Como usar

1. **Abra o site.** Ele começa com um projeto de exemplo, para você ver como funciona.
2. **Comece o seu.** Clique em **Novo projeto** e preencha o cliente e o nome do projeto. Se já tiver um arquivo `.json`, clique em **Importar projeto**.
3. **Cadastre os processos.** Na aba **Processos**, adicione cada processo que será automatizado.
4. **Descreva os passos do robô.** Na aba **Fluxo**, inclua as ações do processo, como fazer login, preencher um formulário ou enviar um e-mail. Para cada ação, escolha o nível (simples, intermediário ou complexo) e onde o robô trabalha.
5. **Confira o resultado.** O total de horas aparece no topo e recalcula enquanto você edita. A aba **Gráfico** mostra as horas de cada processo.
6. **Guarde.** Clique em **Exportar projeto** para baixar o `.json`.

## Como as horas são calculadas

Cada ação vale pontos. Os pontos dependem de dois fatores:

- **O tamanho da ação.** Um login de uma tela vale menos que um formulário com 20 campos.
- **Onde o robô trabalha.** Há quatro opções:
  - **No navegador:** sites e portais. É o caminho mais estável.
  - **Programa instalado:** programas como o Excel e sistemas de desktop.
  - **Citrix ou acesso remoto:** o robô só vê a imagem da tela, então dá mais trabalho.
  - **Sem tela:** arquivos, e-mails, cálculos e bancos de dados.

Os pontos viram horas de desenvolvimento. Depois o site soma preparação, testes, homologação e implantação. A aba **Referência** explica cada etapa e tem uma calculadora para testar uma ação. Os pesos e parâmetros podem ser ajustados no fim dessa aba, em **Ajustar pesos e parâmetros**.

## Botões

| Botão | O que faz |
|---|---|
| **Exportar projeto** | Baixa o projeto inteiro em `.json`. É o seu backup. |
| **Importar projeto** | Abre um ou mais arquivos `.json`. Com vários arquivos, junta todos num projeto só. |
| **Juntar outro projeto** | Acrescenta os processos de outro `.json` ao projeto aberto. |
| **Baixar Excel** | Gera uma planilha formatada: um resumo com links, uma aba por processo e a tabela de referência. As fórmulas recalculam se você mudar pesos ou acessos. |
| **Copiar resumo** | Copia a tabela de processos e horas, pronta para colar no Excel. |
| **Novo projeto** | Começa um projeto em branco. |
| **Restaurar exemplo** | Volta ao projeto de demonstração. |
| **Desfazer** | Desfaz a última alteração. |

## Estimando em equipe

Cada pessoa estima a sua parte e exporta o próprio `.json`. Depois, uma pessoa junta tudo:

- Em **Importar projeto**, selecione todos os arquivos de uma vez. O cliente, o nome do projeto e os pesos vêm do primeiro arquivo.
- Ou abra um projeto e use **Juntar outro projeto** para acrescentar os demais.

Os processos ficam em ordem pelo nome. Para manter uma ordem fácil de ler, comece o nome com um código, como "EX-001 - Lançamentos de planilha". Se os arquivos tiverem pesos diferentes ou processos com o mesmo nome, o site avisa.

## Perguntas frequentes

**Abri o site em outro computador e meu projeto sumiu.**
O projeto fica só no navegador onde foi feito. Use **Importar projeto** com o `.json` que você exportou.

**Posso trabalhar em dois projetos ao mesmo tempo?**
O site guarda um projeto por vez. Exporte o atual antes de importar ou criar outro.

**O botão Baixar Excel não funciona.**
O gerador de Excel é carregado na hora do clique. Verifique a conexão e tente de novo.
