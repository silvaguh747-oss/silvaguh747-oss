<div align="center">

<img src="assets/banner.png" alt="Gustavo Bortolotti — Análise e Desenvolvimento de Sistemas e automação de processos" width="100%">

[**Portfólio**](https://silvaguh747-oss.github.io) · [**Sobre**](#sobre-mim) · [**Formação**](#formação) · [**Tecnologias**](#tecnologias) · [**Projetos**](#projetos-em-destaque) · [**Próximos passos**](#próximos-passos) · [**English**](#in-english)

</div>

## Sobre mim

Sou o Gustavo, de Análise e Desenvolvimento de Sistemas, com foco em **automação de processos**: transformar tarefas repetitivas em sistemas que rodam sozinhos. Começo pelo problema, documento os requisitos e construo a solução com Python, APIs e testes automatizados. Estou aberto a oportunidades em automação, análise de sistemas e desenvolvimento.

## Formação

- **Tecnólogo em Análise e Desenvolvimento de Sistemas**, Universidade Cruzeiro do Sul (em andamento)

## Tecnologias

| Tema | O que uso |
|---|---|
| **Python para automação** | Arquivos e pastas, planilhas CSV e Excel (`openpyxl`), e-mail via SMTP, logs, linha de comando e testes (`unittest`, `pytest`) |
| **Análise de sistemas** | Requisitos, regras de negócio, casos de uso e diagramas UML (ER, estados, classes, sequência) |
| **APIs e banco de dados** | FastAPI, SQLAlchemy, SQLite e Docker |
| **Linguagem C** | Entrada e saída, decisões, laços, vetores e arquivos simples |
| **Lógica e algoritmos** | Base de todos os projetos |
| **Git e GitHub** | Commits, push, organização de repositórios e GitHub Actions |
| **VS Code e terminal** | Uso diário |

Só listo tecnologias que usei de verdade nos projetos abaixo.

## Projetos em destaque

Projetos de portfólio, desenvolvidos com auxílio de IA, como o README de cada um informa. Todos têm documentação e testes automáticos rodando no GitHub.

<table>
  <tr>
    <td colspan="2" valign="top">
      <a href="https://github.com/silvaguh747-oss/sistema-de-chamados">
        <img src="assets/card-chamados.png" alt="Sistema de Chamados: API de Help Desk" width="50%">
      </a>
      <br><b>Problema:</b> pedidos de suporte chegando por WhatsApp e corredor, sem prioridade, sem prazo e sem registro.
      <br><b>Como:</b> análise completa (requisitos, regras de negócio, casos de uso, diagramas UML) e uma API em FastAPI que classifica a prioridade pelo texto, controla o SLA e escalona sozinha o que atrasar. 38 testes, 96% de cobertura, Docker e CI.
    </td>
  </tr>
  <tr>
    <td width="50%" valign="top">
      <a href="https://github.com/silvaguh747-oss/automacao-relatorios-de-vendas">
        <img src="assets/card-relatorios.png" alt="Automação de relatórios de vendas em Python">
      </a>
      <br><b>Problema:</b> juntar planilhas de vendas todo mês e montar relatório à mão é lento e dá erro.
      <br><b>Como:</b> lê CSV e Excel, valida e ignora linhas com erro, gera relatório em Excel (com gráficos) e HTML e envia por e-mail. Tem 18 testes e CI no Linux e Windows.
    </td>
    <td width="50%" valign="top">
      <a href="https://github.com/silvaguh747-oss/automacao-organizador-de-arquivos">
        <img src="assets/card-automacao.png" alt="Organizador automático de arquivos em Python">
      </a>
      <br><b>Problema:</b> a pasta de Downloads vira bagunça e organizar à mão é repetitivo.
      <br><b>Como:</b> separa os arquivos por tipo, grava log, tem modo de simulação, pode ser desfeito e roda por agendamento.
    </td>
  </tr>
  <tr>
    <td width="50%" valign="top">
      <a href="https://github.com/silvaguh747-oss/gerenciador-de-tarefas-c">
        <img src="assets/card-gerenciador.png" alt="Gerenciador de Tarefas em C">
      </a>
      <br><b>Problema:</b> manter uma lista de tarefas simples, sem perder os dados ao fechar o programa.
      <br><b>Como:</b> menu no terminal, <code>struct</code> para cada tarefa e gravação em arquivo de texto.
    </td>
    <td width="50%" valign="top">
      <a href="https://github.com/silvaguh747-oss/exercicios-c">
        <img src="assets/card-exercicios.png" alt="Exercícios em C">
      </a>
      <br><b>Problema:</b> praticar os fundamentos de C com programas curtos que dá para refazer.
      <br><b>Como:</b> média de notas, tabuada, maior valor de um vetor e par ou ímpar.
    </td>
  </tr>
</table>

<details>
<summary><b>Como executar os projetos</b></summary>

<br>

**Relatórios de vendas (Python):**

```bash
pip install -e .
python exemplos/gerar_dados.py
python -m relatorios exemplos/vendas --saida saida
```

**Organizador de arquivos (Python):**

```bash
python organizador.py ~/Downloads             # simula
python organizador.py ~/Downloads --executar  # organiza de verdade
```

**Projetos em C**, com o compilador GCC instalado, dentro da pasta de cada projeto:

```bash
gcc -Wall -Wextra -o tarefas tarefas.c
./tarefas
```

No PowerShell do Windows, use `.\tarefas.exe`. As instruções completas estão no README de cada repositório.

</details>

<details>
<summary><b>Como eu desenvolvo</b></summary>

<br>

1. Entendo o problema e escrevo os requisitos e as regras de negócio.
2. Separo as regras do resto do código, para ficarem fáceis de testar.
3. Escrevo testes automatizados.
4. Configuro o GitHub Actions para rodar os testes a cada push.

</details>

## Próximos passos

- [ ] Relatório de vendas: comparar com o mês anterior e gerar PDF
- [ ] Organizador: organizar também por data
- [ ] Sistema de chamados: autenticação JWT e notificação por e-mail no escalonamento
- [ ] Gerenciador de tarefas em C: prioridade, edição e memória dinâmica
- [ ] Estruturas de dados em C (lista, pilha e fila)

## Contato

Portfólio: **[silvaguh747-oss.github.io](https://silvaguh747-oss.github.io)** · GitHub: [@silvaguh747-oss](https://github.com/silvaguh747-oss)

---

### In English

I'm Gustavo, from Systems Analysis and Development, focused on process automation. I build automations and APIs with Python, document requirements and UML models, and write automated tests with CI. The projects here were developed with AI assistance, as each README states. I'm open to opportunities in automation, systems analysis and development. (Basic English.)
