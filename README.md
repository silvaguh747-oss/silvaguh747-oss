<div align="center">

<img src="assets/banner.png" alt="Gustavo Bortolotti — Análise e Desenvolvimento de Sistemas e automação de processos" width="100%">

[Portfólio](https://silvaguh747-oss.github.io) · [Projetos](#projetos) · [English](#in-english)

</div>

## Sobre mim

Meu nome é Gustavo. Gosto de automatizar tarefas repetitivas, e é isso que mais aparece nos meus projetos: scripts em Python, uma API com FastAPI e testes automatizados. Antes de programar, tento entender bem o problema e escrever os requisitos. Costumo separar as regras de negócio do resto do código, para conseguir testar com mais facilidade.

Estou procurando oportunidades em automação, análise de sistemas ou desenvolvimento.

## Formação

- **Tecnólogo em Análise e Desenvolvimento de Sistemas**, Universidade Cruzeiro do Sul (em andamento)

## Tecnologias

| Tema | O que uso |
|---|---|
| **Python para automação** | Arquivos e pastas, planilhas CSV e Excel (`openpyxl`), e-mail via SMTP, logs, linha de comando e testes (`unittest`, `pytest`) |
| **Análise de sistemas** | Requisitos, regras de negócio, casos de uso e diagramas UML (ER, estados, classes, sequência) |
| **APIs e banco de dados** | FastAPI, SQLAlchemy, SQLite e Docker |
| **Linguagem C** | Entrada e saída, decisões, laços, vetores e arquivos simples |
| **Git e GitHub** | Commits, push, organização de repositórios e GitHub Actions |

Tudo isso aparece em algum dos projetos abaixo.

## Projetos

Fiz esses projetos com auxílio de IA, e isso está escrito no README de cada um. Os projetos em Python têm testes automáticos rodando no GitHub a cada push.

<table>
  <tr>
    <td colspan="2" valign="top">
      <a href="https://github.com/silvaguh747-oss/sistema-de-chamados">
        <img src="assets/card-chamados.png" alt="Sistema de Chamados: API de Help Desk" width="50%">
      </a>
      <br>API de help desk em FastAPI, pensada para o pedido de suporte que chega pelo WhatsApp ou no corredor e se perde. Ela define a prioridade pelo texto, controla o prazo (SLA) e sobe a prioridade do que atrasar. Antes do código fiz a análise: requisitos, regras de negócio, casos de uso e UML. 38 testes, 96% de cobertura, Docker e CI.
    </td>
  </tr>
  <tr>
    <td width="50%" valign="top">
      <a href="https://github.com/silvaguh747-oss/automacao-relatorios-de-vendas">
        <img src="assets/card-relatorios.png" alt="Automação de relatórios de vendas em Python">
      </a>
      <br>Junta as planilhas de vendas (CSV e Excel), deixa de fora as linhas com erro e gera o relatório em Excel, com gráficos, e em HTML. Se quiser, já manda por e-mail. 18 testes, com CI no Linux e no Windows.
    </td>
    <td width="50%" valign="top">
      <a href="https://github.com/silvaguh747-oss/automacao-organizador-de-arquivos">
        <img src="assets/card-automacao.png" alt="Organizador automático de arquivos em Python">
      </a>
      <br>Arruma a pasta de Downloads separando os arquivos por tipo. Por padrão ele só simula. Grava log, dá para desfazer e dá para agendar.
    </td>
  </tr>
  <tr>
    <td width="50%" valign="top">
      <a href="https://github.com/silvaguh747-oss/gerenciador-de-tarefas-c">
        <img src="assets/card-gerenciador.png" alt="Gerenciador de Tarefas em C">
      </a>
      <br>Lista de tarefas no terminal, em C. Cada tarefa é uma <code>struct</code> e tudo fica salvo em arquivo de texto, então nada se perde quando o programa fecha.
    </td>
    <td width="50%" valign="top">
      <a href="https://github.com/silvaguh747-oss/exercicios-c">
        <img src="assets/card-exercicios.png" alt="Exercícios em C">
      </a>
      <br>Programas curtos em C: média de notas, tabuada, maior valor de um vetor e par ou ímpar.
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

I'm Gustavo, from Brazil. My projects are mostly about process automation with Python: scripts, a small API, automated tests and CI. I also like writing requirements and UML before coding. These projects were built with AI assistance, as each README says. I'm looking for opportunities in automation, systems analysis or development. (My English is basic.)
