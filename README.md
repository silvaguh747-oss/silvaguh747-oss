<div align="center">

<img src="assets/banner.png" alt="Gustavo Bortolotti — Análise e Desenvolvimento de Sistemas e automação" width="100%">

[**Sobre**](#sobre-mim) · [**Formação**](#formação) · [**Aprendizado**](#o-que-estou-aprendendo) · [**Projetos**](#projetos-em-destaque) · [**Próximos passos**](#próximos-passos) · [**English**](#in-english)

</div>

## Sobre mim

Sou o Gustavo, estudante de Análise e Desenvolvimento de Sistemas na Universidade Cruzeiro do Sul, com foco em **automação de processos**: transformar tarefas repetitivas em scripts que rodam sozinhos. Uso o GitHub para mostrar o que construo, registrar minha evolução e buscar minha **primeira oportunidade na área de tecnologia** (estágio ou vaga júnior).

Ainda não tenho experiência profissional em tecnologia. O que posso mostrar aqui é dedicação, organização e projetos pequenos e bem explicados.

## Formação

- **Tecnólogo em Análise e Desenvolvimento de Sistemas**, Universidade Cruzeiro do Sul (em andamento)

## O que estou aprendendo

| Tema | Em que ponto estou |
|---|---|
| **Python para automação** | Começando: arquivos e pastas, planilhas CSV e Excel (`openpyxl`), e-mail via SMTP, logs, linha de comando e testes (`unittest`, `pytest`) |
| **Linguagem C** | Iniciante: entrada e saída, decisões, laços, vetores e arquivos simples |
| **Lógica e algoritmos** | Estudando na disciplina de Algoritmos e Pensamento Computacional |
| **Git e GitHub** | Iniciante: commits, push, organização de repositórios e GitHub Actions |
| **VS Code e terminal** | Uso diário nos estudos |

Não listo aqui tecnologias que ainda não estudei de verdade. Quando eu avançar, esta tabela muda.

## Projetos em destaque

Os projetos abaixo são **materiais de estudo**. O código foi escrito com a ajuda de uma IA e o README de cada um explica isso. Meu papel é estudar, executar, entender e implementar as melhorias listadas.

<table>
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
<summary><b>Como eu estudo</b></summary>

<br>

1. Leio e executo o código pronto.
2. Refaço sem consultar.
3. Implemento uma melhoria da lista do README.
4. Faço o commit e registro o que aprendi.

</details>

## Próximos passos

- [ ] Relatório de vendas: comparar com o mês anterior e gerar PDF
- [ ] Organizador: organizar também por data
- [ ] Refazer os exercícios de C sem consultar o código
- [ ] Implementar as melhorias do gerenciador de tarefas (prioridade, edição, memória dinâmica)
- [ ] Aprender a dividir um programa em vários arquivos
- [ ] Estudar estruturas de dados básicas
- [ ] Criar um projeto novo, escolhido e planejado por mim

## Contato

Pelo GitHub: [@silvaguh747-oss](https://github.com/silvaguh747-oss)

---

### In English

I'm Gustavo, an Information Systems Analysis and Development student at Cruzeiro do Sul University, just starting out in programming and focused on process automation. I'm learning Python for automation, C, algorithms and Git/GitHub, and I'm looking for an internship or junior opportunity. The projects here are learning material, and each README explains what I studied and what I plan to improve. (Basic English; I'm not claiming fluency.)
