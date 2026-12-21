![Gustavo Bortolotti, automação em Python e análise de sistemas](assets/banner.png)

Faço Análise e Desenvolvimento de Sistemas na Cruzeiro do Sul. Gosto de mexer com automação em Python e, quando sobra um tempo, de editar minhas partidas de Valorant. Aqui tem um pouco dos dois.

[Meu portfólio](https://silvaguh747-oss.github.io) · [Projetos](#projetos) · [English](#in-english)

## Projetos

[![Sistema de chamados](assets/card-chamados.png)](https://github.com/silvaguh747-oss/sistema-de-chamados)

O que acontece se o sistema ficar fora do ar por mais de quatro horas? Já é um chamado crítico, então subir a prioridade não resolve. Na API que fiz com FastAPI e SQLite, cada novo atraso fica registrado, mesmo quando a prioridade continua a mesma.

[Como testar com dois chamados vencidos](https://github.com/silvaguh747-oss/sistema-de-chamados#dois-chamados-que-já-passaram-do-prazo) · [Regras em Python](https://github.com/silvaguh747-oss/sistema-de-chamados/blob/main/app/regras.py) · [Diagramas](https://github.com/silvaguh747-oss/sistema-de-chamados/blob/main/docs/04-modelagem.md)

[![Relatórios de vendas](assets/card-relatorios.png)](https://github.com/silvaguh747-oss/automacao-relatorios-de-vendas)

Na planilha de novembro, deixei uma data impossível e um teclado sem quantidade. O script junta as vendas dos três meses e mostra onde estão os dois erros. [Dá pra ver o resultado aqui.](https://github.com/silvaguh747-oss/automacao-relatorios-de-vendas/blob/main/docs/relatorio-html.png)

[![Organizador de arquivos](assets/card-automacao.png)](https://github.com/silvaguh747-oss/automacao-organizador-de-arquivos)

É aqui que entram os clipes. Se já tem um `ascent-1v3.mp4` na pasta de vídeos, o próximo vira `ascent-1v3 (1).mp4`. Deixei a simulação como padrão pra poder conferir os nomes antes de mover os arquivos.

[![Gerenciador de tarefas em C](assets/card-gerenciador.png)](https://github.com/silvaguh747-oss/gerenciador-de-tarefas-c)

Queria fechar o terminal e encontrar a mesma lista quando abrisse o programa de novo. Usei uma `struct` por tarefa e gravei a lista em um arquivo de texto.

[![Exercícios em C](assets/card-exercicios.png)](https://github.com/silvaguh747-oss/exercicios-c)

Pra treinar laços e vetores, fiz programas curtos de tabuada, média de notas, par ou ímpar e busca pelo maior valor.

<details>
<summary>Como rodar os exemplos no PC</summary>

Abra o terminal na pasta de cada repositório. Para a API e os relatórios, uso um ambiente virtual por projeto.

**Chamados** · Python 3.11 ou mais recente

```bash
python -m pip install -e ".[dev]"
python -m scripts.popular_dados
python -m uvicorn app.main:app --reload
```

Depois, abra [localhost:8000/docs](http://localhost:8000/docs).

**Vendas** · Python 3.10 ou mais recente

```bash
python -m pip install -e .
python exemplos/gerar_dados.py
python -m relatorios exemplos/vendas --saida saida
```

**Organizador** · Python 3.9 ou mais recente

```bash
python organizador.py "~/Downloads"
```

O comando grava o log sem mover os arquivos. Acrescente `--executar` depois de conferir a simulação.

**Gerenciador de tarefas** · GCC

```bash
gcc -Wall -Wextra -o tarefas tarefas.c
./tarefas
```

No PowerShell, abra o programa com `.\tarefas.exe`.

</details>

## O que quero testar agora

Quero separar os clipes por mês e comparar o faturamento de um mês com o anterior. Na API, o próximo passo é incluir login. Em C, quero praticar alocação dinâmica na lista de tarefas.

Estou aberto a oportunidades em automação, análise de sistemas e desenvolvimento.

*Fiz esses projetos com auxílio de IA, e isso está escrito no README de cada um. Os três em Python têm testes no GitHub Actions.*

### In English

I'm Gustavo, from Brazil, and I'm doing a degree in Systems Analysis and Development. My projects are in Python and C: a file organizer for my gameplay clips, a sales report script and a small help desk API, all with sample data. I built them with AI assistance, as each README says. I'm looking for work in automation, systems analysis or software development. My English is basic.
