# Modelagem de Banco de Dados: anotações de estudo

> Baseado no conteúdo padrão da disciplina, não nas suas aulas ou nas questões do Blackboard.

## 1. As três etapas da modelagem

| Etapa | Pergunta que responde | Resultado |
|---|---|---|
| Conceitual | O que o negócio precisa guardar? | Diagrama entidade-relacionamento (DER) |
| Lógica | Como isso vira tabelas? | Tabelas, colunas, chaves |
| Física | Como isso fica no SGBD escolhido? | Comandos SQL, tipos de dados, índices |

**Para lembrar:** o conceitual não depende de tecnologia; o físico depende do SGBD (MySQL, PostgreSQL, Oracle).

## 2. Modelo entidade-relacionamento (MER)

- **Entidade:** algo sobre o qual guardamos dados (Aluno, Curso). No DER de Chen, um retângulo.
- **Entidade fraca:** só existe ligada a outra (Dependente de um Funcionário).
- **Atributo:** característica da entidade (nome, CPF). No DER de Chen, uma elipse.
- **Relacionamento:** ligação entre entidades (Aluno *se matricula em* Curso). No DER de Chen, um losango.

Tipos de atributo:

| Tipo | Exemplo |
|---|---|
| Simples | CPF |
| Composto | Endereço (rua, número, CEP) |
| Multivalorado | Telefones |
| Derivado | Idade, calculada pela data de nascimento |
| Identificador | Matrícula |

## 3. Cardinalidade

| Tipo | Exemplo | Como vira tabela |
|---|---|---|
| 1:1 | Pessoa e CNH | Chave estrangeira em um dos lados, com UNIQUE |
| 1:N | Curso e Alunos | Chave estrangeira no lado **N** |
| N:N | Alunos e Disciplinas | **Tabela associativa** com as duas chaves |

**Como ler (mínimo, máximo):** (0,N) = opcional, pode ter vários. (1,1) = obrigatório, exatamente um.

**Como descobrir:** pergunte nos dois sentidos. "Um aluno cursa quantas disciplinas?" Várias. "Uma disciplina tem quantos alunos?" Vários. Logo, N:N.

## 4. Chaves

- **Candidata:** qualquer coluna (ou conjunto mínimo) que identifica a linha de forma única.
- **Primária (PK):** a candidata escolhida. Não repete e não aceita NULL.
- **Alternativa:** candidata que não foi escolhida.
- **Estrangeira (FK):** aponta para a chave de outra tabela. Pode repetir e pode ser NULL, se permitido.
- **Composta:** formada por mais de uma coluna.

**Integridade de entidade:** a PK nunca é nula. **Integridade referencial:** a FK precisa existir na tabela de origem (ou ser nula).

## 5. Normalização

Serve para reduzir repetição de dados e evitar anomalias de inserção, atualização e exclusão.

| Forma | Regra | Problema que elimina |
|---|---|---|
| 1FN | Valores atômicos, sem grupos repetidos | Vários telefones em um campo |
| 2FN | 1FN + nada depende só de **parte** da chave | Dependência parcial |
| 3FN | 2FN + nada depende de coluna que **não é chave** | Dependência transitiva |

**Macete:** cada atributo depende da chave (1FN), da chave inteira (2FN) e de nada além da chave (3FN).
Se a chave tem uma coluna só, uma tabela em 1FN já está em 2FN.

### Exemplo completo

Tabela inicial, com chave (id_pedido, id_produto):

`PEDIDO(id_pedido, id_produto, nome_produto, quantidade, id_cliente, nome_cliente)`

1. **1FN:** já está, pois cada linha tem um produto e valores atômicos.
2. **2FN:** `nome_produto` depende só de `id_produto`; `id_cliente` e `nome_cliente` dependem só de `id_pedido`. Separando:
   - `PRODUTO(id_produto, nome_produto)`
   - `PEDIDO(id_pedido, id_cliente, nome_cliente)`
   - `ITEM_PEDIDO(id_pedido, id_produto, quantidade)`
3. **3FN:** em PEDIDO, `nome_cliente` depende de `id_cliente`, que não é chave. Separando:
   - `CLIENTE(id_cliente, nome_cliente)`
   - `PEDIDO(id_pedido, id_cliente)`

## 6. SQL básico

| Grupo | Para quê | Comandos |
|---|---|---|
| DDL | Estrutura | CREATE, ALTER, DROP |
| DML | Dados | INSERT, UPDATE, DELETE |
| DQL | Consulta | SELECT |
| DCL | Permissões | GRANT, REVOKE |
| TCL | Transações | COMMIT, ROLLBACK |

```sql
CREATE TABLE curso (
  id_curso INTEGER PRIMARY KEY,
  nome VARCHAR(100) NOT NULL
);
CREATE TABLE aluno (
  id_aluno INTEGER PRIMARY KEY,
  nome VARCHAR(100) NOT NULL,
  id_curso INTEGER,
  FOREIGN KEY (id_curso) REFERENCES curso(id_curso)
);
INSERT INTO curso VALUES (1, 'ADS'), (2, 'Redes');
INSERT INTO aluno VALUES (1, 'Ana', 1), (2, 'Bruno', 1), (3, 'Carla', NULL);

-- INNER JOIN: só quem tem curso (Ana e Bruno)
SELECT a.nome, c.nome FROM aluno a
INNER JOIN curso c ON c.id_curso = a.id_curso;

-- LEFT JOIN: todos os alunos (Carla aparece com curso NULL)
SELECT a.nome, c.nome FROM aluno a
LEFT JOIN curso c ON c.id_curso = a.id_curso;

-- Quantidade de alunos por curso (ADS = 2, Redes = 0)
SELECT c.nome, COUNT(a.id_aluno) FROM curso c
LEFT JOIN aluno a ON a.id_curso = c.id_curso
GROUP BY c.id_curso, c.nome;
```

**Pegadinhas:** `UPDATE` ou `DELETE` sem `WHERE` afeta a tabela toda. `WHERE` filtra linhas antes de agrupar; `HAVING` filtra os grupos depois. Compare nulo com `IS NULL`, nunca com `= NULL`.

## 7. Exercícios

Tente responder antes de olhar as respostas.

1. Um médico atende vários pacientes e um paciente é atendido por vários médicos. Qual a cardinalidade e como isso vira tabela?
2. Em um relacionamento 1:N entre Departamento e Funcionário, onde fica a chave estrangeira?
3. `MATRICULA(id_aluno, id_disciplina, nome_disciplina, nota)`, com chave (id_aluno, id_disciplina). Qual forma normal é violada?
4. `FUNCIONARIO(id_func, nome, id_depto, nome_depto)`, com chave id_func. Qual forma normal é violada?
5. Qual a diferença entre chave primária e chave estrangeira?
6. Como listar só os cursos com mais de um aluno?

### Respostas

1. N:N. Cria-se uma tabela associativa, como `CONSULTA`, com as chaves de médico e paciente. Se o mesmo par puder se repetir, inclua data e hora na chave ou use um id próprio.
2. Em Funcionário, o lado N. Cada funcionário guarda um só departamento.
3. A 2FN. `nome_disciplina` depende só de `id_disciplina`, parte da chave. A `nota` depende da chave inteira e fica.
4. A 3FN. `nome_depto` depende de `id_depto`, que não é chave. A solução é criar `DEPARTAMENTO(id_depto, nome_depto)`.
5. A primária identifica a linha na própria tabela, sem repetir nem ser nula. A estrangeira aponta para uma linha de outra tabela e pode repetir.
6. Agrupando e filtrando com HAVING:

```sql
SELECT c.nome, COUNT(*) FROM curso c
JOIN aluno a ON a.id_curso = c.id_curso
GROUP BY c.id_curso, c.nome
HAVING COUNT(*) > 1;
```
