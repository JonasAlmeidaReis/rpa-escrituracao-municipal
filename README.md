# Escriturações Municipais Automatizadas

## Objetivo da automação
Automatizar a escrituração de notas em portais municipais, com seleção do município por menu e entrada de credenciais em tempo de execução.

## Problema operacional resolvido
Algumas prefeituras não disponibilizam leiautes de importação de notas do tomador e se torna massivo a escrituração manual de diversas notas, pensando nisso foi desenvolvido 5 RPAs (um por município) e unificado em um único script para facilitar o uso e a manutenção.

## Tecnologias usadas
- Python 3.10+
- Selenium (automação web)
- Pandas (leitura e tratamento do layout)
- OpenPyXL (suporte ao Excel `.xlsx`)

## Como executar
1. Clone o repositório.
2. Crie e ative um ambiente virtual (opcional).
3. Instale as dependências:

```bash
pip install -r requirements.txt
```

4. Atualize o layout em `layout/Layout_RPAs.xlsx`, aba `Layout`.
5. Execute:

```bash
python main.py
```

6. No terminal:
- escolha o RPA desejado;
- informe usuário e senha (quando aplicável);
- informe parâmetros adicionais (ex.: competência, tipo de declaração).

## Estrutura do projeto
```text
.
├── main.py
├── requirements.txt
├── .gitignore
├── README.md
├── layout/
│   └── Layout_RPAs.xlsx
```

## Regras principais de negócio
- A coluna `rpa` define para qual automação cada linha será processada.
- O script executa somente as linhas do `rpa` selecionado no menu.
- Credenciais não são armazenadas em arquivo, apenas informadas no momento da execução.
- Campos obrigatórios variam por município e são validados antes do processamento.
- Em caso de erro por linha, o operador pode escolher continuar ou interromper a execução.
- Campos específicos (ex.: competência, tipo de declaração, índices técnicos) são solicitados quando necessários pelo município.
