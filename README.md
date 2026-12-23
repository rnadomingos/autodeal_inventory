# Inventários AutoDeal — Projeto NBS

Aplicação Python para geração e distribuição de relatórios de inventário extraídos do sistema NBS (Oracle), conforme solicitação da AutoDeal.

A aplicação será executada em um ambiente corporativo privado. A AutoDeal é a solicitante dos relatórios; não se deve presumir que seja proprietária ou administradora da infraestrutura onde a aplicação será hospedada.

> **Status:** especificação funcional e arquitetura inicial. As consultas SQL e alguns mapeamentos de colunas ainda precisam ser consolidados e validados com o banco NBS antes da entrada em produção.

---

## 1. Objetivo

Permitir que um operador selecione, em uma interface Streamlit:

- uma ou mais empresas/lojas;
- uma ou mais áreas/relatórios de inventário.

A aplicação consulta o Oracle, gera os arquivos Excel correspondentes, protege todos os arquivos daquela solicitação com **uma única senha aleatória por lote** e distribui os arquivos e a senha por canais separados:

1. todos os arquivos gerados são anexados a um único e-mail;
2. após a confirmação de aceitação do e-mail pelo servidor SMTP, a senha do lote é enviada por WhatsApp;
3. o resultado de cada etapa é registrado em auditoria, sem armazenar a senha.

## 2. Regras funcionais confirmadas

### 2.1 Solicitação e lote

- Uma solicitação do operador corresponde a um lote.
- O operador escolhe as empresas e os relatórios/áreas.
- O lote pode conter várias empresas e vários relatórios.
- Cada combinação empresa + relatório elegível gera seu próprio arquivo Excel.
- Todos os arquivos do mesmo lote usam a mesma senha.
- Uma nova solicitação gera uma nova senha, mesmo que repita as empresas e relatórios de um lote anterior.
- O lote deve possuir identificador único e histórico de execução.

### 2.2 Destinatários e canais

Há uma configuração única e centralizada para todos os lotes:

- uma conta SMTP;
- um endereço de e-mail destinatário;
- uma integração/número remetente de WhatsApp;
- um número de WhatsApp destinatário.

Não haverá seleção de destinatários por empresa na primeira versão. Os valores serão configurados no ambiente, e não digitados a cada solicitação.

### 2.3 Sequência de envio

1. Validar a solicitação.
2. Consultar o Oracle.
3. Gerar os arquivos Excel.
4. Gerar uma senha aleatória para o lote.
5. Criptografar todos os arquivos com a mesma senha.
6. Enviar um único e-mail com todos os anexos.
7. Somente após o SMTP aceitar o e-mail, enviar a senha por WhatsApp.
8. Registrar o resultado final.

A aceitação pelo servidor SMTP não comprova que a mensagem chegou à caixa de entrada. O sistema deve registrar precisamente o resultado que consegue observar.

Se o envio do WhatsApp falhar após o e-mail ter sido aceito, o lote deve ficar em estado de conclusão parcial e permitir uma tentativa controlada de reenvio da senha, sem reenviar os anexos automaticamente.

Se o envio do e-mail falhar, não enviar a senha por WhatsApp.

### 2.4 Segurança da senha

- Uma senha aleatória forte por lote.
- A mesma senha protege todos os arquivos Excel do lote.
- Usar criptografia real do arquivo Excel compatível com Microsoft Office, e não apenas proteção de células/planilha.
- A senha deve ser apresentada ao operador uma única vez, após sua geração, e enviada ao WhatsApp destinatário.
- Não gravar senha em banco, arquivo, log, mensagem de auditoria ou histórico.
- Manter a senha somente em memória durante o processamento, pelo menor tempo possível.
- Não incluir senha em exceções, mensagens de erro ou rastreamento de execução.
- Limpar os arquivos temporários após o envio, conforme política de retenção definida para o ambiente.

**Atenção:** a exibição da senha na interface deve ser implementada de modo que não seja recuperável ao reabrir o histórico do lote ou atualizar a página. O operador deve ser avisado de que a senha será exibida uma única vez.

## 3. Arquitetura técnica

| Componente | Tecnologia/decisão |
|---|---|
| Linguagem | Python |
| Interface | Streamlit |
| Banco | Oracle NBS |
| Driver Oracle | `python-oracledb` |
| Dados tabulares | pandas |
| Excel | XlsxWriter ou openpyxl para criação |
| Criptografia Excel | `msoffcrypto-tool` ou biblioteca compatível validada |
| E-mail | SMTP |
| WhatsApp | API já disponibilizada pela organização responsável |
| Configuração | Variáveis de ambiente / `.env` em desenvolvimento |
| Auditoria | Banco ou armazenamento persistente apropriado ao ambiente |
| Implantação | Rede corporativa privada |

### 3.1 Oracle

- Utilizar usuário de banco exclusivo para a aplicação.
- Permissões somente de leitura (`SELECT`) sobre as tabelas, views e funções necessárias.
- Não utilizar usuário pessoal de funcionário.
- Usar parâmetros vinculados nas consultas (`:EMPRESA`, `:DATA_INICIAL`, etc.).
- Não concatenar valores informados na interface diretamente no SQL.
- Começar com `python-oracledb` em modo Thin, se compatível com a versão e configuração do Oracle. Confirmar requisitos antes da implantação.
- Credenciais não devem ser incluídas no código-fonte.

### 3.2 Ambiente corporativo

A aplicação será hospedada em infraestrutura privada. Antes da implantação, validar:

- conectividade do servidor até o Oracle;
- liberação de rede para SMTP;
- acesso ao endpoint da API WhatsApp;
- política de proxy, certificados e TLS;
- local seguro para variáveis de ambiente e logs;
- permissões de leitura/escrita nos diretórios de trabalho;
- política de retenção e descarte de arquivos.

Não presumir que o ambiente pertence à AutoDeal. A equipe responsável pela infraestrutura deverá fornecer os parâmetros de rede, hospedagem e operação.

---

## 4. Catálogo inicial de relatórios

Os relatórios abaixo já foram identificados durante o levantamento. As consultas devem ser mantidas em arquivos SQL independentes.

| Identificador | Nome na interface | Situação dos filtros |
|---|---|---|
| `estoque_pecas` | Estoque de Peças | Empresa; quantidade em estoque maior que zero |
| `reservas_pecas` | Reserva de Peças | Empresa; revisar parâmetros e filtros finais |
| `os_abertas` | OS Abertas | Status aberta; empresa/loja; orçamento = `N` |
| `veiculos_estoque` | Veículos em Estoque | `A.STATUS = 'E'`; `A.COD_EMPRESA = :EMPRESA` |
| `veiculos_vendidos` | Veículos Vendidos | `A.STATUS = 'V'`; `A.COD_EMPRESA = :EMPRESA`; período de venda a parametrizar/confirmar |

### 4.1 Estoque de Peças

Origem principal: `LOCACAO`, com relacionamentos com `LOCAL_ESTOQUE`, `ITENS`, `FORNECEDOR_ESTOQUE`, `CADASTRO_LOCACAO` e `ITENS_CUSTOS`.

Filtros conhecidos:

- `LOCACAO.COD_EMPRESA = :EMPRESA`
- `LOCACAO.QTDE_ESTOQUE > 0`

Colunas levantadas:

- código do item;
- código do fornecedor;
- locação;
- código do local de estoque;
- quantidade na locação;
- nome do local;
- preferência;
- descrição do item;
- nome do fornecedor;
- prateleira;
- lado;
- valor de reposição.

**Ponto de validação:** verificar se `ITENS_CUSTOS` é única para empresa/fornecedor/item, pois uma multiplicidade nessa relação pode duplicar linhas. Não alterar a regra sem validação com o responsável pelo NBS.

### 4.2 Reserva de Peças

Origem principal identificada: `ITENS_RESERVAS_PENDENCIAS`, com relacionamentos e expressões envolvendo, entre outros, `ORIGEM_RESERVA`, `OS`, `CLIENTE_DIVERSO`, `LOG_ITENS_RESERVAS`, `PEDIDOS_ATENDIDOS_NOTA`, `EMPRESAS` e objetos de LGPD.

Mapeamentos confirmados:

- Origem da Reserva: `ORIGEM_RESERVA.DESCRICAO`;
- relacionamento: `ORIGEM_RESERVA.TIPO_RESERVA = ITENS_RESERVAS_PENDENCIAS.TIPO_RESERVA`;
- Dias Lib: diferença em dias entre a data atual e `DATA_LIBERACAO`, quando `LIBERADO = 'S'`, conforme consulta original.

Foram levantadas 21 colunas de saída, incluindo controle da reserva, origem, prioridade, liberação, dias, OS/orçamento, documento de referência, agenda, item, quantidade, consignado, dados de cliente sujeitos a LGPD, dados de exclusão, telefone, tipo de reserva, número interno do pedido, empresa, código do cliente e controle de entrada.

**Pendências importantes:**

- Não inferir o significado da coluna de saída `Lib->`; confirmar com o solicitante ou responsável funcional.
- Revisar os pontos da consulta original que usam empresa fixa `32` e convertê-los em parâmetros quando aplicável.
- Preservar as regras e funções de LGPD existentes (`PKG_LGPD.VERIFICAR_OFUSCAR`, `VW_LGPD_RE01` e demais objetos utilizados), validando permissões e comportamento no ambiente.
- Validar a consulta completa e os filtros finais antes de habilitar o relatório.

### 4.3 OS Abertas

A consulta principal foi identificada em trace do NBS. O relatório utilizará somente os filtros definidos:

- status = aberta (na consulta levantada, status `0`);
- empresa/loja selecionada;
- orçamento = `N`.

Foram mapeadas diversas colunas solicitadas. Quatro campos não foram encontrados no trace e ficam fora da primeira versão: `PrazoFechamento`, `NUM_DIF`, `srv_terc` e `srv_sem_terc`.

Há uma ambiguidade no campo Atendente entre o usuário que abriu a OS (`OS.QUEM_ABRIU`) e o nome completo associado ao usuário. Não fechar esse mapeamento sem validação funcional.

### 4.4 Veículos em Estoque

Consulta principal baseada em `VEICULOS A`, com relacionamentos com modelos, produtos, cores, marcas, empresas, situação, compra e outros objetos.

Filtros definitivos:

```sql
A.STATUS = 'E'
AND A.COD_EMPRESA = :EMPRESA
```

Não aplicar filtros de grupo ou região (`COD_GRUPO`/`COD_REGIAO`), pois foram expressamente descartados.

O levantamento de colunas contém campos de empresa, datas, situação, modelo, chassi, linha, cores, ano/modelo, placa, proposta, motor, combustível, tipo, portas, pagamento, pedido de fábrica, financeira, dados de demonstração, blindagem, nota de fábrica, série e valores de nota.

**Pendência:** concluir a correspondência de todas as colunas solicitadas com os aliases e expressões da consulta antes de fechar o SQL de produção.

### 4.5 Veículos Vendidos

Consulta principal identificada em trace do NBS, com relacionamentos envolvendo veículos, produtos/modelos, cores, empresas, usuários, marcas, tipo de veículo, vendas, clientes, mídia, pátio e outros objetos.

Filtros definidos:

```sql
A.STATUS = 'V'
AND A.COD_EMPRESA = :EMPRESA
```

O filtro por `COD_EMPRESA_VENDEDORA` não deve ser utilizado como filtro principal; foi definido o uso de `COD_EMPRESA`.

A consulta original também utiliza período de venda (`A.DATA_VENDA` com limites inicial e final). A obrigatoriedade e a forma de apresentação desses parâmetros na interface ainda precisam ser confirmadas.

Foram levantadas 29 colunas de saída, incluindo empresas do veículo e vendedora, proposta, situação, tipo, pátio, marca, produto/modelo, motor, ano, cores, blindagem, chassi, placa, condição novo/usado, quilometragem, datas e status.

**Pendência:** confirmar no SQL/trace a origem de alguns campos, especialmente código/descrição de motor, blindagem, placa, quilometragem e as regras de chassi resumido para veículos novos e usados. Não presumir que um mesmo campo de origem atende às duas colunas sem validação.

---

## 5. Estrutura sugerida de diretórios

```text
autodeal_inventory/
├── app.py
├── requirements.txt
├── README.md
├── .env.example
├── .gitignore
│
├── config/
│   ├── __init__.py
│   ├── settings.py
│   └── report_catalog.py
│
├── database/
│   ├── __init__.py
│   ├── oracle.py
│   └── queries/
│       ├── estoque_pecas.sql
│       ├── reservas_pecas.sql
│       ├── os_abertas.sql
│       ├── veiculos_estoque.sql
│       └── veiculos_vendidos.sql
│
├── services/
│   ├── __init__.py
│   ├── batch_service.py
│   ├── report_service.py
│   ├── excel_service.py
│   ├── encryption_service.py
│   ├── email_service.py
│   ├── whatsapp_service.py
│   └── audit_service.py
│
├── repositories/
│   ├── __init__.py
│   └── audit_repository.py
│
├── models/
│   ├── __init__.py
│   └── batch.py
│
├── utils/
│   ├── __init__.py
│   ├── password.py
│   └── validators.py
│
├── logs/
├── output/
├── temp/
└── tests/
    ├── test_password.py
    ├── test_excel_encryption.py
    ├── test_report_parameters.py
    └── test_batch_flow.py
```

Os diretórios `logs/`, `output/` e `temp/` não devem ser versionados. Arquivos temporários e relatórios devem ter permissões restritas.

---

## 6. Configuração do ambiente

### 6.1 Versão Python

Base sugerida: Python 3.12. Validar compatibilidade das dependências no ambiente definitivo antes de fixar as versões.

### 6.2 Dependências iniciais

Criar `requirements.txt` com versões testadas e fixadas após o primeiro teste de instalação. Dependências candidatas:

```text
streamlit
oracledb
pandas
XlsxWriter
openpyxl
msoffcrypto-tool
python-dotenv
requests
pytest
```

A biblioteca final de criptografia deverá ser validada por teste de abertura do arquivo no Microsoft Excel. Não considerar proteção de planilha/células como substituta da criptografia do arquivo.

### 6.3 Exemplo de `.env.example`

```dotenv
# Oracle
ORACLE_USER=
ORACLE_PASSWORD=
ORACLE_HOST=
ORACLE_PORT=1521
ORACLE_SERVICE_NAME=
# Alternativa, se o ambiente usar SID:
ORACLE_SID=

# SMTP
SMTP_HOST=
SMTP_PORT=587
SMTP_USER=
SMTP_PASSWORD=
SMTP_FROM=
EMAIL_DESTINATARIO=

# WhatsApp API
WHATSAPP_API_URL=
WHATSAPP_API_TOKEN=
WHATSAPP_DESTINATARIO=

# Aplicação
APP_ENV=development
LOG_LEVEL=INFO
OUTPUT_DIR=output
TEMP_DIR=temp
```

Copiar `.env.example` para `.env` no ambiente de desenvolvimento e preencher os valores fornecidos pelos administradores responsáveis. Nunca commitar `.env`.

A conexão deverá aceitar Service Name ou SID conforme a configuração fornecida. A escolha ainda está pendente.

### 6.4 `.gitignore` mínimo

```gitignore
.env
.venv/
__pycache__/
.pytest_cache/
*.py[cod]
logs/
output/
temp/
*.xlsx
*.xls
```

---

## 7. Interface Streamlit — comportamento esperado

A tela inicial deverá conter:

1. Seleção de uma ou mais empresas/lojas.
2. Seleção de uma ou mais áreas/relatórios.
3. Quando aplicável, campos de período para relatórios que necessitem de datas.
4. Resumo da solicitação antes da execução.
5. Botão para gerar e enviar o lote.
6. Indicador de progresso por empresa/relatório.
7. Resultado final do lote, com identificador e situação.

A interface não deve permitir que o operador visualize credenciais técnicas. Destinatários serão fixos na configuração da aplicação na primeira versão.

### Estados sugeridos do lote

- `CRIADO`
- `VALIDANDO`
- `CONSULTANDO`
- `GERANDO_ARQUIVOS`
- `CRIPTOGRAFANDO`
- `ENVIANDO_EMAIL`
- `EMAIL_ENVIADO`
- `ENVIANDO_WHATSAPP`
- `CONCLUIDO`
- `CONCLUIDO_PARCIALMENTE`
- `FALHA`

Registrar também a etapa que falhou e uma mensagem técnica sanitizada, sem credenciais ou senha.

---

## 8. Auditoria e rastreabilidade

Para cada lote, registrar no mínimo:

- identificador do lote;
- data/hora de criação e conclusão;
- operador que iniciou a solicitação;
- empresas selecionadas;
- relatórios selecionados;
- quantidade de arquivos gerados;
- nomes dos arquivos;
- quantidade de linhas por arquivo, quando disponível;
- resultado da consulta de cada relatório;
- resultado da geração e criptografia;
- resultado do envio SMTP;
- resultado do envio WhatsApp;
- identificadores de retorno fornecidos pelos serviços, quando disponíveis;
- estado final do lote;
- mensagem de erro sanitizada, quando houver.

Não registrar:

- senha do lote;
- senha do Oracle;
- senha SMTP;
- token WhatsApp;
- conteúdo sensível desnecessário dos relatórios;
- documentos ou dados pessoais de clientes em logs operacionais.

A persistência da auditoria (por exemplo, banco de dados ou outro repositório corporativo) deverá ser definida com os responsáveis pelo ambiente.

---

## 9. Tratamento de falhas e consistência

- Se uma consulta falhar, registrar qual empresa/relatório falhou.
- Definir se o lote continuará com os demais arquivos ou será interrompido; recomendação inicial: concluir os relatórios independentes que forem possíveis e sinalizar o lote como parcial.
- Se nenhum arquivo for gerado, não enviar e-mail nem WhatsApp.
- Se a criptografia de qualquer arquivo falhar, não enviar arquivos sem proteção.
- Se o SMTP falhar, não enviar a senha por WhatsApp.
- Se o WhatsApp falhar após o e-mail, permitir reenvio controlado somente da senha.
- Evitar reenvio duplicado de e-mail ou WhatsApp por repetição de clique ou atualização de página.
- Implementar identificador/idempotência por lote e controle de estado no servidor.
- Limitar o tamanho total dos anexos e tratar limites do servidor SMTP.
- Nunca incluir arquivos não criptografados como anexos ou em diretórios compartilhados.

---

## 10. Plano de implementação

### Marco 1 — Fundação e conexão

- Criar estrutura de diretórios.
- Criar ambiente virtual.
- Instalar dependências.
- Implementar carregamento de configuração.
- Implementar conexão Oracle.
- Criar teste de conectividade e uma consulta simples de leitura.
- Validar usuário Oracle somente leitura.

**Critério de aceite:** aplicação abre e conecta ao Oracle com credenciais externas ao código, executando uma consulta de leitura.

### Marco 2 — Consultas e relatórios

- Consolidar SQL de cada relatório.
- Substituir variáveis antigas (`&loja`, valores fixos de empresa etc.) por parâmetros vinculados.
- Revisar filtros com o solicitante.
- Validar nomes, tipos e ordem das colunas.
- Comparar resultados com a consulta executada no NBS.

**Critério de aceite:** cada relatório retorna os dados esperados para uma empresa de teste, sem duplicidades inesperadas.

### Marco 3 — Excel e criptografia por lote

- Gerar um Excel por combinação empresa + relatório.
- Definir padrão de nome dos arquivos.
- Gerar uma senha forte por lote.
- Criptografar todos os arquivos com a mesma senha.
- Testar abertura dos arquivos no Excel.

**Critério de aceite:** todos os arquivos do lote exigem a mesma senha para abertura e nenhum arquivo desprotegido é distribuído.

### Marco 4 — SMTP e WhatsApp

- Implementar envio de um único e-mail com todos os anexos.
- Implementar chamada à API WhatsApp.
- Implementar sequência SMTP antes de WhatsApp.
- Tratar falhas e reenvio controlado.

**Critério de aceite:** lote de teste envia os anexos ao e-mail fixo e, após aceitação SMTP, envia a senha ao WhatsApp fixo.

### Marco 5 — Interface e auditoria

- Construir tela Streamlit.
- Implementar seleção de empresas e relatórios.
- Exibir progresso e resultado.
- Implementar histórico e auditoria.
- Testar execução completa e cenários de falha.

**Critério de aceite:** operador consegue solicitar, acompanhar e consultar o resultado de um lote sem acessar configurações técnicas.

### Marco 6 — Homologação e implantação

- Homologar com dados e destinatários de teste.
- Validar segurança e permissões.
- Validar limites de e-mail e API.
- Configurar execução no servidor privado.
- Definir backup, retenção, monitoramento e suporte.

---

## 11. Informações ainda necessárias

Antes de fechar a implementação e a implantação, obter com os responsáveis técnicos:

### Oracle
- versão do Oracle Database;
- host e porta;
- Service Name ou SID;
- disponibilidade de acesso por rede a partir do servidor;
- usuário de aplicação com permissões somente de leitura;
- objetos Oracle e permissões necessários, incluindo funções/packages usados nas consultas.

### SMTP
- host e porta;
- método de autenticação;
- exigência de TLS/STARTTLS;
- endereço remetente autorizado;
- limite de tamanho total das mensagens/anexos.

### WhatsApp
- documentação da API;
- endpoint e método HTTP;
- formato do corpo da requisição;
- mecanismo de autenticação;
- formato do número destinatário;
- retorno de sucesso, identificador da mensagem e política de tentativas.

### Operação
- lista/cadastro de empresas disponíveis para seleção;
- endereço de e-mail destinatário único;
- número de WhatsApp destinatário único;
- identificação dos operadores;
- política de retenção e descarte dos arquivos;
- responsável pela infraestrutura privada.

Segredos e credenciais reais não devem ser enviados no README nem adicionados ao repositório.

---

## 12. Decisões já tomadas

- [x] Python como linguagem.
- [x] Streamlit como interface.
- [x] Oracle NBS como origem.
- [x] Usuário Oracle exclusivo, somente leitura.
- [x] Seleção de empresas e relatórios por solicitação.
- [x] Um arquivo por combinação empresa + relatório.
- [x] Uma senha aleatória compartilhada por todos os arquivos do lote.
- [x] Um e-mail por lote, com todos os arquivos anexados.
- [x] Envio da senha por WhatsApp após aceitação SMTP.
- [x] Uma configuração fixa de SMTP e um destinatário de e-mail.
- [x] Uma integração/número de WhatsApp e um destinatário fixo.
- [x] Implantação em rede corporativa privada.
- [x] A AutoDeal é a solicitante dos relatórios; a infraestrutura pode pertencer a outra organização.

## 13. Orientação para iniciar no VS Code

1. Criar a pasta `autodeal_inventory`.
2. Abrir a pasta no VS Code.
3. Criar os arquivos e diretórios conforme a estrutura deste README.
4. Criar e ativar um ambiente virtual Python.
5. Instalar as dependências de `requirements.txt`.
6. Criar `.env` a partir de `.env.example`.
7. Implementar primeiro `config/settings.py` e `database/oracle.py`.
8. Testar a conexão Oracle antes de desenvolver o fluxo de envio.
9. Implementar e homologar os relatórios individualmente.
10. Só habilitar envio real depois de validar geração, criptografia e destinatários em ambiente de teste.

**Regra de desenvolvimento:** não inventar campos, joins ou filtros ausentes nos traces/SQL fornecidos. Manter pendências explícitas e confirmar com o responsável pelo NBS antes de transformar uma hipótese em regra de negócio.


---

## Desenvolvimento (Sprint 1 — Blueprint 01 aprovado em 22/12/2026)

Fundação implementada conforme `docs/spdd/sprint-1-blueprint-01-fundacao-configuracao-oracle-auditoria.md`.
Onde esta especificação diverge das decisões registradas no blueprint, vale o
blueprint: dependências com `uv` + `pyproject.toml`/`uv.lock` (não
`requirements.txt`), Oracle por `ORACLE_HOST`/`ORACLE_PORT`/`ORACLE_SERVICE_NAME`
(sem SID/DSN único), auditoria e login simples em SQLite local, empresas em
`config/empresas.toml`, envio real desabilitado por padrão
(`ENVIO_HABILITADO=false`, fakes em desenvolvimento).

```bash
uv sync
cp .env.example .env   # preencher; nunca commitar o .env
uv run python -m utils.create_user --username <usuario> --nome "<Nome>"
uv run streamlit run app.py
uv run pytest
```

Sem Oracle/SMTP/WhatsApp configurados, a aplicação sobe com fakes e a tela de
diagnóstico (após login) mostra o que está real × simulado.
