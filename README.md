# CustomerThinker | PDF Protect + Outlook

Ferramenta desenvolvida para **automação de envio de Informes de Rendimentos** com foco em segurança, produtividade e integração com o Outlook.

O sistema lê **qualquer PDF**, identifica o **CPF diretamente no conteúdo do documento**, protege o arquivo com senha e cria um **rascunho de e-mail no Outlook** para envio ao colaborador.

Projeto desenvolvido por **Anderson Marinho | Igarapé Digital**.

--- python -m cx_Freeze EnviarEmailIRRF_v2_0_ctk.py `
    --target-dir dist_enviar_email_irrf `
    --base-name Win32GUI `
    --packages pandas,customtkinter,openpyxl,pyxlsb,pikepdf,pdfplumber,pypdf,PyPDF2,win32com,pythoncom `
    --includes tkinter,customtkinter,pandas,openpyxl,pyxlsb,pikepdf,pdfplumber,pypdf,PyPDF2,win32com,pythoncom

# DOWNLOAD .ZIP

Baixe a versão compilada da ferramenta no link abaixo:

https://drive.google.com/file/d/1dTdcsBBC0Y7NYuhieFAlq1xkKdthaY-q/view?usp=sharing

# Objetivo da Ferramenta

Automatizar o processo de:

1. Ler PDFs de Informes de Rendimentos
2. Encontrar automaticamente o CPF no documento
3. Cruzar com base de colaboradores
4. Proteger o PDF com senha (CPF do colaborador)
5. Criar rascunho de e-mail no Outlook
6. Registrar log completo da operação

---

# Principais Recursos

### Leitura Inteligente de PDF
O sistema não depende do nome do arquivo.

Ele identifica o CPF usando:

- seção "Pessoa Física Beneficiária dos Rendimentos"
- análise de contexto
- regex universal de CPF
- validação de dígitos verificadores

Compatível com diversos layouts de informe.

---

### Proteção Automática do PDF

Cada documento é protegido com senha:

Senha do PDF = CPF do colaborador

Exemplo:

```
CPF: 12345678900
Senha do PDF: 12345678900
```

Os PDFs protegidos são salvos em:

```
/protegidos
```

---

### Integração com Outlook

O sistema cria automaticamente um **rascunho de e-mail** com:

- destinatário do colaborador
- assunto automático
- corpo padrão de RH
- PDF protegido anexado

Nenhum e-mail é enviado automaticamente.

Todos ficam em **Rascunhos** para conferência.

---

### Log de Auditoria

Cada execução gera um arquivo:

```
log_envio_informes.csv
```

Campos registrados:

- timestamp
- arquivo PDF
- CPF encontrado
- nome identificado
- origem do CPF
- matrícula
- email
- PDF protegido
- status
- detalhe da operação

---

# Modos de Operação

## 1. Encontrar CPF(s)

Modo de análise.

O sistema apenas:

- lê os PDFs
- encontra CPF
- mostra resultados no log

Sem gerar e-mails.

---

## 2. Proteger + Criar Rascunho

Fluxo completo:

```
PDF → CPF → Base → Proteção → Outlook
```

---

# Estrutura da Base de Colaboradores

A base pode ser:

- arquivo Excel
- arquivo CSV
- dados colados diretamente na tela

Colunas obrigatórias:

| CPF | Matrícula | Nome | Email |
|-----|-----------|------|------|

Exemplo:

| CPF | Matrícula | Nome | Email |
|-----|-----------|------|------|
| 12345678900 | 0001 | Fulano de Tal Sobrenome1 | fulano@email.com |

---

# Gerar Template de Base

O sistema possui botão:

```
Gerar Template Excel
```

Ele cria automaticamente:

```
template_base_colaboradores.xlsx
```

Com estrutura padrão:

| CPF | Matrícula | Nome | Email |
|-----|-----------|------|------|
| 12345678900 | 0001 | Fulano de Tal Sobrenome1 | fulano1@email.com |

---

# Dependências

Instalar antes de executar:

```bash
pip install customtkinter
pip install pandas
pip install openpyxl
pip install pikepdf
pip install pywin32
pip install pdfplumber
pip install pypdf
```

---

# Execução

Rodar diretamente o script:

```bash
python EnviarEmailIRRF_v2_0_ctk.py
```

---

# Interface da Ferramenta

A interface permite:

- selecionar pasta com PDFs
- selecionar PDF único
- selecionar base de colaboradores
- colar base diretamente
- validar base
- localizar CPF
- criar rascunhos
- reiniciar processo
- gerar template Excel

---

# Fluxo de Processamento

```
Selecionar PDFs
        ↓
Extrair texto do PDF
        ↓
Encontrar CPF
        ↓
Validar CPF
        ↓
Buscar CPF na base
        ↓
Proteger PDF com senha
        ↓
Criar rascunho no Outlook
        ↓
Registrar log
```

---

# Segurança

A ferramenta implementa:

- validação de CPF
- verificação de divergência entre nome do arquivo e conteúdo
- checagem de e-mail válido
- log completo de execução
- proteção individual por senha

---

# Estrutura do Projeto

```
EnviarEmailIRRF_v2_0_ctk.py
│
├── leitura universal de PDF
├── identificação de CPF
├── proteção de PDF
├── integração Outlook
├── geração de template Excel
└── interface CustomTkinter
```

---

# Autor

Anderson Marinho  
Igarapé Digital

Especialista em:

- Automação de RH
- People Analytics
- Payroll
- Python aplicado a RH
- Transformação Digital

---

# Licença

Uso interno para automação de processos administrativos e RH.
