# Sistema de Cadastro em Excel com VBA

Este projeto consiste em uma planilha em Excel com automação em VBA para cadastro de usuários e armazenamento dos dados em uma aba de banco de dados.

---

## Como funciona a planilha

A planilha possui uma aba de cadastro onde o usuário preenche os seguintes campos:

- Nome  
- Email  
- Celular  
- CPF  

Após o preenchimento, basta clicar no botão de cadastro.

Ao executar:

- Os dados são enviados automaticamente para a aba "Bco de dados"  
- As informações são inseridas na próxima linha disponível  
- Os campos são limpos automaticamente  
- A planilha fica pronta para um novo cadastro  

---

## Como utilizar

1. Baixe o projeto pelo GitHub (Download ZIP)  
2. Extraia os arquivos  
3. Abra o arquivo `.xlsm` no Excel  
4. Clique em "Habilitar Conteúdo" (necessário para macros)  
5. Utilize a planilha normalmente  

Não é necessário configurar nada adicional. A planilha já está pronta para uso.

---

## Validação e máscaras dos campos

A planilha possui regras de validação e formatação automática para garantir a consistência dos dados.

### Nome
- Aceita apenas caracteres (letras)

### Email
- Deve seguir o padrão: nome@dominio.com

### Celular
- Formato automático: (xx) xxxxx-xxxx  
- O usuário deve digitar apenas números  

### CPF
- Formato automático: xxx.xxx.xxx-xx  
- O usuário deve digitar apenas números  

Importante:

- Os campos possuem máscaras automáticas  
- Não adianta inserir caracteres em campos que aceitam apenas números  
- A planilha formata os dados automaticamente conforme o padrão esperado  

---

## Estrutura da planilha

### Aba Cadastro
- Local onde os dados são inseridos  
- Intervalo utilizado: H14:H17  

### Aba Bco de dados
- Local onde os registros são armazenados  

---

## Ferramentas utilizadas

- Microsoft Excel  
- VBA (Visual Basic for Applications)  
- Git  
- GitHub  

---

## Observações

- O arquivo deve ser utilizado no formato `.xlsm`  
- As macros precisam estar habilitadas para funcionamento correto  
