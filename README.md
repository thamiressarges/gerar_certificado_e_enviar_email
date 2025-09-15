# 🚀 Automação de Certificados com Python 

Neste projeto, desenvolvi um sistema de **automação para emissão e envio de certificados** utilizando Python. A ideia principal é facilitar a entrega de certificados para alunos de cursos online, eliminando processos manuais e otimizando o tempo da equipe administrativa.

O sistema realiza as seguintes etapas:  

1. **📊 Leitura dos dados dos alunos**  
   Utiliza o `openpyxl` para abrir uma planilha do Excel com informações como nome do aluno, data de conclusão, curso, instrutor e e-mail.  

2. **📝 Geração automática dos certificados**  
   Com o `python-docx`, o sistema abre um modelo de certificado em Word e substitui os campos de nome, data, curso e instrutor pelos dados de cada aluno. O certificado é então salvo em uma pasta específica, com o nome do aluno tratado (sem espaços).  

3. **📧 Envio de e-mails personalizados**  
   Utilizando o `pywin32` para integração com o Outlook, cada aluno recebe um e-mail personalizado com seu certificado em anexo, pronto para envio.  

4. **⚡ Automação completa**  
   Todo o processo é automatizado em um loop, lendo todos os alunos da planilha e gerando os certificados e rascunhos de e-mail, garantindo eficiência e reduzindo erros humanos.
