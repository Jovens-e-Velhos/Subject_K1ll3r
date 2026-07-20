import os
import win32com.client as win32

"""
Automação que envia e-mails com assunto específico para uma determinada pasta
!!!! O objetivo aqui é:

    * Indicar um assunto
    * Caçar todos os e-mails com esse assunto em uma pasta (Inbox)
    * Jogar todos os e-mails com esse assunto em outra pasta

"""

# 1) Conectando à aplicação Outlook
outlook = win32.Dispatch("Outlook.Application")
namespace = outlook.GetNamespace("MAPI")
inbox = namespace.GetDefaultFolder(6) # Recebe o caminho da Caixa de entrada do e-mail

# 2) Definindo o diretório root
rootFolder = inbox.Parent # Subindo na hierarquia de diretórios do e-mail
#projetos = rootFolder.Folders("Projetos")

# 3) Recebe o conteúdo do assunto dos e-mails
sub = input("Qual o assunto (ou conteúdo do assunto) do(s) e-mail(s)?: ")

# 4) Procura na Inbox por e-mails que contenham o título enviado
email_qtd = []
for item in inbox.Items:
    if sub in item.Subject:
        email_qtd.append(item)

if len(email_qtd) <= 0:
    print("Não foi encontrado nenhum e-mail com esse Assunto")

else:
    print("Foram encontrados ", len(email_qtd), " e-mails com o assunto descrito!!")
    folder = input("Para qual pasta deseja enviá-los?: ")
    pasta = rootFolder.Folders(folder)
    
    cont = 0
    for email in email_qtd:
        email.Move(pasta)
        cont += 1

    print("\nForam movidos ", cont, " e-mails para a pasta ", pasta, "!")    