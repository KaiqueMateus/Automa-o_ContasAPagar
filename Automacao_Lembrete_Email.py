# outlook_send_html_group.py
import time
import pythoncom
from win32com.client import Dispatch
import win32com.client


def get_outlook_app():
    """ Tenta anexar ao Outlook já em execução; se não existir, cria uma instância. """
    try:
        pythoncom.CoInitialize()
        outlook = win32com.client.GetActiveObject("Outlook.Application")
    except Exception:
        outlook = Dispatch("Outlook.Application")
    return outlook


def send_email(to_recipients, subject, body_html, cc_recipients=None, sender_group=None, display_first=False):
    """
    Envia e-mail usando Outlook COM em html
    sender_group: endereço de grupo ou caixa compartilhada.
    """
    outlook = get_outlook_app()
    mail = outlook.CreateItem(0)  # 0 = olMailItem

    # Destinatários
    if isinstance(to_recipients, (list, tuple)):
        mail.To = ";".join(to_recipients)
    else:
        mail.To = to_recipients

    # Cc
    if cc_recipients:
        if isinstance(cc_recipients, (list, tuple)):
            mail.CC = ";".join(cc_recipients)
        else:
            mail.CC = cc_recipients

    # Assunto e corpo
    mail.Subject = subject
    mail.HTMLBody = body_html

    # Define o remetente do grupo, se fornecido
    if sender_group:
        mail.SentOnBehalfOfName = sender_group

    # Mostrar antes de enviar
    if display_first:
        mail.Display()
    else:
        mail.Send()
        print("E-mail colocado na Caixa de Saída.")
        try:
            outlook.GetNamespace("MAPI").SendAndReceive(False)
            print("E-mail enviado com sucesso (forçado).")
        except Exception as e:
            print("Não consegui forçar envio imediato, mas está na Caixa de Saída:", e)
        time.sleep(3)


if __name__ == "__main__":
    to_list = [
        "andre.melo@petronect.com.br",
        "carla.castro@petronect.com.br",
        "wagner.barcelos@petronect.com.br",
        "patricia.duarte@petronect.com.br",
        "barbara.lima@petronect.com.br",
        "andre.castanheira@petronect.com.br",
        "evelyn.pereira@petronect.com.br",
        "auricelio.silva@petronect.com.br",
        "marcele.gomes@petronect.com.br",
        "emanuele.lima@petronect.com.br",
        "jeanina.silva@petronect.com.br",
        "ludemberg.freires@petronect.com.br",
        "gabriella.divino@petronect.com.br",
        "clarissa.silveira@petronect.com.br",
        "luiza.faria@petronect.com.br",
        "catia.duarte@petronect.com.br",
        "marcia.krawczuk@petronect.com.br",
        "luciana.silva@petronect.com.br",
        "jade.fellows@petronect.com.br",
        "leticia.flima@petronect.com.br",
        "samuel.fernandes@petronect.com.br",
        "tania.souza@petronect.com.br",
        "hete.santos@petronect.com.br"
    ]

    cc_list = ["reportnect@petronect.com.br"]
    assunto = "Lembrete - Prestação de Contas dos Cartões Corporativos"

    corpo_html = """
    <html>
    <body>
        <p>Olá!<br><br>
        Tudo bem?<br><br>
        Esta mensagem é um lembrete para verificar se já foram registrados as compras efetuadas pela sua equipe nos Cartões Corporativos do mês.<br><br>
        Caso já tenham sido registrados, desconsidere este e-mail. Caso contrário, solicitamos que faça a inserção dos dados na planilha.<br><br>
        Link para acessar a planilha e arquivar as notas fiscais: 
        <a href='https://petronect.sharepoint.com/:f:/s/DrivesCompartilhados/Eh-b1fpOb51LlMD6pNebi0UBfHmqi2gE5nBnoUMKzFzing?e=cJhhqy'>Contas a pagar (Cartões)</a>.<br><br>

        Lembrando que esta atualização deve ser feita <b>semanalmente</b>, sempre que uma nova compra for realizada, e que a nota fiscal correspondente seja faturada em nome da <b>Procurement Negócios Eletrônicos S.A</b> e anexada na pasta.<br><br>

        <b>[IMPORTANTE]:</b> ANEXAR NA PASTA A NOTA FISCAL E PREENCHER A PLANILHA COM OS DADOS DA COMPRA.<br><br>

        <b>[IMPORTANTE]:</b> Toda sexta-feira de cada semana, o financeiro irá disponibilizar na pasta de cada cartão os extratos para conferências, preenchimento da planilha e anexo das notas fiscais.<br><br>

        <b>[LEMBRETE]:</b> Esta mensagem é automática, por favor, não responda.<br><br>

        Em caso de dúvidas, entre em contato com 
        <a href='mailto:marcele.gomes@petronect.com.br'>marcele.gomes@petronect.com.br</a>.<br><br>
        
    </body>
    </html>
    """

    sender_group = "reportnect@petronect.com.br"  # grupo de email

    try:
        send_email(to_list, assunto, corpo_html, cc_recipients=cc_list, sender_group=sender_group, display_first=False)
    except Exception as exc:
        print("Erro ao tentar enviar:", exc)
    finally:
        try:
            pythoncom.CoUninitialize()
        except Exception:
            pass
