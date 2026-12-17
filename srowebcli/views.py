import logging
import os.path
import smtplib
from ldap3 import Server, Connection, ALL, SUBTREE
import requests
from django.shortcuts import render, redirect, get_object_or_404
import datetime
import time
from django.utils.cache import _not_modified
from selenium import webdriver
from selenium.webdriver import Keys
from selenium.webdriver.chrome.service import Service
from selenium.webdriver.common.by import By
from selenium.webdriver.support.select import Select
from selenium.webdriver.chrome.options import Options
from openpyxl import load_workbook
from django.contrib import messages
from django.core.files.storage import FileSystemStorage
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC
from fake_useragent import UserAgent

# Create your views here.
def imprimir_loec(request):
    matricula = request.POST.get('matricula')
    senha = request.POST.get('senha')
    contador = 0
    ua = UserAgent()
    headers = {'User-Agent': ua.random}
    # nome_planilha = request.POST.get('nome_planilha')
    if request.POST.get('nome_planilha') == '':
        return render(request, 'imprimir_loec.html')
    nome_planilha = request.FILES['nome_planilha']

    # nome_planilha = 'C:\\Users\\84195665\\Desktop\\RUAS CEE BELO HORIZONTE - GERAR ETIQUETA LOEC AUTOMÁTICA_1.08_BOTÃO_GERAR_LOEC_IMPRESSÃO_AUTOMÁTICA_DIRECIONAMENTO.XLSM'
    distrito = request.POST.get('distrito') + ' A'


    data_atual = datetime.date.today()


    if int(data_atual.day) < 9:
        dia = "0" + str(data_atual.day)
    else:
        dia = str(data_atual.day)

    if int(data_atual.month) < 9:
        mes = "0" + str(data_atual.month)
    else:
        mes = str(data_atual.month)

    #abaPlanilha = dia + '-' + mes + '-' + str(data_atual.year)

    try:

        WORKBOOK, WORKSHEET = nome_planilha, 'Plan1'

        wb = load_workbook(WORKBOOK)
        

        linha = 1
        #linhaEndereco = 2
        # numLinhas = wb[WORKSHEET].max_row
        objeto = wb[WORKSHEET]['B' + str(linha)].value
        cep = wb[WORKSHEET]['R' + str(linha)].value
        #enderecoColunaN = wb[WORKSHEET]['N' + str(linhaEndereco)].value
        #enderecoColunaC = wb[WORKSHEET]['E' + str(linha)].value
        numero = wb[WORKSHEET]['C1'].value
        options = Options()
       
        # MODO HEADLESS - Oculta o navegador
        # options.add_argument('--headless')
        
        # Opções para suprimir erros SSL e logs desnecessários
        options.add_argument('--log-level=3')  # Suprime logs INFO, WARNING e ERROR
        options.add_argument('--disable-logging')  # Desabilita logging
        options.add_argument('--disable-extensions')  # Desabilita extensões
        options.add_argument('--no-sandbox')  # Desabilita sandbox (ajuda com SSL)
        options.add_argument('--disable-dev-shm-usage')  # Supera problemas de recursos limitados
        options.add_argument('--disable-gpu')  # Desabilita GPU (pode ajudar)
        options.add_argument('--ignore-certificate-errors')  # Ignora erros de certificado
        options.add_argument('--ignore-ssl-errors')  # Ignora erros SSL
        options.add_argument('--allow-running-insecure-content')  # Permite conteúdo inseguro
        options.add_argument('--disable-web-security')  # Desabilita segurança web
        #options.add_argument('--silent')  # Execução silenciosa
        
        # Opções adicionais para modo headless
        options.add_argument('--disable-blink-features=AutomationControlled')  # Evita detecção de automação
        options.add_argument('--no-first-run')  # Não executa configuração inicial
        options.add_argument('--disable-background-timer-throttling')  # Melhora performance
        options.add_argument('--disable-backgrounding-occluded-windows')
        options.add_argument('--disable-renderer-backgrounding')
        options.add_argument('--window-size=1920,1080')  # Define tamanho da janela virtual

        # Para suprimir ainda mais logs, você pode usar:
        options.add_experimental_option('excludeSwitches', ['enable-logging'])
        options.add_experimental_option('useAutomationExtension', False)
        
        # Remove "Chrome is being controlled by automated test software" 
        options.add_experimental_option("excludeSwitches", ["enable-automation"])
        options.add_experimental_option('useAutomationExtension', False)
        
        options.binary_location = "D:\\ProjetosNovos\\srowebcli\\chrome-win64\\chrome.exe"
        service = Service(
            executable_path='D:\\ProjetosNovos\\srowebcli\\chromedriver-win64\\chromedriver.exe')
        # navegador = webdriver.Firefox()
        
        navegador = webdriver.Chrome(service=service, options=options)

        navegador.get("https://sroweb.correios.com.br/app/index.php")

        elemento_id = WebDriverWait(navegador, 10).until(
            EC.element_to_be_clickable((By.ID, 'username'))
        )
        elemento_id.send_keys(matricula)

        elemento_passwd = WebDriverWait(navegador, 10).until(
            EC.element_to_be_clickable((By.ID, 'password'))
        )
        elemento_passwd.send_keys(senha)
        elemento_0 = WebDriverWait(navegador, 10).until(
            EC.element_to_be_clickable(
                (By.XPATH, '/html/body/main/div[1]/div/section/section/div/div/form/div/div[2]/button'))
        )
        elemento_0.click()

        # navegador.find_element(By.XPATH, '/html/body/main/div[1]/div/section/section/div/div/form/div/div[2]/button').click()

        time.sleep(1)

        navegador.get("https://sroweb.correios.com.br/app/entregaexterna/lancamento/index.php")



        # navegador.find_element(By.XPATH, '/html/body/section/div[2]/a[2]').click()
        #navegador.find_element(By.XPATH, '/html/body/section/div[2]/div[2]/a[2]').click()

        elemento_4 = WebDriverWait(navegador, 10).until(
            EC.presence_of_element_located((By.XPATH, "(//input[@type='radio'])[2]"))
        )
        elemento_4.click()

        time.sleep(1)
        elemento_4.send_keys(Keys.TAB)


        elemento_5 = WebDriverWait(navegador, 10).until(
            EC.element_to_be_clickable((By.XPATH, "//div[@class='controle']//select[1]"))
        )
        elemento_5.click()

        elemento_5.send_keys(Keys.TAB)
        
        #classControle = WebDriverWait(navegador, 10).until(
        #    EC.presence_of_element_located((By.CLASS_NAME, "controle"))
        #)

        #distrito = str(distrito).strip()

        try:
            elemento_distrito = WebDriverWait(navegador, 10).until(
                EC.visibility_of_element_located((By.ID, 'selDistrito'))
            )
            
            select_distrito = Select(elemento_distrito)
            opcoes_disponiveis = [option.get_attribute('value') for option in select_distrito.options]
            
            if distrito in opcoes_disponiveis:
                select_distrito.select_by_value(distrito)

                
        except TimeoutException:
            print("erro tempo")
        except NoSuchElementException:
            print("erro elemento")
        except Exception as e:
            print(f"{e}")
 
        time.sleep(1)

        while objeto != None:
            
            elemento_objeto = WebDriverWait(navegador, 10).until(
                EC.presence_of_element_located((By.ID, 'txtObjeto'))
            )           
            elemento_objeto.clear()

            elemento_objeto.send_keys(objeto)
            elemento_objeto.send_keys(Keys.ENTER)

            #time.sleep(1)
            #elemento_objeto.send_keys(Keys.TAB) Tirei para não dar erro
            time.sleep(2)
            valor_objeto = elemento_objeto.get_attribute("value")
            if valor_objeto:
                #elemento_logradouro.click()
                try:
                    # Verifica se o modal está presente (sem esperar muito)

                    elementos = navegador.find_elements(By.XPATH, '//*[@id="btnModalRemetente"]')
                    
                    if elementos and elementos[0].is_displayed():
                        # Se o elemento existe e está visível, aguarda ser clicável
                        elemento_remetente = WebDriverWait(navegador, 5).until(
                            EC.element_to_be_clickable((By.XPATH, '//*[@id="btnModalRemetente"]'))
                        )
                        elemento_remetente.click()
                  
                except (TimeoutException, NoSuchElementException) as e:
                    print(f"Botão de remetente não encontrado: {e}")
                except Exception as e:
                    print(f"Erro ao clicar no remetente: {e}")

                try:
                    
                    elemento_logradouro = WebDriverWait(navegador, 10).until(
                        EC.presence_of_element_located((By.ID, "txtLogradouro"))
                    )
                    valor = elemento_logradouro.get_attribute("value")

                    if valor :
                        elemento_numero = WebDriverWait(navegador, 10).until(
                                EC.element_to_be_clickable((By.XPATH, '//*[@id="txtNumero"]'))
                            )
                        numero_do_elemento = elemento_numero.get_attribute("value")

                        # Clica, seleciona tudo, apaga e insere o novo número
                        if not numero_do_elemento:
                            elemento_numero.click()

                            elemento_numero1 = WebDriverWait(navegador, 10).until(
                                EC.element_to_be_clickable((By.XPATH, '//*[@id="txtNumero"]'))
                            )
                            elemento_numero1.send_keys(Keys.CONTROL + 'a')  # Seleciona tudo

                            elemento_numero2 = WebDriverWait(navegador, 10).until(
                                EC.element_to_be_clickable((By.XPATH, '//*[@id="txtNumero"]'))
                            )
                            elemento_numero2.send_keys(Keys.DELETE)  # Apaga

                            elemento_numero3 = WebDriverWait(navegador, 10).until(
                                EC.element_to_be_clickable((By.XPATH, '//*[@id="txtNumero"]'))
                            )
                            elemento_numero3.send_keys(numero)
                        elif numero_do_elemento != 'S/N':
                            if int(numero_do_elemento) != int(numero):
                                elemento_numero.click()

                                elemento_numero1 = WebDriverWait(navegador, 10).until(
                                    EC.element_to_be_clickable((By.XPATH, '//*[@id="txtNumero"]'))
                                )
                                elemento_numero1.send_keys(Keys.CONTROL + 'a')  # Seleciona tudo

                                elemento_numero2 = WebDriverWait(navegador, 10).until(
                                    EC.element_to_be_clickable((By.XPATH, '//*[@id="txtNumero"]'))
                                )
                                elemento_numero2.send_keys(Keys.DELETE)  # Apaga

                                elemento_numero3 = WebDriverWait(navegador, 10).until(
                                    EC.element_to_be_clickable((By.XPATH, '//*[@id="txtNumero"]'))
                                )
                                elemento_numero3.send_keys(numero)
                        #elemento_numero4 = WebDriverWait(navegador, 10).until(
                        #    EC.element_to_be_clickable((By.XPATH, "(//label[text()='Número(F6):']/following::input)[1]"))
                        #)
                        #elemento_numero4.send_keys(Keys.ENTER)
                        #elemento_numero_c = WebDriverWait(navegador, 10).until(
                        #EC.element_to_be_clickable((By.ID, "txtComplemento"))
                        #)
                        #elemento_numero_c.send_keys(Keys.ENTER)
                        elemento_incluir = WebDriverWait(navegador, 10).until(
                            EC.element_to_be_clickable((By.XPATH, "//button[text()='Incluir Objeto']"))
                        )
                        elemento_incluir.click()
                        time.sleep(4)
     

                    else:


                        elemento_numero = WebDriverWait(navegador, 10).until(
                            EC.element_to_be_clickable((By.XPATH, '//*[@id="txtNumero"]'))
                        )                    
                        numero_do_elemento = elemento_numero.get_attribute("value")
                        
                        # Clica, seleciona tudo, apaga e insere o novo número

                        if valor and not numero_do_elemento:
                            elemento_numero.click()

                            elemento_numero1 = WebDriverWait(navegador, 10).until(
                                EC.element_to_be_clickable((By.XPATH, '//*[@id="txtNumero"]'))
                            )
                            elemento_numero1.send_keys(Keys.CONTROL + 'a')  # Seleciona tudo

                            elemento_numero2 = WebDriverWait(navegador, 10).until(
                                EC.element_to_be_clickable((By.XPATH, '//*[@id="txtNumero"]'))
                            )
                            elemento_numero2.send_keys(Keys.DELETE)  # Apaga

                            elemento_numero3 = WebDriverWait(navegador, 10).until(
                                EC.element_to_be_clickable((By.XPATH, '//*[@id="txtNumero"]'))
                            )
                            elemento_numero3.send_keys(numero)
                            elemento_incluir = WebDriverWait(navegador, 10).until(
                                EC.element_to_be_clickable((By.XPATH, "//button[text()='Incluir Objeto']"))
                            )
                            elemento_incluir.click()
                            time.sleep(4)

                        elif valor and numero_do_elemento != 'S/N':
                            if int(numero_do_elemento) != int(numero) :

                                elemento_numero.click()

                                elemento_numero1 = WebDriverWait(navegador, 10).until(
                                    EC.element_to_be_clickable((By.XPATH, "(//label[text()='Número(F6):']/following::input)[1]"))
                                )
                                elemento_numero1.send_keys(Keys.CONTROL + 'a')  # Seleciona tudo

                                elemento_numero2 = WebDriverWait(navegador, 10).until(
                                    EC.element_to_be_clickable((By.XPATH, "(//label[text()='Número(F6):']/following::input)[1]"))
                                )
                                elemento_numero2.send_keys(Keys.DELETE)  # Apaga

                                elemento_numero3 = WebDriverWait(navegador, 10).until(
                                    EC.element_to_be_clickable((By.XPATH, "(//label[text()='Número(F6):']/following::input)[1]"))
                                )
                                elemento_numero3.send_keys(numero)

                                elemento_incluir = WebDriverWait(navegador, 10).until(
                                    EC.element_to_be_clickable((By.XPATH, "//button[text()='Incluir Objeto']"))
                                )
                                elemento_incluir.click()
                                time.sleep(4)

                except TimeoutException:
                    print(f'Objeto {objeto} não inserido')
                except Exception as e:
                    print(f"{e}")

            
            linha += 1
            objeto = wb[WORKSHEET]['B' + str(linha)].value
            
            #enderecoColunaC = wb[WORKSHEET]['E' + str(linha)].value
           
        navegador.quit()
        messages.success(request, 'Objetos inseridos com sucesso')
        return render(request, 'imprimir_loec.html')
    except:
        messages.error(request, 'Não foi possível imprimir a LOEC com os dados informados')
        return render(request, 'imprimir_loec.html')
    # return (request, 'imprimir_loec.html')


def pagina_para_impressao(request):
    return render(request, 'imprimir_loec.html')


def index(request):
    return render(request, 'index.html')



def login(request):
    usuario = request.POST.get('usuario')
    senha = request.POST.get('senha')
    # Chama a função para gerar o token
    #token = gerar_token()

    #url = f'https://api.correios.com.br/ldap/v1/autentica/correiosnet'
    #headers = {
    #    "Content-Type": "application/json",
    #    "Accept": "application/json",
    #    "CharSet": "UTF-8",
    #    "Authorization": f"Bearer {token}"
    #}
    #data = {
    #    'login': usuario,
    #    'senha': senha
    #}
    #response = requests.post(url, headers=headers, json=data)
    #dados = response.json()
    ous = ['MG', 'ES', 'SC']

    ldap_server = 'ldap://correiosnet.int'
    ldap_username = 'correiosnet\\' + str(usuario)
    ldap_password = senha
    matriculaUsuario = usuario
    server = Server(ldap_server, get_info=ALL)
    conn = Connection(server, user=ldap_username, password=ldap_password)
    try:
        if conn.bind():


            for uf in ous:
                search_base = f'OU=Usuarios,OU={uf},OU=ECT,DC=correiosnet,DC=int'
                conn.search(
                    search_base=search_base,
                    search_filter='(&(objectClass=user)(objectCategory=person)(sAMAccountName={}))'.format(matriculaUsuario),
                    search_scope=SUBTREE,
                    attributes=['*']
                )

            #conn.search(search_base='OU=Usuarios,OU=MG,OU=ECT,DC=correiosnet,DC=int',
            #          search_filter='(&(objectClass=user)(objectCategory=person)(sAMAccountName={}))'.format(
            #              matriculaUsuario),
            #          search_scope=SUBTREE,
            #          attributes=['*'])


                if conn.entries:
                    #print(conn.entries)
                    # print("Informações dos usuários:")
                    for entry in conn.entries:
                        
                        #request.session['member_id'] = usuario
                        #request.session["name"] = dados.get('nome')
                        #request.session['email'] = dados.get('email')

                        

                        valor_str = entry.extensionAttribute11[0][:8]  # pega os 8 primeiros caracteres da primeira string
                        lotacao = int(valor_str)  # converte para inteiro
                        request.session["mcu"] = lotacao

                        #print(f'lotação mcu: {lotacao}')
                        #if usuario == '84195665' or usuario == '84207744' or usuario == '84228458' or usuario == '84188570':
                        #    request.session["department"] = ''
                        #else:
                        #request.session["department"] = dados.get('se')
                        #print("Especialização:", entry.especializacao)
                        # print("Endereço de e-mail:", entry.mail)
                        #print(entry.extensionAttribute7)
                        nome = entry.cn
                        email = entry.mail
                        department = entry.extensionAttribute7
                        #print(f'SE: {department}')
                        request.session["name"] = str(nome)
                        request.session["email"] = str(email)

                    #print(request.session['email'])
                    #nome = entry.cn
                    request.session['member_id'] = usuario
                    logging.basicConfig(filename='srowebcli.log', encoding='utf-8', level=logging.DEBUG, filemode='a',
                                  format='%(asctime)s - %(levelname)s - %(message)s')
                    logger = logging.getLogger(__name__)
                    logger.info(
                    f'Usuário {usuario}, efetuou login no Induction Robot System')

                    messages.success(request, 'Logado com sucesso')
                    return redirect('pagina_para_impressao')
                    
    except:
        conn.unbind()
        messages.error(request, 'Usuário ou senha inválidos')
        return redirect('index')

    conn.unbind()
    messages.error(request, 'Usuário ou senha inválidos')
    return redirect('index')

    #if response.status_code == 200:
    #    # Adicionei a senha para teste SROWeb
    #    request.session['member_id'] = usuario
    #    request.session["name"] = dados.get('nome')
    #    request.session['email'] = dados.get('email')

    #    request.session['mcu'] = int(dados.get('mcu'))

    #    if usuario == '84195665' or usuario == '84207744' or usuario == '84228458' or usuario == '84188570':
    #        request.session["department"] = ''
    #   else:
    #        request.session["department"] = dados.get('se')

    #    logging.basicConfig(filename='sroOperacionalWeb.log', encoding='utf-8', level=logging.DEBUG,
    #                        filemode='a',
    #                        format='%(asctime)s - %(levelname)s - %(message)s')
    #    logger = logging.getLogger(__name__)
    #    logger.info(
    #        f'Usuário {usuario}, efetuou login no sistema Desapega')

    #    messages.success(request, 'Logado com sucesso')
    #    return redirect('paginaInicial')
    #else:
    #    messages.error(request, 'Usuário ou senha inválidos')
    #   return render(request, 'index.html', {'usuario': usuario})



def logout(request):
    try:
        del request.session["member_id"]
        del request.session["name"]
        # del request.session["email"]
        del request.session["deparment"]
        del request.session["url"]
    except KeyError:
        pass

    return redirect('index')
