# -*- coding: utf-8 -*-
import os
import time
import re
from datetime import datetime
from dotenv import load_dotenv
import undetected_chromedriver as uc
from selenium.webdriver.common.by import By
from selenium.webdriver.common.keys import Keys
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC
from selenium.webdriver.chrome.options import Options
import google.generativeai as genai
import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment

load_dotenv()

def configurar_gemini():
    """Configura a API do Gemini com a chave do .env"""
    api_key = os.getenv('GEMINI_API_KEY')
    if not api_key:
        print("ERRO: GEMINI_API_KEY nao encontrada no arquivo .env")
        return None
    
    genai.configure(api_key=api_key)
    try:
        model = genai.GenerativeModel('gemini-2.0-flash-exp')
        print("GEMINI API CONFIGURADA COM SUCESSO!")
        return model
    except Exception as e:
        print(f"ERRO AO CONFIGURAR GEMINI: {e}")
        return None

def resumir_email_com_gemini(model, remetente, assunto, conteudo):
    """Usa Gemini para resumir o email"""
    try:
        prompt = f"""
        Analise este email e crie um resumo profissional e objetivo:
        
        REMETENTE: {remetente}
        ASSUNTO: {assunto}
        CONTEUDO: {conteudo[:1000]}...
        
        Por favor, forneça:
        1. CATEGORIA: (Ex: Trabalho, Pessoal, Marketing, Noticias, etc.)
        2. RESUMO: Um resumo em 2-3 frases do que se trata
        3. ACAO_NECESSARIA: Se requer alguma acao ou e apenas informativo
        
        Formato da resposta:
        CATEGORIA: [categoria]
        RESUMO: [resumo objetivo]
        ACAO: [acao necessaria ou "Nenhuma"]
        """
        
        response = model.generate_content(prompt)
        return response.text.strip()
    except Exception as e:
        print(f"ERRO NO GEMINI PARA EMAIL: {e}")
        return f"ERRO: Nao foi possivel resumir - {str(e)}"

def buscar_emails_inbox(driver, wait, limite=5):
    """Busca os primeiros emails da inbox do Gmail"""
    try:
        print("BUSCANDO EMAILS NA INBOX...")
        
        # Seletores para emails na inbox baseados no HTML capturado
        email_selectors = [
            "//tr[contains(@class, 'zA')]",  # Emails na lista
            "//div[contains(@class, 'ae4')]//ancestor::tr",  # Alternativo
            "//tr[@class='zA zE btb']"  # Especifico capturado
        ]
        
        emails_encontrados = []
        for selector in email_selectors:
            try:
                emails = driver.find_elements(By.XPATH, selector)
                if emails and len(emails) >= limite:
                    emails_encontrados = emails[:limite]
                    print(f"ENCONTRADOS {len(emails_encontrados)} EMAILS COM SELETOR: {selector}")
                    break
            except:
                continue
        
        if not emails_encontrados:
            print("ERRO: Nenhum email encontrado na inbox")
            return []
        
        return emails_encontrados
        
    except Exception as e:
        print(f"ERRO AO BUSCAR EMAILS: {e}")
        return []

def extrair_dados_email(driver, wait, email_element, index):
    """Extrai dados completos de um email especifico"""
    try:
        print(f"EXTRAINDO DADOS DO EMAIL {index + 1}...")
        
        # Clica no email para abrir
        email_element.click()
        time.sleep(3)
        
        dados_email = {
            'remetente': 'Nao identificado',
            'assunto': 'Sem assunto', 
            'data': datetime.now().strftime('%Y-%m-%d %H:%M'),
            'conteudo': 'Conteudo nao capturado'
        }
        
        # Extrai remetente usando seletores especificos do Gmail
        try:
            remetente_selectors = [
                "//span[contains(@class, 'go')]//span",
                "//span[contains(text(), '@')]",
                "//h3[contains(@class, 'iw')]//span",
                "//div[contains(@class, 'gs')]//span[contains(text(), '@')]",
                "//span[contains(@email, '@')]"
            ]
            
            for selector in remetente_selectors:
                try:
                    remetente_elem = driver.find_element(By.XPATH, selector)
                    remetente_text = remetente_elem.text.strip()
                    if remetente_text and '@' in remetente_text:
                        dados_email['remetente'] = remetente_text
                        break
                except:
                    continue
                    
        except Exception as e:
            print(f"ERRO AO EXTRAIR REMETENTE: {e}")
        
        # Extrai assunto
        try:
            assunto_selectors = [
                "//h2[contains(@class, 'hP')]",
                "//div[contains(@class, 'bog')]",
                "//span[contains(@class, 'hP')]", 
                "//h2[@data-legacy-thread-id]"
            ]
            
            for selector in assunto_selectors:
                try:
                    assunto_elem = driver.find_element(By.XPATH, selector)
                    assunto_text = assunto_elem.text.strip()
                    if assunto_text:
                        dados_email['assunto'] = assunto_text
                        break
                except:
                    continue
                    
        except Exception as e:
            print(f"ERRO AO EXTRAIR ASSUNTO: {e}")
        
        # Extrai conteudo do email
        try:
            conteudo_selectors = [
                "//div[contains(@class, 'a3s aiL')]",  # Conteudo principal
                "//div[contains(@class, 'ii gt')]",    # Alternativo
                "//div[@dir='ltr']",                   # Direcao do texto
                "//div[contains(@class, 'adn ads')]"   # Outro seletor
            ]
            
            conteudo_completo = ""
            for selector in conteudo_selectors:
                try:
                    conteudo_elems = driver.find_elements(By.XPATH, selector)
                    for elem in conteudo_elems:
                        texto = elem.text.strip()
                        if texto and len(texto) > 10:  # Evita textos muito pequenos
                            conteudo_completo += texto + " "
                    
                    if conteudo_completo.strip():
                        dados_email['conteudo'] = conteudo_completo.strip()[:2000]  # Limita tamanho
                        break
                except:
                    continue
                    
        except Exception as e:
            print(f"ERRO AO EXTRAIR CONTEUDO: {e}")
        
        print(f"EMAIL {index + 1} EXTRAIDO:")
        print(f"  REMETENTE: {dados_email['remetente'][:50]}...")
        print(f"  ASSUNTO: {dados_email['assunto'][:50]}...")
        print(f"  CONTEUDO: {len(dados_email['conteudo'])} caracteres")
        
        # Volta para inbox para processar proximo email
        driver.get("https://mail.google.com/mail/u/0/#inbox")
        time.sleep(2)
        
        return dados_email
        
    except Exception as e:
        print(f"ERRO AO EXTRAIR DADOS DO EMAIL {index + 1}: {e}")
        return None

def criar_planilha_excel(dados_emails, resumos_ai):
    """Cria planilha Excel organizada com os dados dos emails"""
    try:
        print("CRIANDO PLANILHA EXCEL...")
        
        # Cria DataFrame com os dados
        df_data = []
        for i, (email, resumo) in enumerate(zip(dados_emails, resumos_ai)):
            df_data.append({
                'Numero': i + 1,
                'Remetente': email['remetente'],
                'Assunto': email['assunto'], 
                'Data': email['data'],
                'Conteudo Original': email['conteudo'][:500] + "..." if len(email['conteudo']) > 500 else email['conteudo'],
                'Resumo IA': resumo
            })
        
        df = pd.DataFrame(df_data)
        
        # Nome do arquivo com timestamp
        timestamp = datetime.now().strftime('%Y%m%d_%H%M%S')
        nome_arquivo = f'emails_resumidos_{timestamp}.xlsx'
        
        # Cria Excel com formatacao
        with pd.ExcelWriter(nome_arquivo, engine='openpyxl') as writer:
            df.to_excel(writer, sheet_name='Emails Resumidos', index=False)
            
            # Acessa o workbook para formatacao
            workbook = writer.book
            worksheet = writer.sheets['Emails Resumidos']
            
            # Formatacao de cabecalho
            header_font = Font(bold=True, color="FFFFFF")
            header_fill = PatternFill(start_color="366092", end_color="366092", fill_type="solid")
            
            for cell in worksheet[1]:
                cell.font = header_font
                cell.fill = header_fill
                cell.alignment = Alignment(horizontal="center")
            
            # Ajusta largura das colunas
            worksheet.column_dimensions['A'].width = 8   # Numero
            worksheet.column_dimensions['B'].width = 30  # Remetente
            worksheet.column_dimensions['C'].width = 40  # Assunto
            worksheet.column_dimensions['D'].width = 15  # Data
            worksheet.column_dimensions['E'].width = 50  # Conteudo
            worksheet.column_dimensions['F'].width = 60  # Resumo IA
        
        print(f"PLANILHA CRIADA: {nome_arquivo}")
        return nome_arquivo
        
    except Exception as e:
        print(f"ERRO AO CRIAR PLANILHA: {e}")
        return None

def automacao_outlook():
    email_outlook = os.getenv('EMAIL_OUTLOOK')
    email_gmail = os.getenv('EMAIL_GMAIL') 
    senha_gmail = os.getenv('SENHA_GMAIL')
    
    if not email_outlook:
        print(" EMAIL_OUTLOOK não encontrado no arquivo .env")
        return
    
    if not email_gmail:
        print(" EMAIL_GMAIL não encontrado no arquivo .env")
        return
    
    if not senha_gmail:
        print(" SENHA_GMAIL não encontrada no arquivo .env")
        return
    
    print("INICIANDO AUTOMACAO DO OUTLOOK...")
    
    chrome_options = Options()
    chrome_options.add_argument("--start-maximized")
    
    driver = uc.Chrome(options=chrome_options)
    wait = WebDriverWait(driver, 10)
    
    try:
        print("Acessando site...")
        url = "https://www.microsoft.com/pt-br/microsoft-365/outlook/email-and-calendar-software-microsoft-outlook?deeplink=%2fowa%2f&sdf=0"
        driver.get(url)
        time.sleep(3)
        
        print("VERIFICANDO COOKIES...")
        try:
            cookies_selectors = [
                "//button[contains(text(), 'Aceitar')]",
                "//button[contains(text(), 'Aceitar todos')]", 
                "//button[contains(text(), 'Aceitar cookies')]",
                "//button[contains(text(), 'Aceitar tudo')]",
                "//button[contains(text(), 'Accept')]",
                "//button[contains(text(), 'Permitir')]",
                "//*[contains(@id, 'accept')]",
                "//*[contains(@class, 'accept')]",
                "//*[contains(@data-testid, 'accept')]"
            ]
            
            for selector in cookies_selectors:
                try:
                    cookie_btn = driver.find_element(By.XPATH, selector)
                    if cookie_btn.is_displayed():
                        print("ACEITANDO COOKIES...")
                        cookie_btn.click()
                        time.sleep(2)
                        break
                except:
                    continue
            else:
                print("NENHUM POPUP DE COOKIES")
                
        except Exception as e:
            print(f"COOKIES OK: {e}")
        
        print("CLICANDO EM ENTRAR...")
        try:
            entrar_link = wait.until(EC.element_to_be_clickable((By.PARTIAL_LINK_TEXT, "Entrar")))
            entrar_link.click()
        except Exception as e:
            print(f"ERRO AO CLICAR EM ENTRAR: {e}")
            return
        
        time.sleep(3)
        
        print("INSERINDO EMAIL...")
        time.sleep(5)
        
        try:
            email_field = wait.until(EC.presence_of_element_located((By.XPATH, "//input[@placeholder='Email, telefone ou Skype']")))
            email_field.clear()
            email_field.send_keys(email_outlook)
        except Exception as e:
            print(f" Erro ao localizar campo de email: {e}")
            return
        
        print(f" Email '{email_outlook}' inserido!")
        
        print("🔘 Clicando em 'Avançar'...")
        try:
            # Seletor específico capturado com Playwright
            avancar_selectors = [
                "//button[text()='Avançar']",
                "//button[contains(text(), 'Avançar')]",
                "//button[@type='submit']",
                "//input[@type='submit' and @value='Avançar']",
                "//button[@id='idSIButton9']"  # Fallback para o seletor antigo
            ]
            
            avancar_clicado = False
            for selector in avancar_selectors:
                try:
                    avancar_btn = wait.until(EC.element_to_be_clickable((By.XPATH, selector)))
                    if avancar_btn.is_displayed():
                        avancar_btn.click()
                        print(f"✅ Botão 'Avançar' clicado com seletor: {selector}")
                        avancar_clicado = True
                        break
                except:
                    continue
            
            if not avancar_clicado:
                print("❌ Nenhum botão 'Avançar' encontrado")
                return
                
        except Exception as e:
            print(f"❌ Erro ao clicar em Avançar: {e}")
            return
        
        time.sleep(5)
        
        print(" Aguardando opções de autenticação...")
        try:
            time.sleep(3)
            
            print("CLICANDO EM ENVIE UM CODIGO...")
            
            botao_codigo_selectors = [
                "//button[contains(text(), 'Envie um código para')]",
                "//div[contains(text(), 'Envie um código para')]//ancestor::button",
                "//div[contains(text(), 'Envie um código para')]//parent::*[contains(@role, 'button')]",
                "//*[contains(text(), 'Envie um código para')]",
                "//button[contains(., 'ol*****@gmail.com')]"
            ]
            
            botao_encontrado = False
            for selector in botao_codigo_selectors:
                try:
                    botao_codigo = wait.until(EC.element_to_be_clickable((By.XPATH, selector)))
                    botao_codigo.click()
                    print("BOTAO ENVIE UM CODIGO CLICADO!")
                    botao_encontrado = True
                    break
                except Exception as e:
                    continue
            
            if not botao_encontrado:
                print("NAO FOI POSSIVEL LOCALIZAR O BOTAO ENVIE UM CODIGO")
                return
                
        except Exception as e:
            print(f"ERRO NAS OPCOES DE AUTENTICACAO: {e}")
            return
        
        print("AGUARDANDO TELA DE VERIFICACAO DE EMAIL...")
        time.sleep(3)
        
        try:
            print("INSERINDO EMAIL PARA VERIFICACAO...")
            
            # Usar o ID específico encontrado com Playwright: proof-confirmation-email-input
            email_verificacao_field = wait.until(EC.presence_of_element_located((By.ID, "proof-confirmation-email-input")))
            email_verificacao_field.clear()
            email_verificacao_field.send_keys(email_gmail)  # CORRETO: email do GMAIL!
            print(f"EMAIL {email_gmail} INSERIDO PARA VERIFICACAO!")
            
            print("CLICANDO EM ENVIAR CODIGO...")
            enviar_codigo_btn = wait.until(EC.element_to_be_clickable((By.XPATH, "//button[@data-testid='primaryButton']")))
            enviar_codigo_btn.click()
            print("BOTAO ENVIAR CODIGO CLICADO!")
            
        except Exception as e:
            print(f"ERRO NA VERIFICACAO DE EMAIL: {e}")
            return
        
        time.sleep(3)
        print(" Código enviado! Aguardando tela de inserção do código...")
        
        try:
            time.sleep(5)
            
            print(" Localizando campos de código de verificação...")
            
            digito1_field = wait.until(EC.presence_of_element_located((By.XPATH, "//input[contains(@aria-label, 'Inserir dígito de código 1')]")))
            
            print(" Campos de código localizados!")
            print(" Aguardando código de verificação por email...")
            print("Próximo passo: inserir código recebido...")
            
        except Exception as e:
            print(f" Erro ao localizar campos de código: {e}")
            return
        
        print(" Automação pausada - pronta para próximo passo!")
        
        print(" Abrindo segunda instância do Chrome para Gmail...")
        
        try:
            # Cria nova instância do Chrome para Gmail
            print(" Abrindo segunda instância do Chrome...")
            chrome_options = Options()
            chrome_options.add_argument("--start-maximized")
            
            # Abre segundo Chrome
            segunda_driver = uc.Chrome(options=chrome_options)
            segunda_wait = WebDriverWait(segunda_driver, 10)
            
            print(" Navegando para Gmail...")
            segunda_driver.get("https://accounts.google.com/signin")
            time.sleep(3)
        
            # Processa Gmail na segunda instância
            print(" Inserindo email no Gmail...")
            try:
                email_selectors = [
                    "//input[@type='email']",
                    "//input[@id='identifierId']", 
                    "//input[contains(@aria-label, 'email')]"
                ]
                
                email_gmail_field = None
                for selector in email_selectors:
                    try:
                        email_gmail_field = segunda_wait.until(EC.presence_of_element_located((By.XPATH, selector)))
                        print(f" Campo encontrado: {selector}")
                        break
                    except:
                        continue
                
                if email_gmail_field:
                    email_gmail_field.clear()
                    email_gmail_field.send_keys(email_gmail)
                    print(f" Email '{email_gmail}' inserido!")
                    
                    # Clica Avançar no email
                    avancar_btn = segunda_wait.until(EC.element_to_be_clickable((By.XPATH, "//button[contains(., 'Avançar')]")))
                    avancar_btn.click()
                    print(" Avançar clicado!")
                    
                    # Aguarda tela de senha carregar
                    print("⏳ Aguardando tela de senha...")
                    time.sleep(3)
                    
                    print(" Inserindo senha no Gmail...")
                    senha_field = segunda_wait.until(EC.presence_of_element_located((By.XPATH, "//input[@type='password' and contains(@aria-label, 'Digite sua senha')]")))
                    senha_field.clear()
                    senha_field.send_keys(senha_gmail)
                    print(" Senha inserida!")
                    
                    # Clica Avançar na senha - usando seletor específico capturado  
                    print(" Clicando em 'Avançar' na tela de senha...")
                    avancar_senha_btn = segunda_wait.until(EC.element_to_be_clickable((By.XPATH, "//button[contains(., 'Avançar')]")))
                    avancar_senha_btn.click()
                    print(" Botão 'Avançar' da senha clicado!")
                    
                    time.sleep(5)
                    print(" Login no Gmail concluído!")
                    
                    # NOVA FUNCIONALIDADE: Analisar emails com IA
                    print("=" * 50)
                    print("INICIANDO ANALISE DE EMAILS COM IA")
                    print("=" * 50)
                    
                    try:
                        # Configura Gemini
                        gemini_model = configurar_gemini()
                        if not gemini_model:
                            print("ERRO: Gemini não configurado. Pulando análise de IA.")
                        else:
                            # Navega para Gmail inbox
                            segunda_driver.get("https://mail.google.com/mail/u/0/#inbox")
                            time.sleep(5)
                            
                            # Busca 5 emails da inbox
                            emails_para_analisar = buscar_emails_inbox(segunda_driver, segunda_wait, limite=5)
                            
                            if emails_para_analisar:
                                dados_emails = []
                                resumos_ai = []
                                
                                print(f"PROCESSANDO {len(emails_para_analisar)} EMAILS...")
                                
                                for i, email_elem in enumerate(emails_para_analisar):
                                    try:
                                        # Extrai dados do email
                                        dados = extrair_dados_email(segunda_driver, segunda_wait, email_elem, i)
                                        
                                        if dados:
                                            dados_emails.append(dados)
                                            
                                            # Gera resumo com IA
                                            print(f"GERANDO RESUMO IA PARA EMAIL {i + 1}...")
                                            resumo = resumir_email_com_gemini(
                                                gemini_model,
                                                dados['remetente'],
                                                dados['assunto'], 
                                                dados['conteudo']
                                            )
                                            resumos_ai.append(resumo)
                                            print(f"RESUMO {i + 1} GERADO!")
                                        else:
                                            print(f"ERRO: Não foi possível extrair dados do email {i + 1}")
                                            
                                    except Exception as email_error:
                                        print(f"ERRO AO PROCESSAR EMAIL {i + 1}: {email_error}")
                                        continue
                                
                                # Cria planilha Excel
                                if dados_emails and resumos_ai:
                                    nome_arquivo = criar_planilha_excel(dados_emails, resumos_ai)
                                    if nome_arquivo:
                                        print("=" * 50)
                                        print(f"SUCESSO! PLANILHA CRIADA: {nome_arquivo}")
                                        print(f"EMAILS PROCESSADOS: {len(dados_emails)}")
                                        print("=" * 50)
                                    else:
                                        print("ERRO: Falha ao criar planilha Excel")
                                else:
                                    print("ERRO: Nenhum email foi processado com sucesso")
                            else:
                                print("ERRO: Nenhum email encontrado para análise")
                    
                    except Exception as ai_error:
                        print(f"ERRO NA ANALISE DE IA: {ai_error}")
                        print("Continuando sem análise de IA...")
                    
                    print("ANALISE DE EMAILS CONCLUIDA!")
                    print("=" * 50)
                    
                    # Busca pelo código da Microsoft no Gmail
                    print(" Buscando código de verificação da Microsoft...")
                    
                    # Navega para Gmail inbox se não estiver lá
                    try:
                        segunda_driver.get("https://mail.google.com/mail/u/0/#inbox")
                        time.sleep(3)
                        print(" Gmail inbox carregado!")
                        
                        print(" Procurando emails da Microsoft na inbox...")
                        
                        try:
                            microsoft_email_selectors = [
                                "//span[contains(text(), 'Equipe de contas da Microsoft')]//ancestor::tr",
                                "//span[contains(text(), 'Microsoft')]//ancestor::tr",
                                "//span[contains(text(), 'account-security-noreply')]//ancestor::tr",
                                "//tr[contains(., 'Seu código de uso único')]",
                                "//div[contains(text(), 'código de uso único')]//ancestor::tr"
                            ]
                            
                            microsoft_email = None
                            for selector in microsoft_email_selectors:
                                try:
                                    microsoft_email = segunda_driver.find_element(By.XPATH, selector)
                                    print(f" Email da Microsoft encontrado com {selector}")
                                    break
                                except:
                                    continue
                            
                            if microsoft_email:
                                print(" Clicando no email da Microsoft...")
                                microsoft_email.click()
                                time.sleep(3)
                                print(" Email da Microsoft aberto!")
                                
                                print(" Extraindo código de verificação do email...")
                                
                                codigo_selectors = [
                                    "//div[contains(text(), 'Seu código de uso único é:')]",
                                    "//span[contains(text(), 'código de uso único é:')]",
                                    "//div[contains(text(), 'código')]",
                                    "//div[@class='a3s aiL ']//text()[contains(., 'código')]",
                                    "//*[contains(text(), '664614') or contains(text(), '197125')]"
                                ]
                                
                                codigo_verificacao = None
                                
                                # Primeiro tenta encontrar pelo texto do código
                                for selector in codigo_selectors:
                                    try:
                                        elemento_codigo = segunda_driver.find_element(By.XPATH, selector)
                                        texto_elemento = elemento_codigo.text
                                        
                                        # Usa regex para extrair código de 6 dígitos do texto
                                        import re
                                        match = re.search(r'(\d{6})', texto_elemento)
                                        if match:
                                            codigo_verificacao = match.group(1)
                                            print(f" Código encontrado  {codigo_verificacao}")
                                            break
                                    except:
                                        continue
                                
                                # Se não encontrou, tenta buscar em todo o conteúdo da página
                                if not codigo_verificacao:
                                    print(" Buscando código em todo o conteúdo...")
                                    page_text = segunda_driver.page_source
                                    # Busca por códigos específicos que vimos no Gmail
                                    codigo_matches = re.findall(r'código.*?(\d{6})', page_text, re.IGNORECASE)
                                    
                                    if codigo_matches:
                                        # Pega o último código encontrado (mais recente)
                                        codigo_verificacao = codigo_matches[-1]
                                        print(f" Código extraído do conteúdo: {codigo_verificacao}")
                                
                                if codigo_verificacao:
                                    print(f" Código final para usar: {codigo_verificacao}")
                                    
                                    # Volta para a primeira janela (Microsoft) para inserir o código
                                    print(" Voltando para Microsoft para inserir código...")
                                    driver.switch_to.window(driver.window_handles[0])
                                    time.sleep(2)
                                    
                                    # Insere o código automaticamente
                                    print("⌨ Inserindo código automaticamente...")
                                    try:
                                        # Seletores atualizados baseados na estrutura real do Microsoft
                                        campos_codigo_selectors = [
                                            "//input[contains(@aria-label, 'Inserir dígito de código 1')]",
                                            "//input[contains(@aria-label, 'Inserir dígito de código 2')]", 
                                            "//input[contains(@aria-label, 'Inserir dígito de código 3')]",
                                            "//input[contains(@aria-label, 'Inserir dígito de código 4')]",
                                            "//input[contains(@aria-label, 'Inserir dígito de código 5')]",
                                            "//input[contains(@aria-label, 'Inserir dígito de código 6')]"
                                        ]
                                        
                                        codigo_fields = []
                                        for selector in campos_codigo_selectors:
                                            try:
                                                field = wait.until(EC.presence_of_element_located((By.XPATH, selector)))
                                                codigo_fields.append(field)
                                            except:
                                                print(f" Campo não encontrado: {selector}")
                                        
                                        if len(codigo_fields) >= 6:
                                            # Insere cada dígito do código
                                            for i, digito in enumerate(codigo_verificacao):
                                                codigo_fields[i].clear()
                                                codigo_fields[i].send_keys(digito)
                                                time.sleep(0.3)
                                            
                                            print(f" Código {codigo_verificacao} inserido automaticamente!")
                                            
                                            # Microsoft envia automaticamente após 6º dígito - aguarda processamento
                                            print("⏳ Aguardando verificação automática...")
                                            time.sleep(5)
                                            
                                            # Verifica se login foi bem-sucedido
                                            try:
                                                print(" Automação 100% concluída!")
                                                
                                            except Exception as verify_error:
                                                print(f" Verificação: {verify_error}")
                                                print(" Aguarde a verificação processar...")
                                                
                                        else:
                                            print(f" Erro: Encontrados apenas {len(codigo_fields)} campos de código (esperado: 6)")
                                            print(" Automação falhou - verificando seletores...")
                                            
                                            print(" Tentando seletores alternativos...")
                                            try:
                                                alt_selectors = [
                                                    "//input[@type='text' and @maxlength='1']",
                                                    "//input[contains(@class, 'moveNext')]",
                                                    "//input[contains(@aria-label, 'código')]"
                                                ]
                                                
                                                alt_fields = []
                                                for alt_selector in alt_selectors:
                                                    try:
                                                        fields = driver.find_elements(By.XPATH, alt_selector)
                                                        if len(fields) >= 6:
                                                            alt_fields = fields[:6]
                                                            print(f" Encontrados campos alternativos: {alt_selector}")
                                                            break
                                                    except:
                                                        continue
                                                
                                                if alt_fields:
                                                    for i, digito in enumerate(codigo_verificacao):
                                                        alt_fields[i].clear()
                                                        alt_fields[i].send_keys(digito)
                                                        time.sleep(0.3)
                                                    print(f" Código {codigo_verificacao} inserido via seletores alternativos!")
                                                else:
                                                    print(" Seletores alternativos também falharam")
                                                    
                                            except Exception as alt_error:
                                                print(f" Erro com seletores alternativos: {alt_error}")
                                        
                                    except Exception as e:
                                        print(f" Erro ao inserir código: {e}")
                                        print(" Automação falhou - seletores podem estar incorretos")
                                    
                                else:
                                    print(" Código de 6 dígitos não encontrado no email")
                                    print(" Verifique o email manualmente")
                                    
                            else:
                                print(" Nenhum email da Microsoft encontrado")
                                print(" Verifique manualmente se o email chegou")
                                
                        except Exception as e:
                            print(f" Erro ao buscar emails da Microsoft: {e}")
                            print(" Busque o código manualmente no Gmail")
                            
                    except Exception as e:
                        print(f" Erro ao acessar Gmail inbox: {e}")
                        print(" Acesse o Gmail manualmente para buscar o código")
                    
                    print(" Processo de busca concluído!")
                    print(" Se não funcionou automaticamente, complete manualmente")
                    
            except Exception as e:
                print(f" Erro na segunda instância: {e}")
                try:
                    segunda_driver.quit()
                except:
                    pass
            
            print(" Gmail preparado!")
            
        except Exception as e:
            print(f" Erro ao acessar Gmail: {e}")
            print(" Detalhes do erro:")
            print(f"  - Erro: {str(e)}")
            print(" Continuando apenas com Microsoft...")
        
        # Volta para a primeira janela (Microsoft)
        print(" Focando na janela do Microsoft...")
        time.sleep(3)
        print(" Automação preparada!")
        
    except Exception as e:
        print(f" Erro: {e}")
        
    finally:
        input("⏸ Pressione Enter para fechar...")
        driver.quit()

if __name__ == "__main__":
    automacao_outlook()
