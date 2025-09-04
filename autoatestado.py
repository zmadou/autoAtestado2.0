# autoatestado.py
import os, re, datetime, threading
from time import sleep
from openpyxl import load_workbook

from selenium import webdriver
from selenium.webdriver.common.by import By
from selenium.webdriver.common.action_chains import ActionChains
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC

class LogManager:
    def __init__(self, log_dir: str = "log"):
        self.log_dir = log_dir
        if not os.path.exists(log_dir):
            os.makedirs(log_dir)
        now = datetime.datetime.now()
        timestamp = now.strftime("%d_%m_%y__%H_%Mh")
        self.log_file = os.path.join(log_dir, f"log_{timestamp}.txt")
        with open(self.log_file, 'w', encoding='utf-8') as f:
            f.write("=== LOG DE LANÇAMENTOS DE AULAS ===\n")
            f.write(f"Arquivo criado em: {now.strftime('%d/%m/%Y %H:%M:%S')}\n")
            f.write("-" * 50 + "\n\n")
        print(f"📝 Arquivo de log criado: {self.log_file}")

    def registrar_lancamento(self, id_aluno: str, aulas_lancadas: list, status: str = "SUCESSO", observacoes: str = ""):
        timestamp = datetime.datetime.now().strftime('%d/%m/%Y %H:%M:%S')
        log_entry  = "LANÇAMENTO REGISTRADO\n"
        log_entry += f"Data/Hora: {timestamp}\n"
        log_entry += f"ID do Aluno: {id_aluno}\n"
        log_entry += f"Status: {status}\n"
        log_entry += f"Aulas Processadas: {len(aulas_lancadas)}\n"
        log_entry += f"Detalhes das Aulas: {', '.join(aulas_lancadas) if aulas_lancadas else 'Nenhuma aula processada'}\n"
        if observacoes:
            log_entry += f"Observações: {observacoes}\n"
        log_entry += "-" * 30 + "\n\n"
        try:
            with open(self.log_file, 'a', encoding='utf-8') as f:
                f.write(log_entry)
            print(f"📝 Log registrado para aluno {id_aluno}")
        except Exception as e:
            print(f"❌ Erro ao registrar no log: {e}")

    def registrar_erro(self, id_aluno: str, erro: str):
        timestamp = datetime.datetime.now().strftime('%d/%m/%Y %H:%M:%S')
        log_entry  = "ERRO REGISTRADO\n"
        log_entry += f"Data/Hora: {timestamp}\n"
        log_entry += f"ID do Aluno: {id_aluno}\n"
        log_entry += f"Erro: {erro}\n"
        log_entry += "-" * 30 + "\n\n"
        try:
            with open(self.log_file, 'a', encoding='utf-8') as f:
                f.write(log_entry)
            print(f"📝 Erro registrado para aluno {id_aluno}")
        except Exception as e:
            print(f"❌ Erro ao registrar erro no log: {e}")


class StopRequested(Exception):
    pass


def processar_atestados(user, password, status_cb=None, resume_event=None, stop_event=None, excel_path='atestados.xlsx'):
    def notify(msg: str):
        print(msg)
        if status_cb:
            try:
                status_cb(msg)
            except Exception:
                pass

    if resume_event is None:
        resume_event = threading.Event(); resume_event.set()
    if stop_event is None:
        stop_event = threading.Event()

    def check_abort():
        if stop_event.is_set():
            raise StopRequested("Parado pelo usuário")

    def wait_if_paused():
        while not resume_event.is_set():
            if stop_event.is_set():
                raise StopRequested("Parado pelo usuário")
            sleep(0.2)

    # =============== Helpers (mantendo seu estilo) ===============
    def ensure_frame():
        # garante que estamos no frame de trabalho
        driver.switch_to.default_content()
        WebDriverWait(driver, 20).until(
            EC.frame_to_be_available_and_switch_to_it((By.ID, "ptifrmtgtframe"))
        )

    def colocar_assim_aparecer(tipo, nome, conteudo, timeout=15):
        try:
            elemento = WebDriverWait(driver, timeout).until(
                EC.presence_of_element_located((tipo, nome))
            )
            driver.execute_script("document.activeElement && document.activeElement.blur();")
            elemento.clear()
            elemento.send_keys(str(conteudo))
            print("✅ Conteúdo inserido com sucesso.")
            return True
        except Exception:
            return False

    def clicar_assim_aparecer(tipo, nome, timeout=15, label=""):
        try:
            elemento = WebDriverWait(driver, timeout).until(
                EC.element_to_be_clickable((tipo, nome))
            )
            driver.execute_script("arguments[0].scrollIntoView({block:'center'});", elemento)
            try:
                elemento.click()
            except Exception:
                try:
                    ActionChains(driver).move_to_element(elemento).pause(0.05).click().perform()
                except Exception:
                    driver.execute_script("arguments[0].click();", elemento)
            if label:
                print(f"✅ Clicou: {label}")
            else:
                print("✅ Clicou com sucesso.")
            return True
        except Exception:
            if label:
                print(f"❌ Falha ao clicar: {label}")
            return False

    def clicar_voltar_lista():
        """ Clica em 'Retornar à Lista de Presença por Aluno' seguindo seu XPath e fallbacks mínimos. """
        ensure_frame()
        # 1) Seu XPath exato (mantido)
        if clicar_assim_aparecer(By.XPATH, '//*[@id="DERIVED_AA2_DERIVED_LINK10$0"]', label="Voltar lista ($0)"):
            return True
        # 2) Índice pode variar ($1..$4)
        for i in range(1, 5):
            xp = f'//*[@id="DERIVED_AA2_DERIVED_LINK10${i}"]'
            if clicar_assim_aparecer(By.XPATH, xp, label=f"Voltar lista (${i})"):
                return True
        # 3) Pelo id prefixo
        if clicar_assim_aparecer(By.XPATH, '//a[starts-with(@id,"DERIVED_AA2_DERIVED_LINK10")]', label="Voltar lista (starts-with)"):
            return True
        # 4) Por texto (PT)
        if clicar_assim_aparecer(By.XPATH, '//a[contains(normalize-space(.),"Retornar à Lista")]', label="Voltar lista (texto)"):
            return True
        # 5) JS final
        try:
            el = WebDriverWait(driver, 5).until(
                EC.presence_of_element_located((By.XPATH, '//a[contains(normalize-space(.),"Retornar à Lista")]'))
            )
            driver.execute_script("arguments[0].scrollIntoView({block:'center'}); arguments[0].click();", el)
            print("✅ Clique JS no 'Retornar à Lista'.")
            return True
        except Exception:
            print("❌ Não foi possível clicar no 'Retornar à Lista'.")
            return False

    log_manager = LogManager()

    # =============== Planilha (contar só alunos com ID) ===============
    try:
        excel = load_workbook(excel_path)
    except FileNotFoundError:
        notify(f"Planilha não encontrada: {excel_path}. Deixe 'atestados.xlsx' em uploads/ ou envie pelo botão de upload.")
        raise

    lista_atestados = excel['Plan1']  # ajuste se a aba tiver outro nome

    def linhas_com_id(ws):
        for r in ws.iter_rows(min_row=2, values_only=True):
            idv = r[1]  # coluna B
            if idv is None or str(idv).strip() == "":
                break
            yield r

    alunos = list(linhas_com_id(lista_atestados))
    total_alunos = len(alunos)

    # =============== Selenium ===============
    driver = webdriver.Chrome()
    try:
        notify("Abrindo página de login...")
        driver.get('https://senaconline-interno.sp.senac.br/psp/cs90pss/?cmd=login&languageCd=POR')

        check_abort()
        notify("Realizando login...")
        colocar_assim_aparecer(By.ID, 'userid', user)
        colocar_assim_aparecer(By.ID, 'pwd', password)
        clicar_assim_aparecer(By.XPATH, '//*[@id="login"]/div/div[1]/div[8]/input', label="Entrar")

        wait_if_paused(); check_abort()
        notify("Acessando lista de atividades por aluno...")
        clicar_assim_aparecer(By.XPATH, "//*[@id='pthnavbca_PORTAL_ROOT_OBJECT']", label="Menu")
        clicar_assim_aparecer(By.XPATH, "//*[@id='fldra_HCSR_CURRICULUM_MANAGEMENT']", label="Curriculum")
        clicar_assim_aparecer(By.XPATH, "//*[@id='fldra_HCSR_ATTENDANCE_ROSTER']", label="Attendance")
        clicar_assim_aparecer(By.XPATH, "//*[@id='crefli_HC_STDNT_ATTENDANCE_GBL']/a", label="Lista de Atividades")

        notify(f"Iniciando processamento de {total_alunos} alunos...")

        # =============== Loop de alunos (seguindo seu fluxo) ===============
        for r in alunos:
            wait_if_paused(); check_abort()

            current_id     = r[1]
            current_inicio = r[2]
            current_fim    = r[3]
            ini_txt = current_inicio.strftime('%d/%m/%Y') if hasattr(current_inicio, 'strftime') else str(current_inicio)
            fim_txt = current_fim.strftime('%d/%m/%Y') if hasattr(current_fim, 'strftime') else str(current_fim)

            notify(f"Processando aluno {current_id}...")
            aulas_processadas = []
            status_processamento = "SUCESSO"
            observacoes = ""

            try:
                ensure_frame()
                # ID
                colocar_assim_aparecer(By.XPATH, '//*[@id="OR_ATND_SRCH_EMPLID"]', current_id)
                # Pesquisar (seu XPath original + fallback comum)
                if not clicar_assim_aparecer(By.XPATH, '//*[@id="#ICSearch"]', label="Pesquisar"):
                    clicar_assim_aparecer(By.XPATH, '//*[@id="ICSearch"]', label="Pesquisar (alt)")

                ensure_frame()
                # Resultados
                WebDriverWait(driver, 20).until(EC.presence_of_element_located((By.ID, "PTSRCHRESULTS")))
                linhas = driver.find_elements(By.XPATH, '//*[@id="PTSRCHRESULTS"]/tbody/tr')

                encontrou = False
                for linha in linhas:
                    texto = linha.text.upper()
                    if "2025" in texto and "EMÉDIO" in texto:
                        link = linha.find_element(By.XPATH, ".//a")
                        driver.execute_script("arguments[0].scrollIntoView({block:'center'});", link)
                        link.click()
                        encontrou = True
                        break

                if not encontrou:
                    status_processamento = "ERRO"
                    observacoes = "Aluno não encontrado ou não possui curso EMÉDIO 2025"
                    log_manager.registrar_lancamento(current_id, aulas_processadas, status_processamento, observacoes)
                    notify(f"Aluno {current_id}: não encontrado/sem EMÉDIO 2025")
                    continue

                ensure_frame()
                # Tabela de aulas
                tabela = WebDriverWait(driver, 20).until(
                    EC.presence_of_element_located((By.XPATH, '//*[@id="STDNT_ENRL$scroll$0"]'))
                )
                linhas = tabela.find_elements(By.TAG_NAME, "tr")

                primeira_coluna_elementos = []
                for ln in linhas:
                    tds = ln.find_elements(By.TAG_NAME, "td")
                    if tds:
                        primeira_coluna_elementos.append(tds[0])

                elementos_aulas = []
                for elemento in primeira_coluna_elementos:
                    txt = elemento.text.strip()
                    if re.fullmatch(r'\d+', txt):
                        if len(txt) > 4:
                            print(f"⚠️ Pulando aula {txt} - provável FIC (>4 dígitos)")
                            aulas_processadas.append(f"Aula {txt} - Pulada (mais de 4 dígitos)")
                        else:
                            elementos_aulas.append(elemento)

                notify(f"Encontradas {len(elementos_aulas)} aulas válidas para o aluno {current_id}.")

                # =============== Loop de aulas (seu fluxo + clique robusto) ===============
                for i in range(len(elementos_aulas)):
                    wait_if_paused(); check_abort()
                    ensure_frame()

                    # Recoleta (página muda)
                    tabela = WebDriverWait(driver, 20).until(
                        EC.presence_of_element_located((By.XPATH, '//*[@id="STDNT_ENRL$scroll$0"]'))
                    )
                    linhas = tabela.find_elements(By.TAG_NAME, "tr")
                    primeira_coluna_elementos = []
                    for ln in linhas:
                        tds = ln.find_elements(By.TAG_NAME, "td")
                        if tds:
                            primeira_coluna_elementos.append(tds[0])

                    elementos_validos = []
                    for el in primeira_coluna_elementos:
                        t = el.text.strip()
                        if re.fullmatch(r'\d+', t) and len(t) <= 4:
                            elementos_validos.append(el)

                    elemento = elementos_validos[i]
                    numero_aula = elemento.text.strip()

                    # Abre a aula
                    try:
                        link = elemento.find_element(By.TAG_NAME, "a")
                        driver.execute_script("arguments[0].scrollIntoView({block:'center'});", link)
                        try:
                            link.click()
                        except Exception:
                            driver.execute_script("arguments[0].click();", link)
                        print(f"✅ Clicou no link do número da aula {i+1}: {numero_aula}")
                        sleep(1.2)
                    except Exception as e:
                        print(f"❌ Erro ao abrir a aula {numero_aula}: {e}")
                        continue

                    # Tela da aula
                    try:
                        tabela_verif = WebDriverWait(driver, 20).until(
                            EC.presence_of_element_located((By.XPATH, '//*[@id="ACE_DERIVED_AA2_"]'))
                        )
                        if "Matric" in tabela_verif.text:
                            # Pular se FIC
                            if "FIC" in tabela_verif.text:
                                print("⚠️ 'Matric' + 'FIC' — pulando aula.")
                                clicar_assim_aparecer(By.XPATH, '//*[@id="DERIVED_AA2_DERIVED_LINK10$0"]', label="Voltar lista")
                                aulas_processadas.append(f"Aula {numero_aula} - Pulada (Matric + FIC)")
                                sleep(0.8)
                                continue

                            print("✅ 'Matric' encontrado (sem FIC). Ir para aba de lançamento.")
                            clicar_assim_aparecer(By.XPATH, '//*[@id="ICTAB_1"]', label="Aba Lançamento")

                            # Datas
                            colocar_assim_aparecer(By.XPATH, '//*[@id="DIG_APR_EST_WRK_START_DT"]', ini_txt)
                            colocar_assim_aparecer(By.XPATH, '//*[@id="DIG_APR_EST_WRK_END_DT"]',   fim_txt)

                            # "Amparo Legal"
                            select_element = WebDriverWait(driver, 15).until(
                                EC.presence_of_element_located((By.XPATH, '//*[@id="DIG_APR_EST_WRK_ATTEND_REASON"]'))
                            )
                            marcou = False
                            for option in select_element.find_elements(By.TAG_NAME, 'option'):
                                if option.text.strip() == "Amparo Legal":
                                    try:
                                        option.click()
                                    except Exception:
                                        driver.execute_script("arguments[0].selected = true;", option)
                                    # dispara change
                                    try:
                                        driver.execute_script(
                                            "arguments[0].dispatchEvent(new Event('change', {bubbles:true}))",
                                            select_element
                                        )
                                    except Exception:
                                        pass
                                    print("✅ Opção 'Amparo Legal' selecionada.")
                                    marcou = True
                                    break
                            if not marcou:
                                print("❌ Não foi possível selecionar 'Amparo Legal'.")

                            # Motivo
                            colocar_assim_aparecer(By.XPATH, '//*[@id="DIG_APR_EST_WRK_REASON_DESCR"]', "0000000001")
                            print("✅ Dados inseridos com sucesso.")

                            # === SEQUÊNCIA EXATA QUE VOCÊ QUER ===
                            # Aplicar
                            ensure_frame()
                            clicar_assim_aparecer(By.XPATH, '//*[@id="DIG_APR_EST_WRK_PROCESS_BTN"]', label="Aplicar")
                            sleep(0.5)

                            # Salvar (tenta seu id, depois variação sem '#')
                            ensure_frame()
                            if not clicar_assim_aparecer(By.XPATH, '//*[@id="#ICSave"]', label="Salvar"):
                                clicar_assim_aparecer(By.XPATH, '//*[@id="ICSave"]', label="Salvar (alt)")
                            sleep(0.6)

                            # Retornar à Lista de Presença por Aluno
                            if not clicar_voltar_lista():
                                sleep(0.6)
                                clicar_voltar_lista()

                            aulas_processadas.append(f"Aula {numero_aula} - Lançamento realizado")
                            sleep(0.8)

                        else:
                            print("❌ 'Matric' NÃO encontrado — voltando.")
                            clicar_assim_aparecer(By.XPATH, '//*[@id="DERIVED_AA2_DERIVED_LINK10$0"]', label="Voltar lista")
                            aulas_processadas.append(f"Aula {numero_aula} - Não processada (sem Matric)")
                            sleep(0.8)

                    except Exception as e:
                        print(f"❌ Erro dentro da aula {numero_aula}: {e}")
                        aulas_processadas.append(f"Aula {numero_aula} - Erro: {str(e)}")
                        try:
                            clicar_voltar_lista()
                        except Exception:
                            pass

                # Registrar no log
                if aulas_processadas:
                    obs_final = f"Período: {ini_txt} a {fim_txt}"
                    if observacoes:
                        obs_final += f" | {observacoes}"
                    log_manager.registrar_lancamento(current_id, aulas_processadas, status_processamento, obs_final)
                else:
                    log_manager.registrar_lancamento(current_id, [], "SEM_AULAS", "Nenhuma aula foi encontrada para processar")

                check_abort()
                # Voltar para a tela de busca de alunos (menu → … → lista)
                driver.switch_to.default_content()
                clicar_assim_aparecer(By.XPATH, "//*[@id='pthnavbca_PORTAL_ROOT_OBJECT']", label="Menu")
                clicar_assim_aparecer(By.XPATH, "//*[@id='fldra_HCSR_CURRICULUM_MANAGEMENT']", label="Curriculum")
                clicar_assim_aparecer(By.XPATH, "//*[@id='fldra_HCSR_ATTENDANCE_ROSTER']", label="Attendance")
                clicar_assim_aparecer(By.XPATH, "//*[@id='crefli_HC_STDNT_ATTENDANCE_GBL']/a", label="Lista de Atividades")

                notify(f"Aluno {current_id} finalizado.")

            except StopRequested:
                notify("Parada solicitada. Encerrando processamento atual...")
                break
            except Exception as e:
                status_processamento = "ERRO"
                observacoes = f"Erro geral: {str(e)}"
                log_manager.registrar_erro(current_id, str(e))

        notify("🎉 Processamento concluído! Verifique a pasta 'log'.")

    except StopRequested:
        notify("Execução interrompida pelo usuário.")
    finally:
        try:
            driver.quit()
        except Exception:
            pass
