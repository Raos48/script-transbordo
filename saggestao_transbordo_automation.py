import sys
import os

# --- Bloco de Configuração de Caminhos para PyInstaller ---
if getattr(sys, 'frozen', False) and hasattr(sys, '_MEIPASS'):
    application_path_sa = os.path.dirname(sys.executable)
    bundled_browsers_path = os.path.join(sys._MEIPASS, 'ms-playwright')
    if os.path.exists(bundled_browsers_path):
        os.environ['PLAYWRIGHT_BROWSERS_PATH'] = bundled_browsers_path
        print(f"INFO (transbordo_automation): PLAYWRIGHT_BROWSERS_PATH definido para: {bundled_browsers_path}")
else:
    application_path_sa = os.path.dirname(os.path.abspath(__file__))

import sqlite3
import threading
import time
from datetime import datetime
import openpyxl
from playwright.sync_api import sync_playwright, Page, Error as PlaywrightError
import traceback
import statistics
import re

# --- Constantes ---
TABLE_NAME_TRANSBORDO = "transbordo_registros"
AUTH_STATE_FILE = "auth_state_transbordo.json" # Arquivo de sessão específico
STATUS_SUCESSO = "Configuração da unidade foi realizada com sucesso."


# --- Exceção Customizada ---
class ReiniciarProcessoException(Exception):
    """Exceção para controlar o fluxo de repetições e pulos de registros."""
    def __init__(self, message, pular_item=False):
        super().__init__(message)
        self.pular_item = pular_item

# --- Função para Login Inicial e Salvar Estado ---
def perform_initial_login_and_save_state(auth_file_path, log_prefix_main):
    """Abre um navegador para o usuário fazer login e salva o estado da sessão."""
    print(f"\n{log_prefix_main} --- LOGIN INICIAL E SALVAMENTO DE SESSÃO ---")
    print(f"{log_prefix_main} Por favor, realize o login na janela do navegador que será aberta.")
    
    playwright_instance = None
    browser = None
    login_success = False
    try:
        playwright_instance = sync_playwright().start()
        browser = playwright_instance.chromium.launch(headless=False)
        context = browser.new_context(ignore_https_errors=True)
        page = context.new_page()

        # Aumenta o timeout padrão da página para evitar timeout durante navegação/login
        page.set_default_timeout(600000)  # 10 minutos

        page.goto("http://psagapr01/saggestaoagu/pages/cadastro/unidade/consultar.xhtml", timeout=600000)

        elemento_pos_login_selector = 'role=heading[name="Cadastro de Unidades"]'
        timeout_login_manual = 600 # 10 minutos

        print(f"{log_prefix_main} Aguardando login ser detectado (Timeout: {timeout_login_manual}s)...")
        page.wait_for_selector(elemento_pos_login_selector, state="visible", timeout=timeout_login_manual * 1000)
        
        print(f"{log_prefix_main} Login detectado com sucesso!")
        
        if os.path.exists(auth_file_path):
            os.remove(auth_file_path)
        
        context.storage_state(path=auth_file_path)
        print(f"{log_prefix_main} Estado da sessão de login salvo em: {auth_file_path}")
        login_success = True
        
    except PlaywrightError as e:
        if "timeout" in str(e).lower():
            print(f"{log_prefix_main} ERRO: Login não detectado no tempo limite.")
        else:
            print(f"{log_prefix_main} ERRO de Playwright durante o login: {e}")
    except Exception as e:
        print(f"{log_prefix_main} ERRO CRÍTICO durante o login: {e}")
        traceback.print_exc()
    finally:
        if browser: browser.close()
        if playwright_instance: playwright_instance.stop()
        print(f"{log_prefix_main} --- FIM DA ETAPA DE LOGIN INICIAL ---")
    return login_success

# --- Conversão Excel para SQLite (Mantida como no original) ---
def excel_to_sqlite_transbordo(excel_path, db_path, table_name=TABLE_NAME_TRANSBORDO, log_prefix="[ExcelToDB]"):
    if not os.path.exists(excel_path):
        print(f"{log_prefix} ERRO CRÍTICO: Arquivo Excel '{excel_path}' não encontrado.")
        return False
    
    conn = sqlite3.connect(db_path)
    cursor = conn.cursor()
    
    create_table_sql = f"""
    CREATE TABLE IF NOT EXISTS {table_name} (
        id INTEGER PRIMARY KEY AUTOINCREMENT, Unidade TEXT, CodServ TEXT, SiglaServ TEXT, 
        UnidTrans TEXT, Ativar TEXT, AreaMeio TEXT, GrupoMeio TEXT, Status TEXT
    );"""
    cursor.execute(create_table_sql)
    conn.commit()
    
    cursor.execute(f"SELECT COUNT(*) FROM {table_name}")
    if cursor.fetchone()[0] > 0:
        print(f"{log_prefix} INFO: Tabela '{table_name}' já contém dados. Conversão pulada.")
        conn.close()
        return True
    
    try:
        workbook = openpyxl.load_workbook(excel_path, data_only=True)
        sheet = workbook.active
    except Exception as e:
        print(f"{log_prefix} ERRO ao abrir Excel '{os.path.basename(excel_path)}': {e}")
        conn.close()
        return False

    rows_added = 0
    for row_num, row_cells in enumerate(sheet.iter_rows(min_row=2), start=2):
        row_values = [str(cell.value).strip() if cell.value is not None else None for cell in row_cells]
        
        if not row_values or not row_values[0]:
            if rows_added > 0 and not any(v for v in row_values if v is not None):
                break # Para ao encontrar linha completamente vazia após dados
            continue # Pula linhas onde a Unidade (coluna A) é vazia

        data_db = (
            row_values[0] if len(row_values) > 0 else None, # Unidade
            row_values[1] if len(row_values) > 1 else None, # CodServ
            row_values[2] if len(row_values) > 2 else None, # SiglaServ
            row_values[3] if len(row_values) > 3 else None, # UnidTrans
            row_values[4] if len(row_values) > 4 else None, # Ativar
            row_values[5] if len(row_values) > 5 else None, # AreaMeio
            row_values[6] if len(row_values) > 6 else None, # GrupoMeio
            None # Status inicial
        )

        cursor.execute(f"""INSERT INTO {table_name} 
            (Unidade, CodServ, SiglaServ, UnidTrans, Ativar, AreaMeio, GrupoMeio, Status) 
            VALUES (?, ?, ?, ?, ?, ?, ?, ?)""", data_db)
        rows_added += 1
        
    conn.commit()
    conn.close()
    
    print(f"{log_prefix} INFO: {rows_added} linhas convertidas de '{os.path.basename(excel_path)}'.")
    return True

# --- Funções de Gerenciamento de Progresso ---
def manager_get_status_str(log_prefix, processados, total, tempos, inicio_geral):
    progresso_percent = (processados / total * 100) if total > 0 else 0
    
    decorrido_s = (datetime.now() - inicio_geral).total_seconds()
    h, m, s = int(decorrido_s // 3600), int((decorrido_s % 3600) // 60), int(decorrido_s % 60)
    decorrido_str = f"{h}h{m}m{s}s"
    
    tempo_estimado_str = "Calculando..."
    if tempos:
        tempo_medio = statistics.mean(tempos)
        restantes = total - processados
        if restantes > 0:
            estimado_s = tempo_medio * restantes
            h_est, m_est = int(estimado_s // 3600), int((estimado_s % 3600) // 60)
            tempo_estimado_str = f"Estimado: {h_est}h {m_est}min"
        else:
            tempo_estimado_str = "Concluindo..."

    return (f"{log_prefix} {progresso_percent:.1f}% ({processados}/{total}) | "
            f"Decorrido: {decorrido_str} | {tempo_estimado_str}")

# --- Função Principal de Automação (Refatorada) ---
def run_automation_transbordo(db_file_path, stop_event=None, start_id=1, instancia_id=1, auth_state_path=None):
    if stop_event is None: stop_event = threading.Event()
    log_prefix = f"[Transbordo I{instancia_id}]"

    if not db_file_path or not os.path.exists(db_file_path):
        print(f"{log_prefix} ERRO CRÍTICO: Banco de dados '{db_file_path}' não encontrado.")
        return

    db_conn = sqlite3.connect(db_file_path, timeout=60)
    cursor_count = db_conn.cursor()
    cursor_count.execute(f"SELECT COUNT(*) FROM {TABLE_NAME_TRANSBORDO} WHERE (Status IS NULL OR Status LIKE 'REINÍCIO%' OR Status LIKE 'ERRO%') AND id >= ?", (start_id,))
    total_registros_escopo = cursor_count.fetchone()[0]
    cursor_count.close()
    
    if total_registros_escopo == 0:
        print(f"{log_prefix} Nenhuma tarefa pendente a ser executada.")
        db_conn.close()
        return

    print(f"{log_prefix} Iniciando. Registros a processar: {total_registros_escopo}")
    
    processados_exec = 0
    tempos_item_lista = []
    inicio_geral_exec = datetime.now()

    playwright_instance = None; browser = None
    try:
        playwright_instance = sync_playwright().start()
        browser = playwright_instance.chromium.launch(headless=False)
        context = None

        if auth_state_path and os.path.exists(auth_state_path):
            print(f"{log_prefix} Carregando sessão de: {auth_state_path}")
            context = browser.new_context(storage_state=auth_state_path, ignore_https_errors=True)
        else:
            context = browser.new_context(ignore_https_errors=True)
        
        page = context.new_page()
        page.set_default_timeout(300000)
        
        # Validação de Login com Retentativa Robusta
        url_inicial = "http://psagapr01/saggestaoagu/pages/index.xhtml"
        print(f"{log_prefix} Acessando a página inicial: {url_inicial}")

        while not stop_event.is_set():
            try:
                # Tenta navegar para a página com um timeout de 60 segundos por tentativa
                page.goto(url_inicial, timeout=300000)
                print(f"{log_prefix} Página inicial acessada com sucesso.")
                break  # Se a página carregar, sai do loop de retentativa

            except PlaywrightError as e:
                # Verifica se o erro é o esperado (falha de conexão ou timeout)
                if "net::ERR_HTTP_RESPONSE_CODE_FAILURE" in str(e) or "timeout" in str(e).lower():
                    print(f"\n{log_prefix} Falha ao conectar ao servidor. Tentando novamente em 5 segundos...")
                    time.sleep(5)
                else:
                    # Se for um erro diferente de Playwright, é algo inesperado. Propaga o erro.
                    print(f"\n{log_prefix} Erro inesperado de Playwright ao acessar a página: {e}")
                    raise  # Lança a exceção para ser capturada pelo bloco principal e finalizar o script

        # Se o loop foi interrompido pelo stop_event, encerra a função
        if stop_event.is_set():
            return

        login_realizado = False

        # Define o tempo máximo de espera. 60s se estiver usando uma sessão salva,
        # 300s (5 minutos) para login manual.
        tempo_max_login_segundos = 60 if auth_state_path else 300

        
        # O elemento que indica que o login foi bem-sucedido.
        elemento_pos_login_selector = 'legend:has-text("Visualizar informações da unidade")'
        
        print(f"{log_prefix} Aguardando login ser finalizado (Timeout: {tempo_max_login_segundos}s)...")
        
        start_time = time.time()
        while time.time() - start_time < tempo_max_login_segundos:
            # Verifica se o usuário fechou a janela do navegador
            if page.is_closed():
                print(f"{log_prefix} Janela do navegador foi fechada.")
                break
            
            try:
                # Tenta encontrar o elemento com timeout de 5 minutos
                page.wait_for_selector(elemento_pos_login_selector, state="visible", timeout=300000)
                
                # Se encontrou, o login foi um sucesso!
                print(f"\n{log_prefix} Login verificado/realizado com sucesso.")
                login_realizado = True
                break # Sai do loop while
                
            except PlaywrightError as e:
                # Se o erro for apenas um timeout de 2s, ignora e o loop continua.
                if "timeout" in str(e).lower():
                    # Imprime uma mensagem de espera para o usuário saber que o script está ativo
                    tempo_passado = int(time.time() - start_time)
                    print(f"\r{log_prefix} Aguardando... ({tempo_passado}s de {tempo_max_login_segundos}s)", end="", flush=True)
                else:
                    # Se for outro erro do Playwright, propaga o erro.
                    print(f"\n{log_prefix} Erro inesperado do Playwright durante a espera: {e}")
                    raise
        
        # Após o loop, verifica se o login realmente aconteceu.
        if not login_realizado:
            # Garante que a linha de "Aguardando..." seja limpa
            print() 
            print(f"{log_prefix} ERRO: Falha no login (manual ou via sessão). Tempo esgotado.")
            # Você pode decidir se quer retornar ou levantar uma exceção aqui
            return # Encerra a função se o login falhou

        max_erros_consecutivos = 3
        erros_consecutivos = 0
        
        while not stop_event.is_set():
            inicio_item_atual = datetime.now()
            registro_atual = None
            db_id = -1

            # Busca e reserva de registro atômica
            try:
                cursor_reserva = db_conn.cursor()
                query_reserva = f"UPDATE {TABLE_NAME_TRANSBORDO} SET Status = ? WHERE id = (SELECT id FROM {TABLE_NAME_TRANSBORDO} WHERE (Status IS NULL OR Status LIKE 'REINÍCIO%' OR Status LIKE 'ERRO%') AND id >= ? ORDER BY id ASC LIMIT 1)"
                cursor_reserva.execute(query_reserva, (f'Em processamento (Instância {instancia_id})', start_id))
                
                if cursor_reserva.rowcount > 0:
                    db_conn.commit()
                    query_select = f"SELECT id, Unidade, CodServ, SiglaServ, UnidTrans, Ativar, AreaMeio, GrupoMeio FROM {TABLE_NAME_TRANSBORDO} WHERE Status = ? ORDER BY id DESC LIMIT 1"
                    cursor_reserva.execute(query_select, (f'Em processamento (Instância {instancia_id})',))
                    registro_atual = cursor_reserva.fetchone()
                else:
                    db_conn.rollback()
                cursor_reserva.close()
            except Exception as e_db:
                print(f"{log_prefix} Erro ao buscar/reservar registro: {e_db}")
                db_conn.rollback()
            
            if not registro_atual:
                print(f"\n{log_prefix} Não há mais registros pendentes.")
                break

            db_id, unidade, cod_serv, _, unid_trans, ativar, area_meio, grupo_meio = registro_atual
            print("\n" + "="*80)
            print(f"{log_prefix} Processando ID {db_id}: Unidade {unidade}, CodServ {cod_serv}, Transbordo para {unid_trans}")

            try:
                # Retry para pesquisa de unidade (máximo 3 tentativas)
                max_retry_pesquisa = 3
                pesquisa_sucesso = False

                for tentativa_pesquisa in range(1, max_retry_pesquisa + 1):
                    # Recarrega a página para garantir estado limpo
                    if tentativa_pesquisa > 1:
                        print(f"{log_prefix} Recarregando página para limpar estado...")
                        page.goto("http://psagapr01/saggestaoagu/pages/index.xhtml", timeout=60000)
                        time.sleep(2)

                    onclick_script = "mojarra.jsfcljs(document.getElementById('formMenu'),{'formMenu:idGestaoUnidades':'formMenu:idGestaoUnidades'},'');"
                    page.evaluate(onclick_script)
                    time.sleep(1)

                    # Limpa e preenche o campo de pesquisa
                    campo_unidade = page.locator("[id=\"formConsultarUnidade\\:codigoUnidade\"]")
                    campo_unidade.click()
                    time.sleep(0.3)
                    campo_unidade.fill("")  # Limpa o campo
                    time.sleep(0.3)
                    campo_unidade.type(str(unidade), delay=100)
                    time.sleep(0.5)

                    page.get_by_role("button", name=" Pesquisar").click()
                    time.sleep(3)

                    # Verifica se há erro de validação do filtro
                    error_filter_selector = "div.ui-messages-error-summary"
                    if page.locator(error_filter_selector).count() > 0:
                        error_text = page.locator(error_filter_selector).text_content()
                        if "A pesquisa não pode ser feita pois pelo menos um dos filtros: código ou nome deve ser preenchido" in error_text:
                            print(f"{log_prefix} Tentativa {tentativa_pesquisa}/{max_retry_pesquisa}: Erro de validação de filtro detectado. Tentando novamente...")
                            time.sleep(2)
                            continue

                    # Se chegou aqui, não houve erro de validação de filtro
                    pesquisa_sucesso = True
                    break

                if not pesquisa_sucesso:
                    raise ReiniciarProcessoException(f"Falha ao pesquisar unidade {unidade} após {max_retry_pesquisa} tentativas.", pular_item=True)

                if page.locator("div.ui-messages-warn-summary").count() > 0:
                    raise ReiniciarProcessoException(f"Unidade {unidade} não encontrada.", pular_item=True)

                if page.get_by_role("gridcell", name="Inativa").count() > 0:
                     raise ReiniciarProcessoException(f"Unidade {unidade} está Inativa.", pular_item=True)

                page.get_by_role("link", name="Configurar Unidade").click()
                page.wait_for_load_state("domcontentloaded")
                time.sleep(2)

                # Preenche código do serviço simulando digitação
                page.locator("[id=\"formManterUO\\:tabelaServicosExecutados\\:codigoServico\"]").type(str(cod_serv), delay=100)

                # Espera 5 segundos antes da próxima ação
                time.sleep(5)

                # Identifica a linha correta do serviço na tabela
                tabela_body = page.locator("#formManterUO\\:tabelaServicosExecutados_data tr")
                linha_index = -1

                for i in range(tabela_body.count()):
                    # Pega a célula de código (segunda coluna, índice 1)
                    codigo_cell = tabela_body.nth(i).locator("td").nth(1)
                    # Pega todo o texto da célula
                    full_text = codigo_cell.text_content()
                    # Remove o título da coluna e espaços extras
                    codigo_texto = full_text.replace("Código", "").strip()

                    print(f"{log_prefix} Debug: Linha {i} - Código encontrado: '{codigo_texto}' | Buscando: '{cod_serv}'")

                    if codigo_texto == str(cod_serv):
                        linha_index = i
                        print(f"{log_prefix} Serviço {cod_serv} encontrado na linha {linha_index}")
                        break

                if linha_index == -1:
                    raise ReiniciarProcessoException(f"Serviço {cod_serv} não encontrado para a unidade {unidade}.", pular_item=True)

                # Usa seletores específicos da linha encontrada
                checkbox_servico = page.locator(f"[id=\"formManterUO\\:tabelaServicosExecutados\\:{linha_index}\\:selecionarCheckBox\"]")

                deve_estar_marcado = (ativar == "Sim")
                if checkbox_servico.is_checked() != deve_estar_marcado:
                    checkbox_servico.click()
                    time.sleep(1)

                # Configuração de transferência
                if deve_estar_marcado and unid_trans:
                    # Clica no botão configurar da linha específica
                    page.locator(f"[id=\"formManterUO\\:tabelaServicosExecutados\\:{linha_index}\\:btnConfigurarServico\"]").click()
                    time.sleep(2)
                    page.locator("[id=\"panelModalConfigurarServicoPrestado\\:formModalConfigurarServicoPrestado\\:fluxoInicialTarefa\"]").get_by_text("Transferir automaticamente").click()
                    time.sleep(1)
                    page.locator("#panelModalConfigurarServicoPrestado\\:formModalConfigurarServicoPrestado\\:btnPesquisarUnidadeFluxoTarefa").click()
                    time.sleep(1)
                    
                    cod_unidade_modal = page.locator("[id=\"panelModalConfigurarFluxoInicialTarefa\\:panelModalConsultarUnidadeFluxoInicialTarefa\\:formModalConsultarUnidade\\:codUnidadeModal\"]")
                    cod_unidade_modal.fill(str(unid_trans))
                    cod_unidade_modal.press("Enter")
                    time.sleep(2)
                    
                    page.get_by_role("button", name=" Pesquisar").click()
                    time.sleep(2)
                    page.get_by_role("link", name="Clique para Selecionar").click()
                    time.sleep(1)
                    page.locator("[id=\"panelModalConfigurarServicoPrestado\\:formModalConfigurarServicoPrestado\\:btnConfirmarConfigurarServicoPrestado\"]").click()
                    time.sleep(3)

                    # Verifica se há erro de validação de tempo (retry até 3 vezes)
                    max_retry_tempo = 3
                    configuracao_sucesso = False
                    success_message_selector = "#mMensagens .ui-messages-info-summary"
                    # Seletor simplificado para a mensagem de erro no modal
                    error_message_selector = "#panelModalConfigurarServicoPrestado\\:formModalConfigurarServicoPrestado\\:msgsDialog .ui-messages-error-summary"
                    modal_selector = "[id=\"panelModalConfigurarServicoPrestado\\:formModalConfigurarServicoPrestado\"]"

                    for tentativa_tempo in range(1, max_retry_tempo + 1):
                        # Primeiro verifica se já houve sucesso (modal fechou com sucesso)
                        if page.locator(success_message_selector).count() > 0:
                            success_text = page.locator(success_message_selector).text_content()
                            print(f"{log_prefix} Configuração confirmada: {success_text}")
                            configuracao_sucesso = True
                            break

                        # IMPORTANTE: Verifica erro ANTES de verificar se modal fechou
                        # Verifica erro de validação usando múltiplos seletores
                        error_locator = page.locator(error_message_selector)
                        # Também tenta com seletor alternativo mais genérico
                        if error_locator.count() == 0:
                            error_locator = page.locator("#panelModalConfigurarServicoPrestado\\:formModalConfigurarServicoPrestado\\:msgsDialog .ui-messages-error")

                        if error_locator.count() > 0:
                            error_text = error_locator.text_content()
                            print(f"{log_prefix} Debug: Erro detectado no modal: {error_text[:100]}")
                            if "Os tempos do serviço só podem ser alterados para valores menores ou iguais aos valores de referência" in error_text:
                                print(f"{log_prefix} Tentativa {tentativa_tempo}/{max_retry_tempo}: Detectado erro de validação de tempo. Ajustando automaticamente...")

                                # Captura o valor máximo permitido
                                max_value_selector = "[id=\"panelModalConfigurarServicoPrestado\\:formModalConfigurarServicoPrestado\\:durMaxServicoTarefa\"]"
                                max_value = page.locator(max_value_selector).text_content()
                                print(f"{log_prefix} Valor máximo permitido: {max_value}")

                                # Preenche o campo com o valor máximo
                                input_selector = "[id=\"panelModalConfigurarServicoPrestado\\:formModalConfigurarServicoPrestado\\:durEfServicoTarefa\"]"
                                input_field = page.locator(input_selector)

                                try:
                                    # Limpa o campo completamente com timeout curto
                                    input_field.click(timeout=5000)
                                    time.sleep(0.3)
                                    input_field.fill("")
                                    time.sleep(0.3)
                                    input_field.type(max_value, delay=100)
                                    time.sleep(0.5)

                                    # Clica em confirmar novamente
                                    page.locator("[id=\"panelModalConfigurarServicoPrestado\\:formModalConfigurarServicoPrestado\\:btnConfirmarConfigurarServicoPrestado\"]").click()
                                    time.sleep(3)
                                except PlaywrightError as e:
                                    print(f"{log_prefix} Campo não acessível (modal pode ter fechado): {str(e)[:100]}")
                                    break

                                continue
                        else:
                            # Não há erro detectado, verifica se o modal ainda está visível
                            modal_locator = page.locator(modal_selector)
                            if modal_locator.count() == 0:
                                print(f"{log_prefix} Modal fechado. Saindo do loop...")
                                break

                            # Modal ainda está aberto mas sem erro, aguarda mais um pouco
                            print(f"{log_prefix} Aguardando processamento do modal...")
                            time.sleep(2)

                    # Aguarda o alerta de sucesso se ainda não foi detectado
                    if not configuracao_sucesso:
                        try:
                            page.wait_for_selector(success_message_selector, state="visible", timeout=5000)
                            success_text = page.locator(success_message_selector).text_content()
                            print(f"{log_prefix} Configuração confirmada: {success_text}")
                        except PlaywrightError:
                            # Verifica se o modal ainda está aberto e tenta corrigir
                            modal_ainda_aberto = page.locator(modal_selector)
                            if modal_ainda_aberto.count() > 0 and modal_ainda_aberto.is_visible():
                                print(f"{log_prefix} Modal ainda aberto. Tentando correção de emergência...")

                                # Tenta preencher o campo com valor máximo e confirmar
                                try:
                                    max_value_selector = "[id=\"panelModalConfigurarServicoPrestado\\:formModalConfigurarServicoPrestado\\:durMaxServicoTarefa\"]"
                                    max_value = page.locator(max_value_selector).text_content()
                                    print(f"{log_prefix} Valor máximo permitido: {max_value}")

                                    input_selector = "[id=\"panelModalConfigurarServicoPrestado\\:formModalConfigurarServicoPrestado\\:durEfServicoTarefa\"]"
                                    input_field = page.locator(input_selector)

                                    # Limpa e preenche o campo
                                    input_field.click(timeout=5000)
                                    time.sleep(0.3)
                                    input_field.fill("")
                                    time.sleep(0.3)
                                    input_field.type(max_value, delay=100)
                                    time.sleep(0.5)

                                    # Clica em confirmar
                                    page.locator("[id=\"panelModalConfigurarServicoPrestado\\:formModalConfigurarServicoPrestado\\:btnConfirmarConfigurarServicoPrestado\"]").click()
                                    time.sleep(3)

                                    # Aguarda sucesso novamente
                                    try:
                                        page.wait_for_selector(success_message_selector, state="visible", timeout=10000)
                                        success_text = page.locator(success_message_selector).text_content()
                                        print(f"{log_prefix} Configuração confirmada após correção: {success_text}")
                                    except PlaywrightError:
                                        print(f"{log_prefix} Aviso: Mensagem de sucesso não detectada após correção, prosseguindo...")

                                except PlaywrightError as e:
                                    print(f"{log_prefix} Correção de emergência falhou: {str(e)[:100]}")
                            else:
                                # Modal fechou, verifica se há erro na página principal
                                error_check = page.locator("#panelModalConfigurarServicoPrestado\\:formModalConfigurarServicoPrestado\\:msgsDialog .ui-messages-error")
                                if error_check.count() > 0:
                                    error_text = error_check.text_content()
                                    print(f"{log_prefix} ERRO: Falha na configuração do serviço: {error_text}")
                                else:
                                    print(f"{log_prefix} Aviso: Mensagem de sucesso não detectada, prosseguindo...")

                    time.sleep(1)

                # Clica no botão Confirmar final (usa seletor específico para evitar ambiguidade)
                page.locator("[id=\"formManterUO\\:botaoConfirmarAlterarUO\"]").click()
                time.sleep(3)

                mensagem_final = "ERRO: Mensagem de confirmação não encontrada."
                if page.locator("#mMensagens div").count() > 0:
                    mensagem_final = page.locator("#mMensagens div").first.text_content()
                
                cursor_update = db_conn.cursor()
                cursor_update.execute(f"UPDATE {TABLE_NAME_TRANSBORDO} SET Status = ? WHERE id = ?", (mensagem_final[:250], db_id))
                db_conn.commit()
                cursor_update.close()
                print(f"{log_prefix} Status final para ID {db_id}: {mensagem_final}")
                erros_consecutivos = 0

            except (ReiniciarProcessoException, Exception) as e:
                erros_consecutivos += 1
                mensagem_erro = str(e.args[0] if e.args else "Erro desconhecido")
                pular = isinstance(e, ReiniciarProcessoException) and e.pular_item

                print(f"{log_prefix} ERRO no ID {db_id}: {mensagem_erro}")
                if not pular: traceback.print_exc()

                status_db = f"ERRO: {mensagem_erro}" if pular else f"REINÍCIO: {mensagem_erro}"
                
                cursor_erro = db_conn.cursor()
                cursor_erro.execute(f"UPDATE {TABLE_NAME_TRANSBORDO} SET Status = ? WHERE id = ?", (status_db[:250], db_id))
                db_conn.commit()
                cursor_erro.close()
                
                if pular or erros_consecutivos >= max_erros_consecutivos:
                    print(f"{log_prefix} {'Pulando item' if pular else 'Limite de erros atingido'}. Avançando para o próximo ID.")
                    erros_consecutivos = 0
                    start_id = db_id + 1
                    continue
                else:
                    print(f"{log_prefix} Tentativa {erros_consecutivos}/{max_erros_consecutivos}. Tentando novamente o mesmo ID.")
            
            finally:
                tempo_fim_item = datetime.now()
                tempo_gasto = (tempo_fim_item - inicio_item_atual).total_seconds()
                tempos_item_lista.append(tempo_gasto)
                processados_exec += 1
                print(manager_get_status_str(log_prefix, processados_exec, total_registros_escopo, tempos_item_lista, inicio_geral_exec), end='\r', flush=True)
                time.sleep(1)

    except KeyboardInterrupt:
        print(f"\n{log_prefix} Interrupção manual (Ctrl+C).")
        if stop_event: stop_event.set()
    except Exception as e:
        print(f"\n{log_prefix} ERRO CRÍTICO NA AUTOMAÇÃO: {e}")
        traceback.print_exc()
        if stop_event: stop_event.set()
    finally:
        print(f"\n{log_prefix} Finalizando sessão...")
        if browser: browser.close()
        if playwright_instance: playwright_instance.stop()
        if db_conn: db_conn.close()
        print(f"{log_prefix} Automação finalizada.")