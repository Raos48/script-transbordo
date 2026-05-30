import sqlite3
import os
import threading
import time
import saggestao_transbordo_automation # Importa o módulo de automação refatorado
import sys
import csv # Módulo para trabalhar com arquivos CSV
import traceback

# --- Variáveis Globais para Caminhos de Arquivos ---
current_excel_file = None
current_db_file = None
application_path = ""
auth_state_file_path_global = None # Caminho para o arquivo de estado de autenticação

# ====================================================================
# CONFIGURAÇÃO DE CAMINHOS PARA PYINSTALLER E PLAYWRIGHT
# ====================================================================

if getattr(sys, 'frozen', False) and hasattr(sys, '_MEIPASS'):
    # Rodando como executável empacotado pelo PyInstaller
    application_path = os.path.dirname(sys.executable)

    # Configurar caminho dos browsers do Playwright
    base_path = sys._MEIPASS
    playwright_browsers_path = os.path.join(base_path, 'ms-playwright')

    # Define a variável de ambiente para o Playwright encontrar os browsers
    os.environ['PLAYWRIGHT_BROWSERS_PATH'] = playwright_browsers_path
    print(f"INFO (transbordo_automation): PLAYWRIGHT_BROWSERS_PATH definido para: {playwright_browsers_path}")

    # Verifica se a pasta de browsers existe
    if not os.path.exists(playwright_browsers_path):
        print(f"AVISO: Pasta de browsers não encontrada em: {playwright_browsers_path}")
        print("A automação pode falhar ao tentar abrir o navegador.")
else:
    # Rodando como script Python normal
    application_path = os.path.dirname(os.path.abspath(__file__))
    print(f"INFO: Rodando em modo de desenvolvimento")

# --- Funções para o Menu (Adaptadas para Transbordo) ---

def gerar_relatorio_incompletos(db_path, log_prefix="[RelatorioIncompletos]"):
    """Gera um relatório no console e em CSV dos registros que não foram processados com sucesso."""
    if not db_path or not os.path.exists(db_path):
        print(f"\n{log_prefix} ERRO: Arquivo de banco de dados '{db_path}' não encontrado. Use a Opção 1.")
        return

    table_name = saggestao_transbordo_automation.TABLE_NAME_TRANSBORDO
    status_sucesso = saggestao_transbordo_automation.STATUS_SUCESSO

    conn = None
    try:
        conn = sqlite3.connect(db_path)
        cursor = conn.cursor()

        query = f"SELECT id, Unidade, CodServ, SiglaServ, Status FROM {table_name} WHERE Status IS NOT NULL AND Status != ? ORDER BY id"
        cursor.execute(query, (status_sucesso,))
        registros = cursor.fetchall()

        if not registros:
            print(f"\n{log_prefix} Nenhum registro com status de insucesso encontrado (diferente de '{status_sucesso}').")
            return

        # Exibição no console
        print(f"\n{log_prefix} --- RELATÓRIO DE INSUCESSOS ({os.path.basename(db_path)}) ---")
        print(f"{'ID':<5} | {'Unidade':<12} | {'CodServ':<10} | {'SiglaServ':<15} | {'Status':<100}")
        print("-" * 145)
        for reg in registros:
            print(f"{reg[0]:<5} | {reg[1] if reg[1] else 'N/A':<12} | {reg[2] if reg[2] else 'N/A':<10} | {reg[3] if reg[3] else 'N/A':<15} | {reg[4] if reg[4] else 'N/A':<100}")
        print("-" * 145)
        print(f"{log_prefix} Total de registros com insucesso: {len(registros)}")

        # Geração do arquivo CSV
        csv_file_name = f"relatorio_insucessos_transbordo_{os.path.splitext(os.path.basename(db_path))[0]}.csv"
        csv_file_path = os.path.join(application_path, csv_file_name)

        with open(csv_file_path, 'w', newline='', encoding='utf-8') as csvfile:
            csv_writer = csv.writer(csvfile, delimiter=';')
            csv_writer.writerow(['ID', 'Unidade', 'CodServ', 'SiglaServ', 'Status'])
            for reg in registros:
                csv_writer.writerow(reg)
        print(f"{log_prefix} Relatório salvo em: {csv_file_path}")

    except sqlite3.Error as e:
        print(f"{log_prefix} Erro de SQLite ao gerar relatório: {e}")
    except Exception as e_geral:
        print(f"{log_prefix} Erro geral ao gerar relatório: {e_geral}")
    finally:
        if conn:
            conn.close()

def gerar_relatorio_completo(db_path, log_prefix="[RelatorioCompleto]"):
    """Gera um relatório completo de todos os registros do banco de dados para um arquivo CSV."""
    if not db_path or not os.path.exists(db_path):
        print(f"\n{log_prefix} ERRO: Arquivo de banco de dados '{db_path}' não encontrado. Use a Opção 1.")
        return

    table_name = saggestao_transbordo_automation.TABLE_NAME_TRANSBORDO
    conn = None
    csv_file_path = None
    try:
        conn = sqlite3.connect(db_path)
        cursor = conn.cursor()
        cursor.execute(f"SELECT COUNT(*) FROM {table_name}")
        total_registros_db = cursor.fetchone()[0]

        if total_registros_db == 0:
            print(f"\n{log_prefix} O banco de dados '{os.path.basename(db_path)}' está vazio.")
            return

        csv_file_name = f"relatorio_completo_transbordo_{os.path.splitext(os.path.basename(db_path))[0]}.csv"
        csv_file_path = os.path.join(application_path, csv_file_name)

        with open(csv_file_path, 'w', newline='', encoding='utf-8') as csvfile:
            csv_writer = csv.writer(csvfile, delimiter=';')
            header_csv = ['ID', 'Unidade', 'CodServ', 'SiglaServ', 'UnidTrans', 'Ativar', 'AreaMeio', 'GrupoMeio', 'Status']
            csv_writer.writerow(header_csv)

            query = f"SELECT id, Unidade, CodServ, SiglaServ, UnidTrans, Ativar, AreaMeio, GrupoMeio, Status FROM {table_name} ORDER BY id"
            cursor.execute(query)

            for row in cursor.fetchall():
                csv_writer.writerow(row)

        print(f"\n{log_prefix} --- RELATÓRIO COMPLETO GERADO ---")
        print(f"{log_prefix} Total de registros exportados: {total_registros_db}")
        print(f"{log_prefix} Relatório completo salvo em: {csv_file_path}")
        print(f"{log_prefix} A visualização no console foi suprimida para este relatório, por favor, verifique o arquivo CSV.")

    except sqlite3.Error as e:
        print(f"{log_prefix} Erro de SQLite ao gerar relatório: {e}")
    except Exception as e_geral:
        print(f"{log_prefix} Erro geral ao gerar relatório: {e_geral}")
    finally:
        if conn:
            conn.close()

def apagar_banco_de_dados(db_path_to_delete, log_prefix="[ApagarDB]"):
    """Apaga o arquivo de banco de dados configurado após confirmação."""
    global current_db_file, current_excel_file
    if not db_path_to_delete:
        print(f"{log_prefix} Nenhum banco de dados configurado para apagar.")
        return

    if os.path.exists(db_path_to_delete):
        try:
            confirmacao = input(f"{log_prefix} ATENÇÃO! Tem certeza que deseja apagar '{os.path.basename(db_path_to_delete)}'? (s/N): ")
            if confirmacao.lower() == 's':
                os.remove(db_path_to_delete)
                print(f"{log_prefix} Banco de dados apagado com sucesso.")
                if current_db_file == db_path_to_delete:
                    current_db_file = None
                    current_excel_file = None
                    print(f"{log_prefix} Configurações de arquivo resetadas.")
            else:
                print(f"{log_prefix} Operação cancelada.")
        except Exception as e:
            print(f"{log_prefix} Erro ao apagar o banco: {e}")
    else:
        print(f"{log_prefix} Banco de dados '{db_path_to_delete}' não encontrado.")

def executar_instancia_worker(instancia_id, start_id, stop_event, db_path_worker, auth_state_path_worker):
    """Executa uma instância de automação em uma thread separada."""
    try:
        saggestao_transbordo_automation.run_automation_transbordo(
            db_file_path=db_path_worker,
            start_id=start_id,
            stop_event=stop_event,
            instancia_id=instancia_id,
            auth_state_path=auth_state_path_worker
        )
    except Exception as e:
        print(f"[Instância {instancia_id}] ERRO FATAL NA THREAD: {e}")
        traceback.print_exc()

def executar_multiplas_instancias(num_instancias, start_id, db_path_multi, auth_state_path_multi, log_prefix="[MultiInstancia]"):
    """Gerencia a execução de múltiplas instâncias da automação."""
    print(f"\n{log_prefix} Iniciando {num_instancias} instância(s) para o DB '{os.path.basename(db_path_multi)}'...")
    if auth_state_path_multi:
        print(f"{log_prefix} Usando sessão salva: {os.path.basename(auth_state_path_multi)}")

    stop_event = threading.Event()
    threads = []

    try:
        for i in range(num_instancias):
            instancia_id = i + 1
            thread = threading.Thread(
                target=executar_instancia_worker,
                args=(instancia_id, start_id, stop_event, db_path_multi, auth_state_path_multi),
                name=f"Instancia-{instancia_id}"
            )
            threads.append(thread)
            thread.start()
            print(f"{log_prefix} Instância {instancia_id} iniciada.")
            time.sleep(3) # Pausa para evitar sobrecarga no login inicial

        print(f"\n{log_prefix} Todas as {num_instancias} instâncias foram iniciadas.")
        print(f"{log_prefix} Pressione Ctrl+C para parar todas as instâncias.")

        for thread in threads:
            thread.join()

    except KeyboardInterrupt:
        print(f"\n{log_prefix} Interrupção manual detectada. Sinalizando parada...")
        stop_event.set()
        for thread in threads:
            if thread.is_alive():
                thread.join(timeout=15)
    except Exception as e:
        print(f"{log_prefix} ERRO INESPERADO: {e}")
        stop_event.set()
    finally:
        print(f"{log_prefix} Processo de múltiplas instâncias finalizado.")

def _executar_logica_automacao(db_path, auth_state_path, log_prefix_func="[Automacao]"):
    """Função auxiliar para encapsular a lógica de iniciar a automação."""
    if not db_path or not os.path.exists(db_path):
        print(f"{log_prefix_func} ERRO: Banco de dados não configurado ou não encontrado.")
        print(f"{log_prefix_func} Por favor, use a Opção 1 para configurar primeiro.")
        return

    start_id = 1
    try:
        id_input = input(f"{log_prefix_func} Digite o ID inicial (padrão: 1): ")
        if id_input.strip():
            start_id = int(id_input)
    except ValueError:
        print(f"{log_prefix_func} Entrada inválida. Usando ID inicial 1.")

    num_instancias = 1
    try:
        inst_input = input(f"{log_prefix_func} Informe o número de instâncias simultâneas (1-20, padrão: 1): ")
        if inst_input.strip():
            num_instancias = int(inst_input)
            if not 1 <= num_instancias <= 20:
                num_instancias = 1
                print(f"{log_prefix_func} Número inválido. Usando 1 instância.")
    except ValueError:
        print(f"{log_prefix_func} Entrada inválida. Usando 1 instância.")

    auth_path_to_use = None
    if num_instancias > 1:
        if auth_state_path and os.path.exists(auth_state_path):
            reutilizar = input(f"{log_prefix_func} Sessão salva encontrada. Reutilizar? (S/n): ").lower()
            if reutilizar in ["", "s", "sim"]:
                auth_path_to_use = auth_state_path

        if not auth_path_to_use:
            print(f"{log_prefix_func} É necessário um login para salvar a sessão para múltiplas instâncias.")
            if saggestao_transbordo_automation.perform_initial_login_and_save_state(auth_state_path, log_prefix_func):
                auth_path_to_use = auth_state_path
            else:
                print(f"{log_prefix_func} ERRO: Falha no login. Múltiplas instâncias não podem prosseguir.")
                return

    if num_instancias == 1:
        path_unica = None
        if auth_state_path and os.path.exists(auth_state_path):
            usar_sessao = input(f"{log_prefix_func} Usar sessão de login salva? (S/n): ").lower()
            if usar_sessao in ["", "s", "sim"]:
                path_unica = auth_state_path

        saggestao_transbordo_automation.run_automation_transbordo(
            db_file_path=db_path,
            start_id=start_id,
            auth_state_path=path_unica
        )
    else: # num_instancias > 1
        if auth_path_to_use:
            executar_multiplas_instancias(num_instancias, start_id, db_path, auth_path_to_use, log_prefix_func)
        else:
            print(f"{log_prefix_func} ERRO: Sessão de login não disponível para múltiplas instâncias.")

def reprocessar_insucessos_e_executar(db_path, auth_state_path, log_prefix="[Reprocessar]"):
    """Marca registros com insucesso para serem reprocessados e inicia a automação."""
    if not db_path or not os.path.exists(db_path):
        print(f"\n{log_prefix} ERRO: Arquivo de banco de dados '{db_path}' não encontrado. Use a Opção 1.")
        return

    table_name = saggestao_transbordo_automation.TABLE_NAME_TRANSBORDO
    status_sucesso = saggestao_transbordo_automation.STATUS_SUCESSO
    conn = None
    try:
        conn = sqlite3.connect(db_path)
        cursor = conn.cursor()

        update_query = f"UPDATE {table_name} SET Status = NULL WHERE Status IS NOT NULL AND Status != ?"
        cursor.execute(update_query, (status_sucesso,))
        registros_afetados = cursor.rowcount
        conn.commit()

        if registros_afetados > 0:
            print(f"{log_prefix} {registros_afetados} registro(s) marcados para reprocessamento.")
            print(f"{log_prefix} Iniciando automação para reprocessar...")
            _executar_logica_automacao(db_path=db_path, auth_state_path=auth_state_path, log_prefix_func=log_prefix)
        else:
            print(f"{log_prefix} Nenhum registro com status de insucesso encontrado para reprocessar.")

    except sqlite3.Error as e:
        print(f"{log_prefix} Erro de SQLite ao reprocessar: {e}")
        if conn: conn.rollback()
    except Exception as e_geral:
        print(f"{log_prefix} Erro geral ao reprocessar: {e_geral}")
    finally:
        if conn:
            conn.close()

# --- Ponto de Entrada Principal ---
if __name__ == "__main__":
    main_log_prefix = "[MainTransbordo]"
    print(f"{main_log_prefix} Aplicação rodando em: {application_path}")

    try:
        auth_file_name = saggestao_transbordo_automation.AUTH_STATE_FILE
        auth_state_file_path_global = os.path.join(application_path, auth_file_name)
    except AttributeError:
        print(f"{main_log_prefix} AVISO: Constante AUTH_STATE_FILE não definida. Usando 'auth_state_transbordo.json'.")
        auth_state_file_path_global = os.path.join(application_path, "auth_state_transbordo.json")

    while True:
        print("\n" + "="*60)
        print(" MENU DE AUTOMAÇÃO SAGGESTAO - TRANSBORDO ")
        print("="*60)
        if current_excel_file and current_db_file and os.path.exists(current_db_file):
            print(f" Arquivo Excel: {os.path.basename(current_excel_file)}")
            print(f" Banco de Dados: {os.path.basename(current_db_file)} (Pronto)")
        else:
            print(" Nenhum arquivo Excel/DB configurado.")

        if auth_state_file_path_global and os.path.exists(auth_state_file_path_global):
            print(f" Sessão de Login Salva: Sim")
        else:
            print(f" Sessão de Login Salva: Não")
        print("-" * 60)

        print("1- Configurar Arquivo Excel e Banco de Dados")
        print("2- Executar Automação TRANSBORDO")
        print("3- Gerar Relatório de Insucessos (CSV)")
        print("4- Gerar Relatório Completo (CSV)")
        print("5- Reprocessar Insucessos e Executar Automação")
        print("6- Apagar Banco de Dados Configurado")
        print("7- Limpar Sessão de Login Salva")
        print("0- Sair")
        print("="*60)
        opcao = input("Digite sua opção: ")

        if opcao == '1':
            print(f"\n{main_log_prefix} --- OPÇÃO 1: CONFIGURAR ---")
            excel_filename_input = input(f"{main_log_prefix} Digite o nome do arquivo Excel (ex: Modelo.xlsx): ").strip()

            if excel_filename_input:
                temp_excel_file = os.path.join(application_path, excel_filename_input)
                if not os.path.exists(temp_excel_file):
                    print(f"{main_log_prefix} ERRO: Arquivo '{excel_filename_input}' não encontrado.")
                else:
                    current_excel_file = temp_excel_file
                    db_filename_base = os.path.splitext(excel_filename_input)[0]
                    current_db_file = os.path.join(application_path, db_filename_base + ".db")

                    print(f"{main_log_prefix} Verificando/Convertendo '{os.path.basename(current_excel_file)}'...")
                    try:
                        if saggestao_transbordo_automation.excel_to_sqlite_transbordo(
                            excel_path=current_excel_file, 
                            db_path=current_db_file, 
                            log_prefix=main_log_prefix
                        ):
                            print(f"{main_log_prefix} Banco de dados '{os.path.basename(current_db_file)}' pronto para uso.")
                        else:
                            print(f"{main_log_prefix} ERRO na conversão do Excel.")
                    except Exception as e_conv:
                        print(f"{main_log_prefix} ERRO durante a conversão: {e_conv}")
            else:
                print(f"{main_log_prefix} Nenhum nome de arquivo fornecido.")

        elif opcao == '2':
            print(f"\n{main_log_prefix} --- OPÇÃO 2: EXECUTAR AUTOMAÇÃO ---")
            _executar_logica_automacao(db_path=current_db_file, auth_state_path=auth_state_file_path_global, log_prefix_func=main_log_prefix)

        elif opcao == '3':
            print(f"\n{main_log_prefix} --- OPÇÃO 3: RELATÓRIO DE INSUCESSOS ---")
            gerar_relatorio_incompletos(db_path=current_db_file, log_prefix=main_log_prefix)

        elif opcao == '4':
            print(f"\n{main_log_prefix} --- OPÇÃO 4: RELATÓRIO COMPLETO ---")
            gerar_relatorio_completo(db_path=current_db_file, log_prefix=main_log_prefix)

        elif opcao == '5':
            print(f"\n{main_log_prefix} --- OPÇÃO 5: REPROCESSAR INSUCESSOS ---")
            reprocessar_insucessos_e_executar(db_path=current_db_file, auth_state_path=auth_state_file_path_global, log_prefix=main_log_prefix)

        elif opcao == '6':
            print(f"\n{main_log_prefix} --- OPÇÃO 6: APAGAR BANCO DE DADOS ---")
            apagar_banco_de_dados(db_path_to_delete=current_db_file, log_prefix=main_log_prefix)

        elif opcao == '7':
            print(f"\n{main_log_prefix} --- OPÇÃO 7: LIMPAR SESSÃO ---")
            if auth_state_file_path_global and os.path.exists(auth_state_file_path_global):
                try:
                    confirm = input(f"{main_log_prefix} Tem certeza que deseja apagar a sessão salva? (s/N): ").lower()
                    if confirm == 's':
                        os.remove(auth_state_file_path_global)
                        print(f"{main_log_prefix} Arquivo de sessão removido.")
                    else:
                        print(f"{main_log_prefix} Operação cancelada.")
                except Exception as e:
                    print(f"{main_log_prefix} ERRO ao remover arquivo de sessão: {e}")
            else:
                print(f"{main_log_prefix} Nenhum arquivo de sessão salvo encontrado.")

        elif opcao == '0':
            print(f"\n{main_log_prefix} Saindo. Até logo!")
            break
        else:
            print(f"\n{main_log_prefix} Opção inválida. Tente novamente.")

        input("\nPressione ENTER para continuar...")

    print(f"\n{main_log_prefix} Script concluído.")
