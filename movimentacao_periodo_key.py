import os
import sys
import fdb
import pandas as pd
from openpyxl import Workbook
from openpyxl.utils.dataframe import dataframe_to_rows
from openpyxl.worksheet.table import Table, TableStyleInfo
import re
from datetime import datetime
import tkinter as tk
from tkinter import filedialog, messagebox, ttk
import logging
import traceback
import json

# Configuração do logging (reinicia a cada execução)
def setup_logging():
    log_filename = "log_execucao_movimentacao.log"
    # Limpa o arquivo de log a cada execução
    open(log_filename, 'w').close()
    
    logging.basicConfig(
        level=logging.DEBUG,
        format='%(asctime)s - %(levelname)s - %(message)s',
        handlers=[
            logging.FileHandler(log_filename, encoding='utf-8'),
            logging.StreamHandler()
        ]
    )

setup_logging()

# Arquivo de configuração para salvar o caminho do banco
CONFIG_FILE = "config_movimentacao.json"

def carregar_configuracao():
    """Carrega a configuração do arquivo JSON"""
    try:
        if os.path.exists(CONFIG_FILE):
            with open(CONFIG_FILE, 'r', encoding='utf-8') as f:
                return json.load(f)
    except Exception as e:
        logging.error(f"Erro ao carregar configuração: {e}")
    return {"db_path": ""}

def salvar_configuracao(db_path):
    """Salva a configuração no arquivo JSON"""
    try:
        config = {"db_path": db_path}
        with open(CONFIG_FILE, 'w', encoding='utf-8') as f:
            json.dump(config, f, ensure_ascii=False, indent=2)
    except Exception as e:
        logging.error(f"Erro ao salvar configuração: {e}")

def log_sql_execution(sql_query, params=None):
    """
    Log detalhado da execução SQL
    """
    logging.info("=== EXECUÇÃO SQL ===")
    logging.info(f"SQL: {sql_query}")
    if params:
        logging.info(f"Parâmetros: {params}")
    logging.info("=====================")

def ajustar_largura_colunas(sheet):
    """
    Ajusta automaticamente a largura das colunas da planilha com base no conteúdo.
    """
    for col in sheet.columns:
        max_length = 0
        col_letter = col[0].column_letter  # Identifica a letra da coluna (A, B, C...)
        for cell in col:
            try:
                # Calcula o tamanho do conteúdo da célula
                max_length = max(max_length, len(str(cell.value)) if cell.value else 0)
            except Exception:
                pass
        sheet.column_dimensions[col_letter].width = max_length + 2

def formatar_data_para_bd(data_str):
    """
    Converte data do formato DD/MM/AAAA para YYYY-MM-DD
    """
    try:
        # Tenta converter no formato DD/MM/AAAA primeiro
        data = datetime.strptime(data_str, '%d/%m/%Y')
        return data.strftime('%Y-%m-%d')
    except ValueError:
        try:
            # Tenta converter no formato DDMAA (100925 -> 10/09/2025)
            if len(data_str) == 6 and data_str.isdigit():
                dia = data_str[:2]
                mes = data_str[2:4]
                ano = "20" + data_str[4:]  # Assume século 20
                data_formatada = f"{dia}/{mes}/{ano}"
                data = datetime.strptime(data_formatada, '%d/%m/%Y')
                return data.strftime('%Y-%m-%d')
        except:
            pass
    return data_str

def validar_e_formatar_data(data_str):
    """
    Valida e formata a data, aceitando tanto DD/MM/AAAA quanto DDMAA
    Retorna (data_formatada, mensagem_erro)
    """
    # Tenta formato DD/MM/AAAA
    try:
        datetime.strptime(data_str, '%d/%m/%Y')
        return data_str, None
    except ValueError:
        pass
    
    # Tenta formato DDMAA (100925 -> 10/09/25)
    if len(data_str) == 6 and data_str.isdigit():
        try:
            dia = data_str[:2]
            mes = data_str[2:4]
            ano = data_str[4:]
            
            # Valida dia e mês
            if int(dia) < 1 or int(dia) > 31:
                return None, "Dia inválido"
            if int(mes) < 1 or int(mes) > 12:
                return None, "Mês inválido"
            
            # Completa o ano com século 20 se necessário
            if len(ano) == 2:
                ano = "20" + ano
            
            data_formatada = f"{dia}/{mes}/{ano}"
            datetime.strptime(data_formatada, '%d/%m/%Y')
            return data_formatada, None
        except ValueError as e:
            return None, f"Data inválida: {str(e)}"
    
    return None, "Formato inválido. Use DD/MM/AAAA ou DDMAA (ex: 100925)"

def formatar_data_para_arquivo(data_str):
    """
    Formata data para usar no nome do arquivo (DDMMAAAA)
    """
    try:
        data = datetime.strptime(data_str, '%d/%m/%Y')
        return data.strftime('%d%m%Y')
    except:
        return data_str.replace('/', '')

def get_desktop_path():
    """
    Retorna o caminho da área de trabalho do usuário
    """
    if os.name == 'nt':  # Windows
        import winreg
        try:
            key = winreg.OpenKey(winreg.HKEY_CURRENT_USER, 
                                r"Software\Microsoft\Windows\CurrentVersion\Explorer\Shell Folders")
            desktop = winreg.QueryValueEx(key, "Desktop")[0]
            winreg.CloseKey(key)
            return desktop
        except:
            return os.path.join(os.path.expanduser("~"), "Desktop")
    else:  # Linux/Mac
        return os.path.join(os.path.expanduser("~"), "Desktop")

def generate_movimentacao_sql(data_inicial, data_final, somente_com_movimento=False):
    """
    Gera a consulta SQL para o relatório de movimentação.
    """
    condicao_movimento = ""
    if somente_com_movimento:
        condicao_movimento = """
        AND (
            COALESCE(ep.entradas, 0) > 0 
            OR COALESCE(sp.saida, 0) > 0 
            OR COALESCE(pb.pendente, 0) > 0
        )
        """
    
    sql = f"""
   -- CTE: Entradas no período
    WITH entradas_periodo AS (
        SELECT id_produto, COALESCE(SUM(entradas), 0) AS entradas
        FROM (
            SELECT 
                ei.prd_idproduto AS id_produto,
                SUM(ei.quantidade) AS entradas
            FROM tentradas e
            JOIN tentrada_itens ei ON ei.ent_identrada = e.ent_identrada
            WHERE 
                e.ent_processada = 'S'
                AND e.ent_data_entrada BETWEEN '{data_inicial}' AND '{data_final}'
            GROUP BY ei.prd_idproduto

            UNION ALL

            SELECT 
                mvto.id_produto,
                SUM(mvto.quantidade) AS entradas
            FROM mov_entrada_saida mvto
            WHERE 
                mvto.quantidade > 0
                AND mvto.data_movimento BETWEEN '{data_inicial}' AND '{data_final}'
            GROUP BY mvto.id_produto
        ) AS entradas
        GROUP BY id_produto
    ),

    -- CTE: Saídas no período
    saidas_periodo AS (
        SELECT id_produto, COALESCE(SUM(saida), 0) AS saida
        FROM (
            SELECT 
                oi.id_produto,
                SUM(oi.quantidade) AS saida
            FROM ordem o
            JOIN ordem_itens oi ON oi.id_ordem = o.id_ordem
            WHERE 
                o.faturada = 'S'
                AND o.dt_venda BETWEEN '{data_inicial}' AND '{data_final}'
                AND oi.id_produto > 0
                AND o.tipo_servico IN ('OS', 'GR')
            GROUP BY oi.id_produto

            UNION ALL

            SELECT 
                mvto.id_produto,
                SUM(mvto.quantidade) * -1 AS saida
            FROM mov_entrada_saida mvto
            WHERE 
                mvto.quantidade < 0
                AND mvto.data_movimento BETWEEN '{data_inicial}' AND '{data_final}'
            GROUP BY mvto.id_produto
        ) AS saidas
        GROUP BY id_produto
    ),

    -- CTE: Pendências de baixa
    pendente_baixa AS (
        SELECT 
            oi.id_produto,
            SUM(oi.quantidade) AS pendente
        FROM ordem o
        JOIN ordem_itens oi ON oi.id_ordem = o.id_ordem
        WHERE 
            o.faturada = 'N'
            AND oi.id_produto > 0
            AND o.tipo_servico IN ('OS', 'GR')
        GROUP BY oi.id_produto
    ),

    -- CTE: Estoque anterior ao período
    estoque_anterior AS (
        SELECT id_produto, COALESCE(SUM(quantidade), 0) AS saldo
        FROM (
            SELECT 
                ei.prd_idproduto AS id_produto,
                SUM(ei.quantidade) AS quantidade
            FROM TENTRADA_ITENS ei
            JOIN TENTRADAS en ON en.ent_identrada = ei.ent_identrada
            WHERE 
                ei.processado = 'S'
                AND en.ent_data_entrada < '{data_inicial}'
            GROUP BY ei.prd_idproduto

            UNION ALL

            SELECT 
                oi.id_produto,
                SUM(oi.quantidade) * -1 AS quantidade
            FROM ordem o
            JOIN ordem_itens oi ON oi.id_ordem = o.id_ordem
            WHERE 
                o.faturada = 'S'
                AND o.dt_venda < '{data_inicial}'
                AND oi.id_produto > 0
                AND o.tipo_servico IN ('OS', 'GR')
            GROUP BY oi.id_produto

            UNION ALL

            SELECT 
                mvto.id_produto,
                SUM(mvto.quantidade) AS quantidade
            FROM mov_entrada_saida mvto
            WHERE mvto.data_movimento < '{data_inicial}'
            GROUP BY mvto.id_produto
        ) AS movimentacao
        GROUP BY id_produto
    )

    -- Consulta final: Resumo de movimentações e saldo
    SELECT 
        p.id_produto AS "Código",
        p.descricao AS "Produto",
        p.referencia AS "Referência",
        t.descricao_grupo AS "Grupo Compras",
        v.descricao_grupo AS "Grupo Vendas",
        m.descricao_marca AS "Marca",
        COALESCE(ea.saldo, 0) AS "Estoque Anterior",
        COALESCE(ep.entradas, 0) AS "Entradas",
        COALESCE(sp.saida, 0) AS "Saídas",
        COALESCE(pb.pendente, 0) AS "Pendente",
        COALESCE(ea.saldo, 0) - COALESCE(sp.saida, 0) - COALESCE(pb.pendente, 0) + COALESCE(ep.entradas, 0) AS "Saldo Atual"
    FROM produto p
    JOIN tgrupos t ON t.id_grupo = p.id_grupo
    JOIN tgruposvd v ON v.id_grupovd = p.id_grupo_venda
    JOIN tmarcas m ON m.id_marca = p.id_marca
    LEFT JOIN estoque_anterior ea ON ea.id_produto = p.id_produto
    LEFT JOIN entradas_periodo ep ON ep.id_produto = p.id_produto
    LEFT JOIN saidas_periodo sp ON sp.id_produto = p.id_produto
    LEFT JOIN pendente_baixa pb ON pb.id_produto = p.id_produto
    WHERE 
        p.ativo = 'S'
        {condicao_movimento}
    ORDER BY p.descricao;
    """
    return sql

def fetch_data_from_db(sql_query, db_path):
    """
    Função melhorada com logging detalhado
    """
    logging.info(f"🔍 Iniciando conexão com o banco...")
    logging.info(f"Caminho do banco: {db_path}")
    
    # Log detalhado da consulta SQL
    log_sql_execution(sql_query)

    try:
        con = fdb.connect(
            database=db_path,
            user="SYSDBA",
            password="masterkey",
            host="localhost",
            charset="UTF8"
        )
        logging.info("✅ Conexão com o banco estabelecida com sucesso.")
        
        cur = con.cursor()
        cur.execute(sql_query)
        columns = [desc[0].strip() for desc in cur.description]
        data = cur.fetchall()

        logging.info(f"🔢 Total de registros retornados: {len(data)}")
        logging.info(f"📊 Colunas retornadas: {columns}")

        if not data:
            logging.warning("⚠️ A consulta SQL não retornou nenhum dado.")
            return None

        df = pd.DataFrame(data, columns=columns)
        logging.info("✅ DataFrame criado com sucesso.")
        
        # Log das primeiras linhas para debug
        if len(df) > 0:
            logging.info("📋 Primeiras 3 linhas do resultado:")
            for i, row in df.head(3).iterrows():
                logging.info(f"Linha {i}: {row.to_dict()}")
        
        return df

    except fdb.DatabaseError as e:
        logging.error(f"❌ Erro no banco de dados: {e}")
        logging.error(traceback.format_exc())
        return None
    except Exception as e:
        logging.error(f"❌ Erro inesperado: {e}")
        logging.error(traceback.format_exc())
        return None
    finally:
        try:
            con.close()
            logging.info("🔒 Conexão com o banco fechada.")
        except:
            pass

def save_to_excel(df, filename="relatorio_movimentacao.xlsx"):
    """
    Salva os dados do DataFrame em um arquivo Excel.
    """
    try:
        logging.info(f"💾 Salvando relatório em: {filename}")
        logging.info(f"📊 Total de registros a salvar: {len(df)}")
        
        wb = Workbook()

        # Aba principal com todos os dados
        ws = wb.active
        ws.title = "Movimentação"

        # Adicionar dados ao Excel
        for row in dataframe_to_rows(df, index=False, header=True):
            ws.append(row)

        # Criar tabela estruturada
        table_range = f"A1:{chr(65 + len(df.columns) - 1)}{len(df) + 1}"  # Define o intervalo da tabela
        table = Table(displayName="TabelaMovimentacao", ref=table_range)

        # Definir estilo da tabela
        style = TableStyleInfo(
            name="TableStyleMedium9",  # Estilo azul-claro
            showFirstColumn=False,
            showLastColumn=False,
            showRowStripes=True,
            showColumnStripes=True,
        )
        table.tableStyleInfo = style
        ws.add_table(table)

        # Ajustar largura das colunas
        ajustar_largura_colunas(ws)

        # Salvar o arquivo
        wb.save(filename)
        logging.info(f"✅ Relatório salvo com sucesso no arquivo: {filename}")

    except Exception as e:
        logging.error(f"❌ Erro ao salvar o arquivo Excel: {e}")
        logging.error(traceback.format_exc())

def main():
    """
    Função principal: interface gráfica para o relatório de movimentação.
    """
    def formatar_data_saida_campo(event):
        """
        Formata automaticamente a data quando o campo perde o foco
        """
        widget = event.widget
        data_str = widget.get().strip()
        
        if len(data_str) == 6 and data_str.isdigit():
            data_formatada, erro = validar_e_formatar_data(data_str)
            if data_formatada and not erro:
                widget.delete(0, tk.END)
                widget.insert(0, data_formatada)

    def gerar_relatorio_movimentacao():
        """
        Gera o relatório de movimentação com base nas datas informadas.
        """
        data_inicial = entry_data_inicial.get()
        data_final = entry_data_final.get()
        somente_com_movimento = check_somente_movimento.get()
        
        if not data_inicial or not data_final:
            messagebox.showwarning("Erro", "Por favor, preencha ambas as datas.")
            return
        
        # Valida e formata as datas
        data_inicial_formatada, erro_inicial = validar_e_formatar_data(data_inicial)
        data_final_formatada, erro_final = validar_e_formatar_data(data_final)
        
        if erro_inicial:
            messagebox.showwarning("Erro", f"Data inicial inválida: {erro_inicial}")
            return
        
        if erro_final:
            messagebox.showwarning("Erro", f"Data final inválida: {erro_final}")
            return
        
        # Atualiza os campos com as datas formatadas (se foi digitado no formato DDMAA)
        if data_inicial_formatada != data_inicial:
            entry_data_inicial.delete(0, tk.END)
            entry_data_inicial.insert(0, data_inicial_formatada)
        
        if data_final_formatada != data_final:
            entry_data_final.delete(0, tk.END)
            entry_data_final.insert(0, data_final_formatada)
        
        # Converte as datas para o formato do banco
        data_inicial_bd = formatar_data_para_bd(data_inicial_formatada)
        data_final_bd = formatar_data_para_bd(data_final_formatada)
        
        logging.info(f"📅 Datas informadas: {data_inicial_formatada} a {data_final_formatada}")
        logging.info(f"📅 Datas convertidas para BD: {data_inicial_bd} a {data_final_bd}")
        logging.info(f"🔍 Filtro 'Somente com movimento': {somente_com_movimento}")
        
        # Verifica se o banco de dados foi selecionado
        if not DB_PATH.get():
            messagebox.showwarning("Erro", "Por favor, selecione o banco de dados primeiro.")
            return
        
        # Gera a consulta SQL para movimentação
        sql_query = generate_movimentacao_sql(data_inicial_bd, data_final_bd, somente_com_movimento)
        
        # Busca os dados do banco de dados
        df = fetch_data_from_db(sql_query, DB_PATH.get())
        
        if df is not None and not df.empty:
            # Define o caminho padrão para a área de trabalho
            desktop_path = get_desktop_path()
            
            # Formata o nome do arquivo com as datas e horário (minuto e segundo)
            data_inicial_arquivo = formatar_data_para_arquivo(data_inicial_formatada)
            data_final_arquivo = formatar_data_para_arquivo(data_final_formatada)
            horario_geracao = datetime.now().strftime('%H%M')  # Formato HHMM
            
            default_filename = f"relatorio_movimentacao_{data_inicial_arquivo}_a_{data_final_arquivo}_{horario_geracao}.xlsx"
            
            # Permite o usuário selecionar onde salvar o arquivo (inicia na área de trabalho)
            file_path = filedialog.asksaveasfilename(
                defaultextension=".xlsx",
                filetypes=[("Arquivos Excel", "*.xlsx")],
                title="Salvar relatório de movimentação como...",
                initialdir=desktop_path,
                initialfile=default_filename
            )
            if not file_path:
                return
            
            # Salva o relatório
            save_to_excel(df, file_path)
            messagebox.showinfo("Sucesso", f"Relatório de movimentação salvo em:\n{file_path}")
        else:
            messagebox.showinfo("Sem Dados", "Nenhum dado foi retornado para o período selecionado.\nVerifique o arquivo de log para detalhes.")

    def selecionar_arquivo_db():
        desktop_path = get_desktop_path()
        path = filedialog.askopenfilename(
            title="Selecione o arquivo do banco de dados",
            filetypes=[("Firebird Database", "*.FDB"), ("Todos os arquivos", "*.*")],
            initialdir=desktop_path
        )
        if path:
            DB_PATH.set(path)
            salvar_configuracao(path)  # Salva no arquivo de configuração
            logging.info(f"📁 Banco de dados selecionado: {path}")
            label_db_status.config(text=f"Banco: {os.path.basename(path)}", fg="green")
            messagebox.showinfo("Arquivo Selecionado", f"Banco selecionado:\n{path}")

    # Criação da interface gráfica
    root = tk.Tk()
    DB_PATH = tk.StringVar()
    
    # Carrega a configuração salva
    config = carregar_configuracao()
    if config["db_path"] and os.path.exists(config["db_path"]):
        DB_PATH.set(config["db_path"])
    
    # AUMENTEI O TAMANHO DA TELA - 600x500 pixels
    root.title("Relatório de Movimentação de Estoque")
    root.geometry("600x500")
    
    # Título principal
    titulo_label = tk.Label(root, text="Relatório de Movimentação de Estoque", 
                           font=("Arial", 16, "bold"), pady=20)
    titulo_label.pack()
    
    # Frame para seleção do banco de dados
    frame_db = tk.LabelFrame(root, text="1. Seleção do Banco de Dados", padx=10, pady=10, font=("Arial", 10, "bold"))
    frame_db.pack(padx=20, pady=10, fill="x")
    
    btn_selecionar_db = tk.Button(frame_db, text="Selecionar Banco de Dados", 
                                 command=selecionar_arquivo_db, font=("Arial", 10))
    btn_selecionar_db.pack(pady=5)
    
    # Status do banco
    db_status_text = "Nenhum banco selecionado"
    db_status_color = "red"
    if DB_PATH.get():
        db_status_text = f"Banco: {os.path.basename(DB_PATH.get())}"
        db_status_color = "green"
    
    label_db_status = tk.Label(frame_db, text=db_status_text, font=("Arial", 9), fg=db_status_color)
    label_db_status.pack(pady=5)
    
    # Frame para parâmetros do relatório
    frame_parametros = tk.LabelFrame(root, text="2. Parâmetros do Relatório", padx=10, pady=10, font=("Arial", 10, "bold"))
    frame_parametros.pack(padx=20, pady=10, fill="x")
    
    # Data Inicial
    frame_data_inicial = tk.Frame(frame_parametros)
    frame_data_inicial.pack(fill="x", pady=8)
    
    tk.Label(frame_data_inicial, text="Data Inicial:", font=("Arial", 10), width=15, anchor="w").pack(side="left")
    entry_data_inicial = tk.Entry(frame_data_inicial, width=15, font=("Arial", 10))
    entry_data_inicial.pack(side="left", padx=5)
    tk.Label(frame_data_inicial, text="(DD/MM/AAAA ou DDMAA)", font=("Arial", 8), fg="gray").pack(side="left", padx=5)
    
    # Data Final
    frame_data_final = tk.Frame(frame_parametros)
    frame_data_final.pack(fill="x", pady=8)
    
    tk.Label(frame_data_final, text="Data Final:", font=("Arial", 10), width=15, anchor="w").pack(side="left")
    entry_data_final = tk.Entry(frame_data_final, width=15, font=("Arial", 10))
    entry_data_final.pack(side="left", padx=5)
    tk.Label(frame_data_final, text="(DD/MM/AAAA ou DDMAA)", font=("Arial", 8), fg="gray").pack(side="left", padx=5)
    
    # Preencher com datas padrão (primeiro dia do mês atual e data atual)
    data_inicio_padrao = datetime.now().replace(day=1).strftime('%d/%m/%Y')
    data_fim_padrao = datetime.now().strftime('%d/%m/%Y')
    
    entry_data_inicial.insert(0, data_inicio_padrao)
    entry_data_final.insert(0, data_fim_padrao)
    
    # Adicionar eventos para formatação automática quando o campo perde o foco
    entry_data_inicial.bind("<FocusOut>", formatar_data_saida_campo)
    entry_data_final.bind("<FocusOut>", formatar_data_saida_campo)
    
    # Checkbox para filtrar somente produtos com movimento
    check_somente_movimento = tk.BooleanVar(value=False)
    check_somente_movimento_frame = tk.Frame(frame_parametros)
    check_somente_movimento_frame.pack(fill="x", pady=15)
    
    tk.Checkbutton(
        check_somente_movimento_frame,
        text="Mostrar somente Produtos com movimento no período",
        variable=check_somente_movimento,
        onvalue=True,
        offvalue=False,
        font=("Arial", 10)
    ).pack(anchor="w")
    
    # Label informativo
    info_label = tk.Label(frame_parametros, text="Exemplos: 10/09/2024 ou 100924", font=("Arial", 9), fg="gray")
    info_label.pack(anchor="w")
    
    # Frame para botão de geração (COM MAIS ESPAÇO)
    frame_geracao = tk.Frame(root)
    frame_geracao.pack(pady=30)  # Aumentei o padding vertical
    
    btn_gerar = tk.Button(frame_geracao, text="Gerar Relatório de Movimentação", 
                         command=gerar_relatorio_movimentacao,
                         bg="#4CAF50", fg="white", font=("Arial", 12, "bold"),
                         padx=30, pady=12,  # Aumentei o padding do botão
                         width=25)  # Largura fixa para o botão
    btn_gerar.pack()

    root.mainloop()

if __name__ == "__main__":
    logging.info("🚀 Iniciando aplicação Relatório de Movimentação")
    main()