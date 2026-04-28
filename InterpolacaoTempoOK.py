import pandas as pd
import numpy as np
import matplotlib.pyplot as plt
import matplotlib.dates as mdates
import re
import os
import tkinter as tk
from tkinter import filedialog, simpledialog, messagebox
import warnings

# Ignorar avisos de compatibilidade do pandas para manter o terminal limpo
warnings.simplefilter(action='ignore', category=FutureWarning)

# ==============================================================================
# 1. MÓDULO DE INTERFACE E VALIDAÇÃO (GUI)
# ==============================================================================

def get_root():
    root = tk.Tk()
    root.withdraw() 
    root.attributes('-topmost', True) 
    return root

def perguntar_arquivo():
    root = get_root()
    caminho = filedialog.askopenfilename(
        title="Selecione a Planilha de Dados (Datalogger/SCADA/Tempook)",
        filetypes=[("Arquivos Excel/CSV", "*.xlsx *.xls *.csv")],
        parent=root
    )
    root.destroy()
    if not caminho:
        messagebox.showwarning("Aviso", "Nenhum arquivo selecionado. O programa será encerrado.")
        exit()
    return caminho

def perguntar_numero(titulo, mensagem, valor_padrao=None):
    root = get_root()
    while True:
        try:
            valor = simpledialog.askstring(titulo, mensagem, initialvalue=valor_padrao, parent=root)
            if valor is None: 
                root.destroy()
                exit()
            if valor.strip() == "" and valor_padrao is not None:
                root.destroy()
                return int(valor_padrao)
            
            numero = int(valor)
            root.destroy()
            return numero
        except ValueError:
            messagebox.showerror("Erro de Entrada", "Por favor, digite apenas números inteiros.", parent=root)

def perguntar_texto(titulo, mensagem, valor_padrao=None):
    root = get_root()
    while True:
        valor = simpledialog.askstring(titulo, mensagem, initialvalue=valor_padrao, parent=root)
        if valor is None: 
            root.destroy()
            exit()
        
        # Agora permite retornar texto vazio, sem dar aviso de erro.
        root.destroy()
        return valor.strip()

def perguntar_opcao(titulo, mensagem, opcoes_validas):
    root = get_root()
    while True:
        valor = simpledialog.askstring(titulo, mensagem, parent=root)
        if valor is None: 
            root.destroy()
            exit()
        if valor.strip() in opcoes_validas:
            root.destroy()
            return valor.strip()
        else:
            messagebox.showerror("Opção Inválida", f"Por favor, digite uma das opções: {', '.join(opcoes_validas)}", parent=root)

def salvar_arquivo_gui(df, nome_sugerido):
    root = get_root()
    caminho = filedialog.asksaveasfilename(
        title="Salvar Arquivo Processado",
        initialfile=nome_sugerido,
        defaultextension=".csv",
        filetypes=[("Arquivo CSV", "*.csv")],
        parent=root
    )
    root.destroy()
    
    if caminho:
        try:
            df.to_csv(caminho, sep=';', decimal=',', index=False, encoding='utf-8-sig')
            messagebox.showinfo("Sucesso", f"Arquivo salvo com sucesso em:\n{caminho}")
            print(f"Arquivo salvo: {caminho}")
        except Exception as e:
            messagebox.showerror("Erro Crítico", f"Não foi possível salvar o arquivo.\nErro: {e}")
    else:
        print("Salvamento cancelado.")

# ==============================================================================
# 2. MÓDULO DE PROCESSAMENTO DE DADOS (ENGINEERING CORE)
# ==============================================================================

def limpar_dado_numerico(valor):
    if pd.isna(valor) or str(valor).strip() in ['', '-', 'null', 'nan']: return np.nan
    s = str(valor).strip()
    s = re.sub(r'[^\d.,-]', '', s)
    if s == '': return np.nan
    
    if ',' in s:
        s = s.replace('.', '').replace(',', '.')
    try: return float(s)
    except: return np.nan

def carregar_dataframe(caminho):
    try:
        if caminho.endswith(('.xlsx', '.xls')):
            # --- NOVO: INTELIGÊNCIA TEMPOOK ---
            xl = pd.ExcelFile(caminho)
            
            # Procura aba que contenha 'GPOA' no nome (para ser resiliente a espaços)
            abas_tempook = [aba for aba in xl.sheet_names if 'GPOA' in aba.upper()]
            
            if abas_tempook:
                aba_alvo = abas_tempook[0]
                print(f"\n[+] Planilha Tempook detectada! Lendo apenas a aba: '{aba_alvo}'")
                df = xl.parse(aba_alvo)
                
                # Procura as colunas exatas
                col_data = next((c for c in df.columns if 'DATA E HORA' in str(c).upper()), None)
                col_tokobs = next((c for c in df.columns if 'TOKOBS' in str(c).upper()), None)
                
                if col_data and col_tokobs:
                    df = df[[col_data, col_tokobs]] # Recorta só o que importa
                    print("[+] Colunas 'DATA E HORA' e 'TOKOBS' isoladas com sucesso.")
                    return df
                else:
                    print("[-] Aviso: Aba GPOA encontrada, mas não achei as colunas alvo. Carregando tudo...")
            
            # Se não for Tempook (ou falhar a busca acima), carrega normal
            return pd.read_excel(caminho, header=0)
            
        else:
            try:
                df = pd.read_csv(caminho, sep=';', dtype=str)
                if len(df.columns) < 2: raise ValueError
                return df
            except: return pd.read_csv(caminho, sep=',', dtype=str)
    except Exception as e:
        messagebox.showerror("Erro de Leitura", f"Falha ao ler o arquivo:\n{e}")
        exit()

def detectar_e_converter_data(serie):
    try:
        primeiro_valor = serie.dropna().astype(str).iloc[0]
        if re.match(r'^\d{4}', primeiro_valor.strip()):
            print(">> Formato de Data: ISO (AAAA-MM-DD)")
            return pd.to_datetime(serie, dayfirst=False, errors='coerce')
        else:
            print(">> Formato de Data: BRASILEIRO (DD/MM/AAAA)")
            return pd.to_datetime(serie, dayfirst=True, errors='coerce')
    except:
        return pd.to_datetime(serie, errors='coerce')
    
def padronizar_limites_diarios(df_final, janela_str):
    """Garante cobertura total (mesmo para vários dias) e zera as noites de forma estrita."""
    if df_final is None or df_final.empty: return df_final
        
    # 1. Identifica o primeiro e o último dia do dataset
    data_inicio = df_final.index.min().normalize() # Ex: 2023-10-01 00:00:00
    data_fim = df_final.index.max().normalize() + pd.Timedelta(hours=23, minutes=59) # Ex: 2023-10-03 23:59:00
    
    # 2. Cria um índice contínuo cobrindo TODOS os dias
    idx_completo = pd.date_range(start=data_inicio, end=data_fim, freq=janela_str)
    
    # 3. Reindexa (Cria linhas vazias para horários/dias que não vieram do datalogger)
    df_final = df_final.reindex(idx_completo)
    
    # 4. Corte noturno (aplica a todos os dias simultaneamente)
    df_final.loc[df_final.index.hour < 5] = 0
    df_final.loc[df_final.index.hour >= 19] = 0
    
    # 5. Interpola para ligar o último ponto do dia ao zero da noite
    df_final = df_final.interpolate(method='time')
    
    df_final = df_final.fillna(0)
    df_final[df_final < 0] = 0
    
    return df_final

# ==============================================================================
# 3. FLUXO PRINCIPAL (MAIN)
# ==============================================================================

if __name__ == "__main__":
    caminho_arquivo = perguntar_arquivo()
    
    # Nova interface de opções com termos técnicos
    msg_metodo = (
        " ENGENHARIA DE INTERPOLAÇÃO\n\n"
        " [1] PCHIP Híbrido (Vizinhos + Curva Física PCHIP) - Ideal para Irradiação\n"
        " [2] LINEAR por Tempo (Seguro, ponto a ponto) - Ideal para Potência/Energia\n"
        " [3] NENHUM (Apenas formatação e limpeza) "
    )
    op_metodo = perguntar_opcao("Configuração 1/5", msg_metodo, ['1', '2', '3'])
    
    metodo = 'pchip_hibrido'
    if op_metodo == '2': metodo = 'linear'
    elif op_metodo == '3': metodo = 'nenhum'
    
    max_gap = perguntar_numero(" Configuração 2/5", "Tolerância máxima para falhas de comunicação (minutos): ", "60")
    janela_val = perguntar_numero(" Configuração 3/5", "Granularidade da API / Janelamento (minutos): ", "5")
    janela_str = f"{janela_val}min"
    
    msg_saida = (
        " FORMATO DE BANCO DE DADOS\n\n "
        " [1] Matriz (Colunas por Equipamento)\n "
        " [2] Time-Series / SCADA (time | tag | value)\n "
    )
    op_saida = perguntar_opcao("Configuração 4/5", msg_saida, ['1', '2'])
    tipo_sistema = 'ts_db' if op_saida == '2' else 'matriz'
    
    nome_tag = perguntar_texto(
        " Configuração 5/5", 
        "Prefixo da TAG\n(Deixe em BRANCO para usar os nomes exatos das colunas do arquivo): ", 
        "" # Inicia vazio por padrão
    )

    # --- PROCESSAMENTO ---
    print(f"\nProcessando: {os.path.basename(caminho_arquivo)}...")
    
    df = carregar_dataframe(caminho_arquivo)
    col_tempo = df.columns[0]
    df.rename(columns={col_tempo: 'datetime'}, inplace=True)
    df['datetime'] = detectar_e_converter_data(df['datetime'])
    df = df.dropna(subset=['datetime'])
    
    # --- NOVO: FILTRO DO DIA ATUAL (Corta o 00:00 do dia seguinte da Tempook) ---
    if not df.empty:
        # Pega a data do primeiro registro (que é o "dia atual" do relatório)
        dia_alvo = df['datetime'].iloc[0].date()
        linhas_antes = len(df)
        
        # Mantém apenas as linhas que pertencem a esse dia exato
        df = df[df['datetime'].dt.date == dia_alvo]
        
        linhas_depois = len(df)
        if linhas_antes != linhas_depois:
            print(f"[!] Limpeza: {linhas_antes - linhas_depois} linha(s) do dia seguinte (00:00) removida(s).")
    # ----------------------------------------------------------------------------
    
    for col in df.columns[1:]:
        df[col] = df[col].apply(limpar_dado_numerico)
    
    df = df.groupby('datetime').first()
    df = df.between_time('00:00', '23:59')
    
    df_resampled = df.resample(janela_str).mean()
    df_final = df_resampled.copy()
    limit_janelas = int(max_gap / janela_val)
    
    # =========================================================
    # LÓGICA ESTATÍSTICA DE RECOMPOSIÇÃO (ENGINEERING TIER)
    # =========================================================
    
    if metodo == 'pchip_hibrido':
        # 1. Preenche Gaps pequenos de Inversores isolados usando Vizinhança
        media_horizontal = df_final.mean(axis=1)
        for col in df_final.columns:
            df_final[col] = df_final[col].fillna(media_horizontal)
            
        # 2. PCHIP: Piecewise Cubic Hermite Interpolating Polynomial
        try:
            df_poly = df_final.interpolate(method='pchip', limit=limit_janelas, limit_direction='forward')
        except:
            df_poly = df_final.copy()
            
        if df_poly is not None:
            df_poly[df_poly < 0] = np.nan
            
        # 3. Fallback final pelo relógio
        df_final = df_poly.interpolate(method='time', limit=limit_janelas, limit_direction='both')

    elif metodo == 'linear':
        df_final = df_final.interpolate(method='time', limit=limit_janelas, limit_direction='forward')

    # Trava Final Noturna e Estrutural
    if df_final is not None and metodo != 'nenhum':
        df_final[df_final < 0] = 0
        df_final = padronizar_limites_diarios(df_final, janela_str)
        df_final = df_final.round(2)

    # --- ETAPA 3: FORMATAÇÃO DE SAÍDA ---
    df_export = df_final.reset_index()

    if tipo_sistema == 'matriz':
        col_data = df_export.columns[0]
        df_export.rename(columns={col_data: 'datetime'}, inplace=True)
        df_export['datetime'] = df_export['datetime'].dt.strftime('%d/%m/%Y %H:%M:%S')
        if len(df_export.columns) == 2:
            df_export.columns = ['datetime', nome_tag]
            
    else:
        col_data_antigo = df_export.columns[0]
        df_export = df_export.melt(id_vars=[col_data_antigo], var_name='origem_temp', value_name='value')
        
        if nome_tag == "":
            df_export['tag'] = df_export['origem_temp']
        else:
            if len(df_final.columns) > 1:
                df_export['tag'] = nome_tag + "_" + df_export['origem_temp']
            else:
                df_export['tag'] = nome_tag
                
        df_export.rename(columns={col_data_antigo: 'time'}, inplace=True)
        df_export['time'] = df_export['time'].dt.strftime('%Y-%m-%d %H:%M:%S')
        df_export = df_export[['time', 'tag', 'value']].dropna()

    # --- ETAPA 4: GRÁFICO (AUDITORIA VISUAL) ---
    if not df_final.empty and df_final.count().sum() > 0:
        plt.style.use('dark_background')
        fig, ax = plt.subplots(figsize=(12, 6))
        
        for col in df_final.columns:
            if df_final[col].count() > 0:
                ax.plot(df_final.index, df_final[col], label=col, linewidth=1.5, alpha=0.8)
        
        ax.set_title(f"Auditoria de Recomposição: {metodo.upper()} (Gap Máx: {max_gap}min)", color='white', fontsize=14)
        ax.xaxis.set_major_formatter(mdates.DateFormatter('%H:%M'))
        ax.set_xlabel("Horário Local")
        ax.set_ylabel("Grandeza Física")
        ax.grid(True, alpha=0.2, linestyle='--')
        
        if len(df_final.columns) > 10:
            ax.legend(bbox_to_anchor=(1.02, 1), loc='upper left', fontsize='small')
        else:
            ax.legend(loc='best')
            
        plt.tight_layout()
        plt.show()
    else:
        messagebox.showwarning("Aviso", "O arquivo não contém dados suficientes para gerar o gráfico de auditoria.")

    # --- ETAPA 5: EXPORTAÇÃO ---
    nome_base = os.path.splitext(os.path.basename(caminho_arquivo))[0]
    nome_sugerido = f"TRATADO_{tipo_sistema.upper()}_{nome_base}.csv"
    salvar_arquivo_gui(df_export, nome_sugerido)