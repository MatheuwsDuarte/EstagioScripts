import pandas as pd
import numpy as np
import os
import tkinter as tk
from tkinter import filedialog, messagebox
import warnings

warnings.simplefilter(action='ignore', category=FutureWarning)
warnings.simplefilter(action='ignore', category=UserWarning) # Ignora o aviso de estilo do openpyxl

def selecionar_arquivo():
    root = tk.Tk()
    root.withdraw()
    root.attributes('-topmost', True)
    caminho = filedialog.askopenfilename(
        title="Selecione a exportação dos Inversores (CSV ou Excel)",
        filetypes=[("Arquivos CSV", "*.csv"), ("Arquivos Excel", "*.xlsx *.xls")]
    )
    root.destroy()
    return caminho

def carregar_dados_limpos(caminho):
    """Lê o ficheiro e ignora as linhas de cabeçalho inúteis até achar as colunas reais."""
    try:
        if caminho.endswith('.csv'):
            # Procura a linha onde o cabeçalho real começa para CSV
            with open(caminho, 'r', encoding='utf-8', errors='ignore') as f:
                for i, linha in enumerate(f):
                    if 'Tempo do início:' in linha or 'Nome do dispositivo' in linha:
                        skip_linhas = i
                        break
                else:
                    skip_linhas = 0
            df = pd.read_csv(caminho, skiprows=skip_linhas)
        else:
            # Procura a linha onde o cabeçalho real começa para EXCEL
            df_temp = pd.read_excel(caminho, header=None, nrows=20)
            skip_linhas = 0
            for i, row in df_temp.iterrows():
                # Verifica se alguma célula desta linha contém o texto chave
                if row.astype(str).str.contains('Tempo do início:|Nome do dispositivo', na=False, case=False).any():
                    skip_linhas = i
                    break
            df = pd.read_excel(caminho, skiprows=skip_linhas)
            
        # Limpa espaços em branco ocultos nos nomes das colunas por segurança
        df.columns = df.columns.str.strip()
        return df
    except Exception as e:
        messagebox.showerror("Erro de Leitura", f"Erro ao processar o arquivo: {e}")
        exit()

def desacumular_energia_diaria(serie):
    """
    Fórmula exata pedida: Transforma o acumulado total em acumulado diário.
    1. Calcula a diferença do ponto atual para o anterior.
    2. Se for negativo (inversor reiniciou), limita a 0.
    3. O primeiro ponto do dia é forçado a 0.
    4. Faz a soma cumulativa dessas diferenças ao longo do dia.
    """
    diferenca = serie.diff().clip(lower=0) 
    diferenca.iloc[0] = 0  # Começa o dia sempre no zero
    return diferenca.cumsum()

if __name__ == "__main__":
    print("=== GERADOR DE TABELAS SCADA (DESACUMULADOR) ===")
    
    arquivo = selecionar_arquivo()
    if not arquivo:
        print("Operação cancelada.")
        exit()
        
    print(f"A processar o arquivo: {os.path.basename(arquivo)}...")
    
    # 1. Carregar os dados ignorando o cabeçalho "lixo"
    df = carregar_dados_limpos(arquivo)
    
    # Garantir que a coluna de data é datetime
    df['Tempo do início:'] = pd.to_datetime(df['Tempo do início:'], errors='coerce')
    df = df.dropna(subset=['Tempo do início:'])
    
    # 2. Identificar sensores (todas as colunas numéricas que não são cabeçalhos descritivos)
    colunas_ignoradas = ['Nome local', 'Dom. gerenc.', 'Nome do dispositivo', 'Tempo do início:']
    sensores_disponiveis = [col for col in df.columns if col not in colunas_ignoradas]
    
    for s in sensores_disponiveis:
        # Força conversão para número, caso venha com vírgulas ou texto sujo
        df[s] = pd.to_numeric(df[s].astype(str).str.replace(',', '.'), errors='coerce')

    # 3. Tabela Dinâmica (Pivot)
    # Linhas = Tempo | Colunas = Inversores | Valores = Sensores
    print("A criar Tabela Dinâmica...")
    df_pivot = df.pivot_table(index='Tempo do início:', columns='Nome do dispositivo', values=sensores_disponiveis)
    
    # 4. Desacumular a Energia
    df_processado = df_pivot.copy()
    
    print("A desacumular Rendimento por dia e por inversor...")
    for coluna in df_pivot.columns:
        nome_sensor, nome_inversor = coluna
        
        # Identifica se a coluna é o Rendimento/Energia que precisa ser desacumulado
        if 'Rendimento' in nome_sensor or 'Energy' in nome_sensor or 'Yield' in nome_sensor:
            # Agrupa os dados do inversor por DIA (Data) e aplica a fórmula de desacumulação
            df_processado[coluna] = df_pivot[coluna].groupby(df_pivot.index.date).transform(desacumular_energia_diaria)
            
    # 5. Formatação para o SCADA (AGRUPADO POR INVERSOR)
    
    # Inverte a hierarquia: Inversor passa a ser o nível principal, Sensor o secundário.
    # Em seguida, ordena para que todas as colunas do "Inversor 1" fiquem juntas.
    df_processado = df_processado.swaplevel(axis=1).sort_index(axis=1)
    
    # Transforma as colunas multi-nível num nome único: "Sensor - Inversor"
    novas_colunas = [f"{sensor} - {inversor}" for inversor, sensor in df_processado.columns]
    df_processado.columns = novas_colunas
    
    # Adiciona a data como uma coluna normal
    df_export = df_processado.reset_index()
    
    # Cria a LINHA EM BRANCO no topo para inserir as TAGs
    linha_tags = pd.DataFrame([[np.nan] * len(df_export.columns)], columns=df_export.columns)
    df_export = pd.concat([linha_tags, df_export]).reset_index(drop=True)
    
    # Dica visual na primeira célula
    df_export.iloc[0, 0] = "-> COLOQUE AS TAGS AQUI <-"
    
    # 6. Salvar Arquivo
    nome_saida = arquivo.replace('.csv', '_SCADA_TRATADO.csv').replace('.xlsx', '_SCADA_TRATADO.csv')
    df_export.to_csv(nome_saida, sep=';', decimal=',', index=False, encoding='utf-8-sig')
    
    print(f"\n✅ Concluído! Arquivo formatado guardado em:\n{nome_saida}")