import pandas as pd
import numpy as np
import os
import tkinter as tk
from tkinter import filedialog
import warnings

# Ignorar avisos para manter o terminal limp26eldor
warnings.simplefilter(action='ignore', category=FutureWarning)
pd.options.mode.chained_assignment = None

# ==============================================================================
# ⚙️ CONFIGURAÇÕES MATEMÁTICAS (NÍVEL ENGENHARIA)
# ==============================================================================

# Filtro de Saúde: Define quem entra na média ideal (baseado em YIELD: kWh/kWp)
LIMITE_SAUDE_INFERIOR = 0.5  # Deve ter pelo menos 50% do Yield da mediana
LIMITE_SAUDE_SUPERIOR = 1.5  # Não pode ter mais que 150% (erro de sensor)

# Tolerância: O desvio aceitável antes de considerar "Perda"
TOLERANCIA_PERDA = 0.02  # 2% de tolerância

def selecionar_path(msg, tipo='pasta'):
    root = tk.Tk()
    root.withdraw()
    root.attributes('-topmost', True)
    try:
        if tipo == 'pasta': path = filedialog.askdirectory(title=msg)
        else: path = filedialog.askopenfilename(title=msg)
    finally: root.destroy()
    return path

def limpar_num(x):
    """Converte string suja para float."""
    if pd.isna(x) or str(x).strip() == '': return np.nan
    if isinstance(x, (int, float)): return float(x)
    s = str(x).strip().replace('kWh', '').replace('kW', '').strip()
    try:
        if ',' in s and '.' in s: return float(s.replace('.', '').replace(',', '.'))
        elif ',' in s: return float(s.replace(',', '.'))
        return float(s)
    except: return np.nan

def normalizar_nome(t):
    if pd.isna(t): return ""
    return str(t).upper().replace(' ', '').replace('_', '').replace('-', '').strip()

def processar_usina_engenharia(caminho_csv, df_config):
    """Processa a usina usando o método exato de Yield (kWh/kWp)."""
    nome_arquivo = os.path.basename(caminho_csv)
    
    try:
        # --- 1. LEITURA DE DADOS REAIS ---
        if caminho_csv.endswith(('.xls', '.xlsx')): df = pd.read_excel(caminho_csv)
        else:
            try: df = pd.read_csv(caminho_csv, sep=';', dtype=str)
            except: df = pd.read_csv(caminho_csv, sep=',', dtype=str)

        col_time = next((c for c in df.columns if 'time' in c.lower() or 'data' in c.lower()), None)
        if col_time: df = df.set_index(col_time)
        
        # --- 2. LIMPEZA ---
        df_num = df.copy()
        for c in df_num.columns: df_num[c] = df_num[c].apply(limpar_num)
        df_num = df_num.dropna(axis=1, how='all')
        
        if df_num.empty: return None, "ERRO: Arquivo sem dados numéricos."

        # --- 3. GERAÇÃO REAL (kWh) ---
        geracao_dia = df_num.max() - df_num.min()
        if geracao_dia.sum() == 0: return None, "ALERTA: Geração ZERADA no dia."

        # --- 4. CRUZAMENTO COM O MASTER CONFIG (BUSCA PELA TAG) ---
        
        # Ordenamos as tags da maior para a menor para evitar que uma tag curta
        # dê "falso positivo" no meio do nome de uma tag maior.
        tags_config_ordenadas = sorted(df_config['Tag_Norm'].unique(), key=len, reverse=True)
        
        mapa_col_tag = {} 
        for col_real in geracao_dia.index:
            col_norm = normalizar_nome(col_real)
            # Procura qual Tag do Master Config está dentro do nome desta coluna
            for tag_norm in tags_config_ordenadas:
                if tag_norm in col_norm:
                    mapa_col_tag[col_real] = tag_norm
                    break # Achou a tag, vai para a próxima coluna

        if not mapa_col_tag:
            return None, "ERRO: Nenhuma TAG deste arquivo foi encontrada no Master Config."

        # Descobre quais Usinas estão presentes neste arquivo baseado nas tags que achamos
        tags_encontradas = list(mapa_col_tag.values())
        usinas_presentes = df_config[df_config['Tag_Norm'].isin(tags_encontradas)]['Usina_Norm'].unique()

        # Filtra o config para TODAS as usinas que apareceram neste arquivo 
        # (ex: Vai puxar "SAN REMO I" e "SAN REMO II" de uma vez só)
        config_usina = df_config[df_config['Usina_Norm'].isin(usinas_presentes)].copy()
        
        # Prepara o dicionário de geração relacionando a Tag Limpa com o Valor Real
        geracao_por_tagnorm = {mapa_col_tag[col]: valor for col, valor in geracao_dia.items() if col in mapa_col_tag}
        
        # Adiciona a geração real na tabela do config
        config_usina['Geracao_Real_kWh'] = config_usina['Tag_Norm'].map(geracao_por_tagnorm).fillna(0)
        
        # --- 5. CÁLCULO DO YIELD (kWh/kWp) ---
        # Potência dos módulos (KWP_MODULOS_INVERSOR) dita o potencial máximo de geração
        config_usina['Yield_Real'] = config_usina['Geracao_Real_kWh'] / config_usina['KWP_Limpo']
        
        # Lida com divisões por zero se a potência estiver zerada no config
        config_usina['Yield_Real'] = config_usina['Yield_Real'].replace([np.inf, -np.inf], 0).fillna(0)

        # --- 6. CÁLCULO DA REFERÊNCIA IDEAL ---
        mediana_yield = config_usina['Yield_Real'].median()
        
        filtro_bons = (config_usina['Yield_Real'] >= mediana_yield * LIMITE_SAUDE_INFERIOR) & \
                      (config_usina['Yield_Real'] <= mediana_yield * LIMITE_SAUDE_SUPERIOR)
                      
        bons = config_usina[filtro_bons]
        yield_referencia = bons['Yield_Real'].mean() if not bons.empty else config_usina['Yield_Real'].max()

        if yield_referencia == 0: return None, "ERRO: Todos os inversores falharam. Sem referência."

        # --- 7. CÁLCULO DA PERDA EXATA E INDIVIDUAL ---
        config_usina['Geracao_Esperada'] = config_usina['KWP_Limpo'] * yield_referencia
        
        # Limite tolerável para CADA inversor (Geração Esperada - 10%)
        config_usina['Limite_Aceitavel'] = config_usina['Geracao_Esperada'] * (1 - TOLERANCIA_PERDA)
        
        perda_total = 0
        detalhes = []

        for _, row in config_usina.iterrows():
            gerou = row['Geracao_Real_kWh']
            esperado = row['Geracao_Esperada']
            limite = row['Limite_Aceitavel']
            tag = row['TAG']
            skid = row.get('SKID', 'N/D')
            
            perda_inv = 0
            status = "OK"
            
            if gerou < limite:
                perda_inv = max(0, esperado - gerou)
                perda_total += perda_inv
                
                # Diagnóstico
                perc_atingido = (gerou / esperado) * 100 if esperado > 0 else 0
                if gerou == 0:
                    status = "OFFLINE/SUMIDO" if tag not in df_num.columns else "ZERADO"
                else:
                    status = f"BAIXO REND. ({perc_atingido:.0f}%)"
            
            detalhes.append({
                'Usina': row['USINA'], # Pega o nome real da usina direto da linha do Master Config
                'Arquivo': nome_arquivo,
                'SKID': skid,
                'Equipamento': row.get('EQUIPAMENTO', tag),
                'Tag': tag,
                'Potencia_kWp': row['KWP_Limpo'],
                'Yield_Calculado': round(row['Yield_Real'], 2),
                'Geracao_Real': round(gerou, 1),
                'Geracao_Ideal': round(esperado, 1),
                'Perda_kWh': round(perda_inv, 1),
                'Status': status
            })

        df_detalhe = pd.DataFrame(detalhes)
        return df_detalhe, None

    except Exception as e:
        import traceback
        # Retorna o erro exato para debug
        return None, f"ERRO ({str(e)})"

# ==============================================================================
# MAIN (EXECUÇÃO)
# ==============================================================================
if __name__ == "__main__":
    print("\n=== SISTEMA DE ANÁLISE DE PERDAS AVANÇADO (KWH/KWP) ===\n")
    
    pasta = selecionar_path("SELECIONE A PASTA COM OS DADOS DE GERAÇÃO")
    if not pasta: exit()
    
    print("SELECIONE O ARQUIVO MASTER_CONFIG.CSV OBRIGATÓRIO:")
    path_cfg = selecionar_path("SELECIONE MASTER CONFIG", 'arquivo')
    if not path_cfg:
        print("Master Config é obrigatório para esta análise. Saindo.")
        exit()

    # --- PREPARA O MASTER CONFIG ---
    try:
        if path_cfg.endswith('.xlsx'): df_config = pd.read_excel(path_cfg)
        else: 
            with open(path_cfg, 'r', encoding='utf-8', errors='ignore') as f: sep = ';' if ';' in f.readline() else ','
            df_config = pd.read_csv(path_cfg, sep=sep, dtype=str)
        
        # Garante que as colunas essenciais existam
        colunas_obrigatorias = ['USINA', 'TAG', 'KWP_MODULOS_INVERSOR']
        for col in colunas_obrigatorias:
            if col not in df_config.columns:
                raise ValueError(f"Coluna {col} não encontrada no Master Config.")

        df_config['Usina_Norm'] = df_config['USINA'].apply(normalizar_nome)
        df_config['Tag_Norm'] = df_config['TAG'].apply(normalizar_nome)
        df_config['KWP_Limpo'] = df_config['KWP_MODULOS_INVERSOR'].apply(limpar_num)
        
        # Remove linhas sem kWp válido
        df_config = df_config.dropna(subset=['KWP_Limpo'])
        df_config = df_config[df_config['KWP_Limpo'] > 0]
        
        print(">> Master Config Carregado com sucesso.\n")
    except Exception as e:
        print(f"Erro fatal no Master Config: {e}")
        input("Pressione ENTER para sair...")
        exit()

    # --- PROCESSAMENTO DOS ARQUIVOS ---
    arquivos = [f for f in os.listdir(pasta) if f.endswith(('.csv', '.xlsx', '.xls'))]
    arquivos = [f for f in arquivos if 'MASTER' not in f.upper() and 'META' not in f.upper()]
    
    df_global = pd.DataFrame()
    
    print("-" * 70)
    for arq in arquivos:
        df_res, erro = processar_usina_engenharia(os.path.join(pasta, arq), df_config)
        
        if erro:
            print(f"❌ {arq}: {erro}")
        else:
            # RELATÓRIO NO TERMINAL
            perda_tot = df_res['Perda_kWh'].sum()
            yield_ideal = df_res['Geracao_Ideal'].sum() / df_res['Potencia_kWp'].sum()
            
            falhas = df_res[df_res['Perda_kWh'] > 0]
            
            print(f"USINA: {arq}")
            print(f"   Yield de Referência: {yield_ideal:.2f} kWh/kWp")
            print(f"   Perda Total no Dia:  {perda_tot:.1f} kWh")
            
            if not falhas.empty:
                print("   ⚠ ALERTAS (Fora da Tolerância de 10%):")
                # Agrupa os alertas pelo nome do Equipamento para facilitar a leitura
                for _, row in falhas.iterrows():
                    skid_txt = f"[{row['SKID']}] " if row['SKID'] != 'N/D' else ""
                    print(f"      - {skid_txt}{row['Equipamento']} ({row['Tag']}): {row['Status']} | Perda: {row['Perda_kWh']:.1f}")
            else:
                print("   ✅ Operação Nominal (Sem perdas relevantes).")
            
            print("-" * 70)
            df_global = pd.concat([df_global, df_res])

    # --- GERAÇÃO DO RELATÓRIO EXCEL ---
    if not df_global.empty:
        try:
            caminho_excel = os.path.join(pasta, "RELATORIO_PERDAS_PRECISO.xlsx")
            with pd.ExcelWriter(caminho_excel, engine='openpyxl') as writer:
                
                # Aba 1: Resumo Executivo
                resumo = df_global.groupby(['Arquivo', 'Usina'])[['Potencia_kWp', 'Geracao_Real', 'Geracao_Ideal', 'Perda_kWh']].sum().reset_index()
                resumo['Performance_Usina_%'] = (resumo['Geracao_Real'] / resumo['Geracao_Ideal'] * 100).round(1)
                resumo = resumo.sort_values('Perda_kWh', ascending=False)
                resumo.to_excel(writer, sheet_name='Resumo Usinas', index=False)
                
                # Aba 2: Resumo por SKID (Para equipe de campo focar a manutenção)
                if 'SKID' in df_global.columns:
                    resumo_skid = df_global.groupby(['Usina', 'SKID'])[['Geracao_Real', 'Perda_kWh']].sum().reset_index()
                    resumo_skid = resumo_skid[resumo_skid['Perda_kWh'] > 0].sort_values(['Usina', 'Perda_kWh'], ascending=[True, False])
                    resumo_skid.to_excel(writer, sheet_name='Problemas por SKID', index=False)

                # Aba 3: Detalhe por Inversor
                df_global.to_excel(writer, sheet_name='Detalhe Inversores', index=False)
            
            print(f"\n📄 Planilha mestre salva em: {caminho_excel}")
            os.startfile(caminho_excel)
        except Exception as e:
            print(f"Erro ao salvar Excel: {e}")
            
    input("\nPressione ENTER para fechar...")