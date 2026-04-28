import requests
import pandas as pd

token = 'eyJhbGciOiJIUzI1NiIsInR5cCI6IkpXVCJ9.eyJjbGllbnRfY29kZSI6Ik1FVFIiLCJhdWQiOiIzNmNhYjcxNjc4ODc3MDUyOTM0NCJ9.kc9sRKdNxpFxSs1rI_bvlBBjytsh4o4Dxe3NTenu-ug'
code = '36cab716788770529344'
p_unitcode = '6'
nome_usina = 'MundoMelhor'

headers = {
    "token": token,
    "code": code,
    "unit-code": p_unitcode
}  # Define os headers da requisição, incluindo token de autenticação e código da aplicação.

# === CHAMADA 1: PEGAR TAGS ===
tag_url = "https://portalmetrion.com.br/public/tag/tag"  # URL para buscar a lista de tags da unidade.
tag_response = requests.get(tag_url, headers=headers)  # Realiza uma requisição GET à URL, passando os headers.

df = pd.DataFrame(tag_response.json()['data'])
df_new = df[['tag_codigo', 'tag_descricao']]

print(df_new)

df_new.to_excel(f'{p_unitcode} - {nome_usina}.xlsx', index=True)  # Salva o DataFrame resultante em um arquivo Excel, sem incluir o índice.