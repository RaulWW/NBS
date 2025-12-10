import pandas as pd
import numpy as np
import re

# ==============================================================================
# CONFIGURAÇÕES
# ==============================================================================
CONFIG = {
    # Ajuste o caminho se necessário (use r'' para evitar problemas com barras)
    'caminho_entrada': r'C:\Users\RAUL\Desktop\NBS\tabela.xlsx', 
    'caminho_saida':   r'C:\Users\RAUL\Desktop\NBS\carga_nbs_v3_completa.sql',
    'nome_aba':        'tabela geral', # Nome da aba no Excel
    'tabela_banco':    'NBS'
}

# Mapeamento EXATO dos nomes que estão no seu arquivo Excel/CSV
COLUNAS_EXCEL = {
    'lc':        'Item LC 116',
    'nbs':       'NBS',
    'onerosa':   'PS ONEROSA? (S/N)',
    'exterior':  'ADQ EXTERIOR? (S/N)',
    'indop':     'INDOP',
    'classtrib': 'cClassTrib',
    'descricao': 'DESCRIÇÃO'
}

# ==============================================================================
# FUNÇÕES
# ==============================================================================
def limpar_apenas_numeros(valor):
    """Remove tudo que não for dígito 0-9"""
    if not valor: return ''
    return re.sub(r'[^0-9]', '', str(valor))

def processar_arquivo():
    print(f"> Lendo arquivo: {CONFIG['caminho_entrada']}...")
    
    try:
        # Tenta ler como Excel primeiro
        try:
            df = pd.read_excel(CONFIG['caminho_entrada'], sheet_name=CONFIG['nome_aba'], dtype=str)
        except:
            # Se falhar, tenta como CSV (caso você tenha salvo como csv)
            print("> Aviso: Falha ao abrir como Excel, tentando como CSV...")
            df = pd.read_csv(CONFIG['caminho_entrada'], dtype=str, encoding='utf-8', sep=';') # Ajuste sep se precisar

        # Remove espaços extras dos nomes das colunas
        df.columns = [str(c).strip() for c in df.columns]

        # Verifica se as colunas essenciais existem
        for chave, nome_col in COLUNAS_EXCEL.items():
            if nome_col not in df.columns:
                # Tenta achar uma coluna parecida (case insensitive)
                col_encontrada = next((c for c in df.columns if nome_col.upper() in str(c).upper()), None)
                if col_encontrada:
                    print(f"> Mapeando coluna '{nome_col}' -> '{col_encontrada}'")
                    COLUNAS_EXCEL[chave] = col_encontrada
                else:
                    if chave == 'descricao':
                         pass 
                    else:
                        print(f"ERRO: Coluna '{nome_col}' não encontrada no arquivo!")
                        print(f"Colunas disponíveis: {list(df.columns)}")
                        return

        # Busca descrição dinâmica se não achou exata
        col_desc = COLUNAS_EXCEL.get('descricao')
        if not col_desc or col_desc not in df.columns:
             col_desc = next((c for c in df.columns if any(x in str(c).upper() for x in ['DESCRIÇÃO', 'DESCRICAO', 'SERVIÇO'])), None)

        # Preenche vazios (fill down) para células mescladas do Excel
        for col in df.columns:
            df[col] = df[col].replace(r'^\s*$', np.nan, regex=True).ffill()

        print("> Gerando SQL...")
        
        # Controle de duplicatas (Par NBS + LC)
        pares_processados = set()
        count = 0
        linhas_ignoradas = 0
        
        with open(CONFIG['caminho_saida'], 'w', encoding='ANSI') as f:
            f.write(f"-- CARGA COMPLETA (MUITOS PARA MUITOS): {CONFIG['tabela_banco']}\n")

            for index, row in df.iterrows():
                try:
                    # --- 1. TRATAMENTO NBS ---
                    raw_nbs = str(row.get(COLUNAS_EXCEL['nbs'], ''))
                    val_nbs = limpar_apenas_numeros(raw_nbs)
                    
                    # Validação Básica: NBS tem que ter números
                    if not val_nbs or len(val_nbs) < 5: 
                        continue

                    # --- 2. TRATAMENTO LC 116 ---
                    # Remove pontos, virgulas, deixa apenas numeros
                    val_lc = limpar_apenas_numeros(str(row.get(COLUNAS_EXCEL['lc'], '0000')))
                    
                    # Garante 4 digitos (ex: 101 -> 0101)
                    if len(val_lc) < 4 and val_lc != '0': val_lc = val_lc.zfill(4)
                    if not val_lc or val_lc == '0' or val_lc == '00': val_lc = '0000'

                    # --- 3. CONTROLE DE DUPLICATAS (CRÍTICO) ---
                    chave_unica = f"{val_nbs}|{val_lc}"
                    
                    if chave_unica in pares_processados:
                        linhas_ignoradas += 1
                        continue # Pula esta linha, pois já geramos um INSERT igual
                    
                    pares_processados.add(chave_unica)

                    # --- 4. DEMAIS CAMPOS ---
                    val_desc = str(row.get(col_desc, 'SEM DESCRICAO')).strip().replace("'", "''") if col_desc else 'SEM DESCRICAO'
                    
                    # Lógica S/N (Sim/Não)
                    raw_ext = str(row.get(COLUNAS_EXCEL['exterior'], 'N')).upper()
                    val_ext = 'S' if raw_ext.startswith('S') or raw_ext == 'SIM' else 'N'
                    
                    raw_one = str(row.get(COLUNAS_EXCEL['onerosa'], 'S')).upper()
                    val_one = 'S' if raw_one.startswith('S') or raw_one == 'SIM' else 'N'
                    
                    val_indop = str(row.get(COLUNAS_EXCEL['indop'], '100301')).strip()
                    
                    raw_ct = str(row.get(COLUNAS_EXCEL['classtrib'], '000001'))
                    val_classtrib = limpar_apenas_numeros(raw_ct)
                    if not val_classtrib: val_classtrib = '000001'

                    # --- 5. GERA O INSERT ---
                    vals = f"'{val_lc}', '{val_nbs}', '{val_desc}', '{val_ext}', '{val_one}', '{val_indop}', '{val_classtrib}'"
                    f.write(f"INSERT INTO {CONFIG['tabela_banco']} (CODIGO_LC116, CODIGO_NBS, DESCRICAO, ADQ_EXTERIOR, PRESTACAO_ONEROSA, INDICADOR_OPERACAO, CODIGO_CLASSIFICACAO_TRIBUTARIA) VALUES ({vals});\n")
                    count += 1
                
                except Exception as ex_linha:
                    print(f"Erro na linha {index}: {ex_linha}")
                    continue

            f.write("\nCOMMIT WORK;")

        print(f"\nSUCESSO! {count} registros gerados.")
        print(f"Linhas duplicadas ignoradas (segurança): {linhas_ignoradas}")
        print(f"Confira: {CONFIG['caminho_saida']}")

    except Exception as e:
        print(f"\nERRO: {e}")

if __name__ == "__main__":
    processar_arquivo()
    input("\nPressione Enter para sair...")