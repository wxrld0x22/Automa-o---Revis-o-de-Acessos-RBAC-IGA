import os
import pandas as pd
from openpyxl.styles import PatternFill
from openpyxl import load_workbook
import unicodedata

def normalizar(texto):
    if pd.isna(texto):
        return ""
    return unicodedata.normalize('NFKD', str(texto)).encode('ASCII', 'ignore').decode('utf-8').strip().lower()

def executar_grupos_uxc(caminho_acessos_formatado, caminho_dados_sistema):
    arq_acessos = caminho_acessos_formatado
    arq_dados = caminho_dados_sistema

    for arquivo in [arq_acessos, arq_dados]:
        if not os.path.exists(arquivo):
            raise FileNotFoundError(f"Arquivo não encontrado: {arquivo}")

    # Lê os dados
    telas_uxc = pd.read_excel(arq_acessos, sheet_name='telas_uxc')
    acessos_geral = pd.read_excel(arq_acessos, sheet_name='acessos_geral')
    bd_uxc = pd.read_excel(arq_dados, sheet_name='banco-de-dados-uxc')
    grupos_criticos = pd.read_excel(arq_dados, sheet_name='grupos-criticos')

    # Normalização
    telas_uxc.columns = [col.strip().lower() for col in telas_uxc.columns]
    acessos_geral.columns = [col.strip().lower() for col in acessos_geral.columns]
    bd_uxc.columns = [col.strip().lower() for col in bd_uxc.columns]
    grupos_criticos.columns = [col.strip().lower() for col in grupos_criticos.columns]

    # Telas marcadas como "sim"
    telas_necessarias = telas_uxc[telas_uxc['necessario'].astype(str).str.lower() == 'sim']
    nome_telas_necessarias = telas_necessarias['nome_tela'].dropna().unique()
    telas_norm = [normalizar(t) for t in nome_telas_necessarias]

    # Normaliza colunas necessárias
    bd_uxc['tela_norm'] = bd_uxc['nome_tela'].apply(normalizar)
    bd_uxc['grupo_norm'] = bd_uxc['nome_grupo'].apply(normalizar)
    grupos_criticos['grupo_norm'] = grupos_criticos['nome_grupo'].apply(normalizar)

    # Grupos uxc do usuário (presentes na aba acessos_geral)
    grupos_usuario_uxc = acessos_geral['nome_grupo'].dropna().unique()
    grupos_usuario_norm = [normalizar(g) for g in grupos_usuario_uxc]

    # Verifica se algum grupo crítico seria incluído (antes da filtragem)
    grupos_com_tela = bd_uxc[(bd_uxc['tela_norm'].isin(telas_norm)) & (bd_uxc['grupo_norm'].isin(grupos_usuario_norm))]
    grupos_com_tela_norm = grupos_com_tela['grupo_norm'].unique()
    criticos_detectados = [g for g in grupos_com_tela_norm if g in grupos_criticos['grupo_norm'].values]

    palavras_suspeitas = [
        'admin', 'suporte', 'infra', 'powerbi', 'root',
        'squad', 'sustentacao', 'ti', 't.i', 'tecnologia', 'IAM',
        'seguranca', 'supervisor', 'coordenador', 'gerente', 'diretor',
        'n2', 'n3', 'acesso total', 'administrador', 'gestão de acessos', 'gestao de acessos'
    ]

    def eh_suspeito(grupo):
        return any(palavra in grupo for palavra in palavras_suspeitas)

    grupos_resultado = []
    for _, linha in grupos_com_tela.iterrows():
        if linha['grupo_norm'] not in grupos_criticos['grupo_norm'].values:
            grupos_resultado.append({
                'nome_grupo': linha['nome_grupo'],
                'tela': linha['nome_tela'],
                'suspeito': 'Sim' if eh_suspeito(linha['grupo_norm']) else ''
            })

    resultado_df = pd.DataFrame(grupos_resultado)
    resultado_df = resultado_df.drop_duplicates(subset=['nome_grupo'])

    if 'tela' in resultado_df.columns:
        resultado_df = resultado_df.drop(columns=['tela'])

    resultado_df.to_excel('grupos_das_telas_uxc.xlsx', index=False)

    wb = load_workbook('grupos_das_telas_uxc.xlsx')
    ws = wb.active
    fill_amarelo = PatternFill(start_color="FFFACD", end_color="FFFACD", fill_type="solid")

    for row in ws.iter_rows(min_row=2, max_row=ws.max_row, min_col=2, max_col=2):
        for cell in row:
            if cell.value == 'Sim':
                for c in ws[cell.row]:
                    c.fill = fill_amarelo

    wb.save('grupos_das_telas_uxc.xlsx')

 
    logs = []
    if criticos_detectados:
        logs.append("Removendo grupos críticos...")
    logs.append("O arquivo 'grupos_das_telas_uxc.xlsx' foi gerado com sucesso com base nos grupos do uxc já atribuídos ao usuário!")
    arquivo_saida = os.path.abspath('grupos_das_telas_uxc.xlsx')
    logs.append(f"Arquivo gerado em: {arquivo_saida}")
    return logs



