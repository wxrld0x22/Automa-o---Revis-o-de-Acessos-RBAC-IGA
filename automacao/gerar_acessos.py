import os
import pandas as pd
from openpyxl import load_workbook
from openpyxl.styles import PatternFill
from openpyxl.utils import get_column_letter

def executar_mapeamento_acessos(caminho_grupos_usuario, caminho_dados_sistema):
    CAMINHO_GRUPOS_USUARIO = caminho_grupos_usuario
    CAMINHO_BANCO_DADOS = caminho_dados_sistema
    ARQUIVO_SAIDA = 'acessos_mapeados.xlsx'

    # === Leitura dos dados ===
    dados_uxc = pd.read_excel(CAMINHO_BANCO_DADOS, sheet_name='banco-de-dados-uxc')
    descricao_uxc = pd.read_excel(CAMINHO_BANCO_DADOS, sheet_name='descricao-grupos-uxc')
    grupos_criticos = pd.read_excel(CAMINHO_BANCO_DADOS, sheet_name='grupos-criticos')
    dados_ad = pd.read_excel(CAMINHO_BANCO_DADOS, sheet_name='banco-de-dados-ad')
    dados_studio = pd.read_excel(CAMINHO_BANCO_DADOS, sheet_name='banco-de-dados-studio')
    dados_devops = pd.read_excel(CAMINHO_BANCO_DADOS, sheet_name='banco-de-dados-devops')
    grupos_usuario = pd.read_excel(CAMINHO_GRUPOS_USUARIO)

    # === Função de normalização ===
    def normalizar(col):
        return col.astype(str).str.strip().str.lower()

    # === Normalização ===
    dados_uxc['nome_tela'] = normalizar(dados_uxc['nome_tela'])
    dados_uxc['nome_grupo'] = normalizar(dados_uxc['nome_grupo'])
    descricao_uxc['nome_grupo'] = normalizar(descricao_uxc['nome_grupo'])
    descricao_uxc['descricao_grupo'] = descricao_uxc['descricao_grupo'].fillna('').astype(str).str.strip()

    grupos_usuario['nome_grupo'] = normalizar(grupos_usuario['nome_grupo'])
    grupos_usuario['sistema_grupo'] = normalizar(grupos_usuario['sistema_grupo'])

    dados_ad['nome_grupo_ad'] = normalizar(dados_ad['nome_grupo_ad'])
    dados_ad['descricao_grupo_ad'] = dados_ad['descricao_grupo_ad'].astype(str).str.strip()

    dados_studio['nome_grupo_studio'] = normalizar(dados_studio['nome_grupo_studio'])
    dados_studio['descricao_grupo_studio'] = dados_studio['descricao_grupo_studio'].astype(str).str.strip()

    dados_devops['nome_grupo_devops'] = normalizar(dados_devops['nome_grupo_devops'])
    dados_devops['descricao_grupo_devops'] = dados_devops['descricao_grupo_devops'].astype(str).str.strip()

    # === Gerar telas uxc ===
    grupos_uxc_usuario = grupos_usuario[grupos_usuario['sistema_grupo'] == 'uxc']['nome_grupo'].dropna().unique()
    filtro_uxc = (
        (dados_uxc['tela_ativa'] == 1) &
        (dados_uxc['grupo_ativo'] == 1) &
        (dados_uxc['nome_grupo'].isin(grupos_uxc_usuario))
    )
    telas_uxc = sorted(dados_uxc[filtro_uxc]['nome_tela'].dropna().unique())
    telas_df = pd.DataFrame({'nome_tela': telas_uxc})
    telas_df['necessario'] = ''

    # === Gerar acessos gerais ===
    todos_dados = []

    def processar_grupos(sistema, df_base):
        sistema_lower = sistema.lower()
        grupos = grupos_usuario[grupos_usuario['sistema_grupo'] == sistema_lower]

        for _, row in grupos.iterrows():
            nome_grupo = row['nome_grupo']
            link = row['link_grupo'] if 'link_grupo' in row and pd.notna(row['link_grupo']) else ''
            descricao = ''

            if sistema_lower == 'uxc':
                filtro = descricao_uxc[descricao_uxc['nome_grupo'] == nome_grupo]
                descricao = filtro['descricao_grupo'].values[0] if not filtro.empty else ''
            elif sistema_lower in ['ad', 'active directory']:
                filtro = df_base[df_base['nome_grupo_ad'] == nome_grupo]
                descricao = filtro['descricao_grupo_ad'].values[0] if not filtro.empty else ''
            elif sistema_lower in ['studio', 'studio']:
                filtro = df_base[df_base['nome_grupo_studio'] == nome_grupo]
                descricao = filtro['descricao_grupo_studio'].values[0] if not filtro.empty else ''
            elif sistema_lower == 'devops':
                filtro = df_base[df_base['nome_grupo_devops'] == nome_grupo]
                descricao = filtro['descricao_grupo_devops'].values[0] if not filtro.empty else ''
            else:
                descricao = ''

            todos_dados.append({
                'sistema_grupo': sistema,
                'nome_grupo': nome_grupo,
                'descricao_grupo': descricao,
                'link_grupo': link,
            })

    # Processar todos os sistemas relevantes
    processar_grupos('UXC', dados_uxc)
    processar_grupos('Active Directory', dados_ad)
    processar_grupos('Studio', dados_studio)
    processar_grupos('DevOps', dados_devops)
    processar_grupos('Sisla', pd.DataFrame())  # Vazio

    acessos_df = pd.DataFrame(todos_dados).drop_duplicates()

    # === Marcar grupo crítico ===
    grupos_criticos['nome_grupo'] = normalizar(grupos_criticos['nome_grupo'])
    grupos_criticos['sistema_grupo'] = normalizar(grupos_criticos['sistema_grupo'])

    acessos_df['grupo_critico'] = acessos_df.apply(
        lambda row: 1 if (
            (grupos_criticos['sistema_grupo'] == row['sistema_grupo'].lower()) &
            (grupos_criticos['nome_grupo'] == row['nome_grupo'].lower())
        ).any() else 0, axis=1)

    # === Responsável e Substituto ===
    def obter_responsaveis(row):
        if row['grupo_critico'] != 1:
            return '', ''
        linha = grupos_criticos[
            (grupos_criticos['sistema_grupo'] == row['sistema_grupo'].lower()) &
            (grupos_criticos['nome_grupo'] == row['nome_grupo'].lower())
        ]
        if linha.empty:
            return '', ''

        # tenta usar colunas separadas (C e D)
        resp = linha.iloc[0].get('responsavel_grupo', '')
        sub  = linha.iloc[0].get('responsavel_substituto_grupo', '')

        # fallback para formato combinado "responsavel/substituto"
        if (not resp) and isinstance(sub, str) and '/' in sub:
            partes = [p.strip() for p in sub.split('/')]
            resp = partes[0] if len(partes) > 0 else ''
            sub  = partes[1] if len(partes) > 1 else ''

        return resp, sub

    acessos_df[['responsavel_grupo', 'substituto_grupo']] = acessos_df.apply(
        obter_responsaveis, axis=1, result_type='expand')

    # === Exportar para Excel ===
    with pd.ExcelWriter(ARQUIVO_SAIDA, engine='openpyxl') as writer:
        telas_df.to_excel(writer, index=False, sheet_name='telas_uxc')
        acessos_df.to_excel(writer, index=False, sheet_name='acessos_geral')

    # === Formatação com cores (crítico/suspeito) ===
    wb = load_workbook(ARQUIVO_SAIDA)
    ws = wb['acessos_geral']

    fill_vermelho = PatternFill(start_color='FFC7CE', end_color='FFC7CE', fill_type='solid')  # Crítico
    fill_amarelo  = PatternFill(start_color='FFFACD', end_color='FFFACD', fill_type='solid')  # Suspeito

    palavras_suspeitas = [
        'admin', 'suporte', 'infra', 'powerbi', 'root',
        'squad', 'sustentacao', 'ti', 't.i', 'tecnologia', 'IAM',
        'seguranca', 'supervisor', 'coordenador', 'gerente', 'diretor',
        'n2', 'n3', 'acesso total', 'administrador', 'gestão de acessos', 'gestao de acessos'
    ]

    for row in range(2, ws.max_row + 1):
        nome_grupo = str(ws[f'B{row}'].value).lower()
        grupo_critico = ws[f'E{row}'].value

        if grupo_critico == 1:
            for col in range(1, 8):
                ws[f'{get_column_letter(col)}{row}'].fill = fill_vermelho
        elif any(p in nome_grupo for p in palavras_suspeitas):
            for col in range(1, 8):
                ws[f'{get_column_letter(col)}{row}'].fill = fill_amarelo

    wb.save(ARQUIVO_SAIDA)
    return os.path.abspath(ARQUIVO_SAIDA)
    print(f'✅ Arquivo gerado com sucesso: {ARQUIVO_SAIDA}')


if __name__ == '__main__':
    executar_mapeamento_acessos()
