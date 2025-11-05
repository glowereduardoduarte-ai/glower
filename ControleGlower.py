#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
ControleGlower - Sistema de Controle de Lançamentos
Envia email com lançamentos do dia e pendentes de conciliação
"""

import pandas as pd
import smtplib
from email.mime.text import MIMEText
from email.mime.multipart import MIMEMultipart
from datetime import datetime, date, timedelta
import os
import re
import pdfplumber
from pathlib import Path
from PIL import Image
import pytesseract

# ================================================================================
# CONFIGURAÇÕES - AJUSTE CONFORME NECESSÁRIO
# ================================================================================

# Credenciais Gmail
EMAIL_REMETENTE = "glower.eduardo.duarte@gmail.com"
SENHA_APP = "svgs bndb rbbd enne"
EMAIL_DESTINATARIO = "glower.eduardo.duarte@gmail.com"

# Caminhos dos arquivos
CAMINHO_PLANILHA = os.path.expanduser("~/Desktop/Gastos Familiares - IA.xlsx")
PASTA_COMPROVANTES = os.path.expanduser("~/Desktop/Comprovantes")

# Feriados nacionais de 2025
FERIADOS_2025 = [
    (1, 1), (2, 24), (2, 25), (4, 18), (4, 21), (5, 1),
    (6, 19), (9, 7), (10, 12), (11, 2), (11, 15), (11, 20), (12, 25),
]

# ================================================================================
# FUNÇÕES AUXILIARES
# ================================================================================

def eh_feriado(data):
    """Verifica se uma data é feriado"""
    return (data.month, data.day) in FERIADOS_2025

def eh_dia_util(data):
    """Verifica se uma data é dia útil (não é sábado, domingo ou feriado)"""
    return data.weekday() < 5 and not eh_feriado(data)

def obter_dias_a_processar():
    """
    Retorna lista de datas a processar (hoje + acúmulo de finais de semana)
    Se hoje é segunda-feira, inclui sábado e domingo
    """
    hoje = date.today()
    dias_processar = [hoje]

    if hoje.weekday() == 0:  # Segunda-feira
        dias_processar.append(hoje - timedelta(days=1))  # Domingo
        dias_processar.append(hoje - timedelta(days=2))  # Sábado

    return dias_processar

# ================================================================================
# FUNÇÕES DE LEITURA DE COMPROVANTES
# ================================================================================

def extrair_valor_de_texto(texto):
    """Extrai valor monetário de um texto (formato brasileiro)"""
    padroes = [
        r'R\$\s*([0-9]{1,3}(?:\.[0-9]{3})*(?:,[0-9]{2}))',
        r'([0-9]{1,3}(?:\.[0-9]{3})*,[0-9]{2})',
        r'Valor.*?R\$\s*([0-9]{1,3}(?:\.[0-9]{3})*(?:,[0-9]{2}))',
    ]

    for padrao in padroes:
        match = re.search(padrao, texto, re.IGNORECASE)
        if match:
            valor_str = match.group(1).replace('.', '').replace(',', '.')
            return float(valor_str)

    return None

def ler_comprovante_pdf(arquivo):
    """Lê um arquivo PDF e extrai o valor (com suporte a PDFs-imagem via OCR)"""
    try:
        with pdfplumber.open(arquivo) as pdf:
            texto = ""
            for pagina in pdf.pages:
                texto += pagina.extract_text() or ""

            # Se não extraiu texto, pode ser PDF-imagem - tentar OCR
            if not texto or len(texto.strip()) < 10:
                print(f"   🔍 PDF sem texto detectável, tentando OCR em {arquivo.name}...")
                try:
                    for i, pagina in enumerate(pdf.pages):
                        img = pagina.to_image(resolution=300)
                        pil_image = img.original
                        texto_ocr = pytesseract.image_to_string(pil_image, lang='por')
                        texto += texto_ocr + "\n"

                    if texto:
                        print(f"   ✅ OCR aplicado com sucesso em {arquivo.name}")
                except Exception as e_ocr:
                    print(f"   ⚠️  Erro ao aplicar OCR no PDF {arquivo.name}: {e_ocr}")

            valor = extrair_valor_de_texto(texto)
            return valor, texto[:200] if texto else ""
    except Exception as e:
        print(f"   ⚠️  Erro ao ler PDF {arquivo.name}: {e}")
        return None, ""

def ler_comprovante_imagem(arquivo):
    """Lê uma imagem (PNG/JPG) usando OCR e extrai o valor"""
    try:
        img = Image.open(arquivo)
        texto = pytesseract.image_to_string(img, lang='por')
        valor = extrair_valor_de_texto(texto)
        return valor, texto[:200] if texto else ""
    except Exception as e:
        print(f"   ⚠️  Erro ao ler imagem {arquivo.name}: {e}")
        return None, ""

def carregar_comprovantes(mes_ano):
    """Carrega todos os comprovantes do mês (PDFs e imagens)"""
    # Converter formato AAAA-MM para "Nome_do_Mês AAAA"
    meses_pt = {
        '01': 'Janeiro', '02': 'Fevereiro', '03': 'Março', '04': 'Abril',
        '05': 'Maio', '06': 'Junho', '07': 'Julho', '08': 'Agosto',
        '09': 'Setembro', '10': 'Outubro', '11': 'Novembro', '12': 'Dezembro'
    }

    # mes_ano vem no formato "2025-11"
    ano, mes = mes_ano.split('-')
    nome_mes = meses_pt.get(mes, 'Desconhecido')
    pasta_mes_nome = f"{nome_mes} {ano}"

    # Caminho: ~/Desktop/Comprovantes/Novembro 2025
    pasta_mes = os.path.join(PASTA_COMPROVANTES, pasta_mes_nome)

    if not os.path.exists(pasta_mes):
        print(f"   ⚠️  Pasta de comprovantes não encontrada: {pasta_mes}")
        print(f"   💡 Crie a pasta: mkdir -p '{pasta_mes}'")
        return []

    print(f"   📂 Buscando em: {pasta_mes}")

    comprovantes = []

    # Buscar PDFs
    for arquivo in Path(pasta_mes).glob("*.pdf"):
        valor, texto = ler_comprovante_pdf(arquivo)
        if valor:
            comprovantes.append({
                'arquivo': arquivo.name,
                'valor': valor,
                'texto': texto,
                'conciliado': False
            })

    # Buscar imagens (PNG, JPG, JPEG)
    for extensao in ['*.png', '*.PNG', '*.jpg', '*.JPG', '*.jpeg', '*.JPEG']:
        for arquivo in Path(pasta_mes).glob(extensao):
            valor, texto = ler_comprovante_imagem(arquivo)
            if valor:
                comprovantes.append({
                    'arquivo': arquivo.name,
                    'valor': valor,
                    'texto': texto,
                    'conciliado': False
                })

    return comprovantes

def carregar_planilha():
    """Carrega a planilha de gastos"""
    try:
        df = pd.read_excel(CAMINHO_PLANILHA)

        colunas_esperadas = ['Data', 'Lancamento', 'Previsto', 'Categoria', 'Realizado', 'Conciliado']

        if not all(col in df.columns for col in colunas_esperadas):
            print(f"❌ Erro: A planilha deve conter as colunas: {', '.join(colunas_esperadas)}")
            return None

        # Converter coluna Data para datetime
        df['Data'] = pd.to_datetime(df['Data'], errors='coerce')

        return df

    except FileNotFoundError:
        print(f"❌ Arquivo não encontrado: {CAMINHO_PLANILHA}")
        return None
    except Exception as e:
        print(f"❌ Erro ao carregar planilha: {e}")
        return None

def filtrar_lancamentos_do_dia(df):
    """Filtra lançamentos do dia (considerando acúmulo de finais de semana)"""
    dias_processar = obter_dias_a_processar()

    # Converter dias_processar para Timestamp do pandas para comparação correta
    dias_processar_datetime = [pd.Timestamp(d) for d in dias_processar]

    # Agora a comparação funciona corretamente
    df_filtrado = df[df['Data'].isin(dias_processar_datetime)].copy()

    # Garantir tipos corretos
    if 'Realizado' not in df_filtrado.columns:
        df_filtrado['Realizado'] = 0.0
    else:
        df_filtrado['Realizado'] = pd.to_numeric(df_filtrado['Realizado'], errors='coerce').fillna(0.0)

    df_filtrado['Realizado'] = df_filtrado['Realizado'].astype('float64')

    if 'Conciliado' not in df_filtrado.columns:
        df_filtrado['Conciliado'] = ''
    else:
        df_filtrado['Conciliado'] = df_filtrado['Conciliado'].fillna('').astype(str)

    df_filtrado['Tipo'] = df_filtrado['Previsto'].apply(lambda x: 'Receita' if x > 0 else 'Despesa')

    return df_filtrado.reset_index(drop=True)

def filtrar_lancamentos_pendentes(df):
    """Filtra lançamentos sem conciliação (coluna Conciliado vazia) até a data de hoje"""
    hoje = pd.Timestamp(date.today())

    df_pendentes = df.copy()

    # Garantir que coluna Conciliado existe
    if 'Conciliado' not in df_pendentes.columns:
        df_pendentes['Conciliado'] = ''
    else:
        df_pendentes['Conciliado'] = df_pendentes['Conciliado'].fillna('').astype(str)

    # Filtrar apenas lançamentos:
    # 1. SEM conciliação (coluna vazia ou valores como 'NÃO', 'NAO')
    # 2. Com data até hoje (inclusive)
    mask = (
        (df_pendentes['Conciliado'].str.strip() == '') |
        (df_pendentes['Conciliado'].str.upper().isin(['NÃO', 'NAO', '0', '0.0']))
    ) & (
        df_pendentes['Data'] <= hoje
    )

    df_pendentes = df_pendentes[mask].copy()
    df_pendentes['Tipo'] = df_pendentes['Previsto'].apply(lambda x: 'Receita' if x > 0 else 'Despesa')

    return df_pendentes.reset_index(drop=True)

def conciliar_lancamentos(df_lancamentos, comprovantes):
    """Concilia lançamentos com comprovantes (matching por valor)"""
    total_conciliados = 0
    comprovantes_nao_usados = []

    # Adicionar coluna de controle
    df_lancamentos['Tem_Comprovante'] = False
    df_lancamentos['Arquivo_Comprovante'] = ""

    for idx, lancamento in df_lancamentos.iterrows():
        # Verificar se já foi conciliado anteriormente
        conciliado_valor = str(lancamento['Conciliado']).strip()
        if pd.notna(lancamento['Conciliado']) and conciliado_valor not in ['', 'NÃO', 'NAO', 'nan', '0', '0.0']:
            df_lancamentos.at[idx, 'Tem_Comprovante'] = True
            df_lancamentos.at[idx, 'Arquivo_Comprovante'] = conciliado_valor

            # Marcar comprovante como usado
            for comp in comprovantes:
                if comp['arquivo'] == conciliado_valor:
                    comp['conciliado'] = True
                    break

            print(f"   ⏭️  {lancamento['Lancamento']} - já conciliado ({conciliado_valor})")
            continue

        valor_previsto = abs(lancamento['Previsto'])

        # Buscar comprovante com valor similar (tolerância de R$ 0,50)
        for comp in comprovantes:
            if comp['conciliado']:
                continue

            diferenca = abs(comp['valor'] - valor_previsto)

            if diferenca <= 0.50:  # Tolerância de 50 centavos
                df_lancamentos.at[idx, 'Tem_Comprovante'] = True
                df_lancamentos.at[idx, 'Arquivo_Comprovante'] = str(comp['arquivo'])

                # Atualizar coluna Realizado e Conciliado
                valor_realizado = float(comp['valor']) if lancamento['Previsto'] > 0 else float(-comp['valor'])
                df_lancamentos.at[idx, 'Realizado'] = valor_realizado
                df_lancamentos.at[idx, 'Conciliado'] = str(comp['arquivo'])

                comp['conciliado'] = True
                total_conciliados += 1
                print(f"   ✅ {lancamento['Lancamento']} ← {comp['arquivo']}")
                break

    # Identificar comprovantes não conciliados
    for comp in comprovantes:
        if not comp['conciliado']:
            comprovantes_nao_usados.append(comp)

    return df_lancamentos, total_conciliados, comprovantes_nao_usados

def conciliacao_manual_interativa(comprovantes_pendentes, df_lancamentos):
    """
    Permite conciliar manualmente comprovantes não automatizados.
    Versão básica: usuário escolhe lançamento para cada comprovante.
    """
    print()
    print("=" * 70)
    print("🔍 CONCILIAÇÃO MANUAL INTERATIVA")
    print("=" * 70)
    print()

    if len(comprovantes_pendentes) == 0:
        print("ℹ️  Todos os comprovantes foram conciliados automaticamente!")
        return df_lancamentos, 0

    print(f"Encontrei {len(comprovantes_pendentes)} comprovante(s) que não foram conciliados automaticamente.")
    resposta = input("Deseja fazer a conciliação manual agora? (S/N): ").strip().upper()

    if resposta != 'S':
        print("⏭️  Conciliação manual pulada")
        return df_lancamentos, 0

    print()
    conciliados_manual = 0

    for comp in comprovantes_pendentes:
        # Pular se o comprovante já foi conciliado (na sessão manual anterior)
        if comp.get('conciliado', False):
            continue

        print("-" * 70)
        print(f"📄 Comprovante: {comp['arquivo']}")
        print(f"   Valor: R$ {comp['valor']:,.2f}")
        print()

        # Filtrar apenas lançamentos que NÃO foram conciliados ainda
        # Verifica a coluna Conciliado atual no DataFrame
        lancamentos_disponiveis = df_lancamentos[
            (df_lancamentos['Conciliado'].isna()) |
            (df_lancamentos['Conciliado'].astype(str).str.strip().isin(['', 'nan', 'NÃO', 'NAO']))
        ].copy()

        if len(lancamentos_disponiveis) == 0:
            print("   ⚠️  Não há mais lançamentos disponíveis para conciliar")
            print()
            continue

        # Mostrar opções
        print("   Lançamentos disponíveis:")
        print("   " + "-" * 64)

        for idx, (_, lanc) in enumerate(lancamentos_disponiveis.iterrows(), start=1):
            tipo = "💵" if lanc['Previsto'] > 0 else "💸"
            data_str = lanc['Data'].strftime("%d/%m")
            valor = lanc['Previsto']
            print(f"   [{idx}] {tipo} {data_str} {lanc['Lancamento']:<35} R$ {abs(valor):>10,.2f}")

        print(f"   [0] ❌ Nenhum (pular este comprovante)")
        print("   " + "-" * 64)
        print()

        # Solicitar escolha do usuário
        while True:
            try:
                escolha = input("   Escolha o número do lançamento (ou 0 para pular): ").strip()
                escolha_num = int(escolha)

                if escolha_num == 0:
                    print("   ⏭️  Comprovante pulado")
                    print()
                    break

                if 1 <= escolha_num <= len(lancamentos_disponiveis):
                    # Obter o lançamento escolhido
                    lanc_escolhido = lancamentos_disponiveis.iloc[escolha_num - 1]
                    idx_original = lancamentos_disponiveis.index[escolha_num - 1]

                    # Marcar como conciliado no DataFrame
                    valor_realizado = float(comp['valor']) if lanc_escolhido['Previsto'] > 0 else float(-comp['valor'])
                    df_lancamentos.at[idx_original, 'Realizado'] = valor_realizado
                    df_lancamentos.at[idx_original, 'Conciliado'] = str(comp['arquivo'])

                    comp['conciliado'] = True
                    conciliados_manual += 1

                    print(f"   ✅ Conciliado: {lanc_escolhido['Lancamento']}")
                    print()
                    break
                else:
                    print(f"   ❌ Número inválido. Digite entre 0 e {len(lancamentos_disponiveis)}")

            except ValueError:
                print("   ❌ Digite apenas números")
            except KeyboardInterrupt:
                print()
                print("   ⚠️  Conciliação manual cancelada pelo usuário")
                return df_lancamentos, conciliados_manual

    print("=" * 70)
    print()

    return df_lancamentos, conciliados_manual

def atualizar_planilha_excel(df_original, df_conciliados):
    """Atualiza a planilha Excel com os valores conciliados (usando openpyxl)"""
    from openpyxl import load_workbook

    try:
        wb = load_workbook(CAMINHO_PLANILHA)
        ws = wb.active

        # Identificar colunas (primeira linha é cabeçalho)
        headers = {}
        for col_idx, cell in enumerate(ws[1], start=1):
            if cell.value:
                headers[cell.value] = col_idx

        # Verificar se colunas necessárias existem
        if 'Realizado' not in headers or 'Conciliado' not in headers:
            print("   ⚠️  Colunas necessárias não encontradas na planilha")
            wb.close()
            return 0

        col_data = headers['Data']
        col_lancamento = headers['Lancamento']
        col_realizado = headers['Realizado']
        col_conciliado = headers['Conciliado']

        # Atualizar apenas lançamentos conciliados
        linhas_atualizadas = 0

        for _, lanc in df_conciliados.iterrows():
            if not lanc.get('Tem_Comprovante', False):
                continue

            # Buscar linha correspondente na planilha
            for row_idx in range(2, ws.max_row + 1):  # Pular cabeçalho
                dia_planilha = ws.cell(row=row_idx, column=col_data).value
                desc_planilha = ws.cell(row=row_idx, column=col_lancamento).value

                # Comparar data e descrição
                if dia_planilha == lanc['Data'] and desc_planilha == lanc['Lancamento']:
                    # Atualizar Realizado
                    ws.cell(row=row_idx, column=col_realizado).value = float(lanc['Realizado'])

                    # Atualizar Conciliado com nome do arquivo
                    ws.cell(row=row_idx, column=col_conciliado).value = str(lanc['Arquivo_Comprovante'])

                    linhas_atualizadas += 1
                    break

        # Salvar planilha
        wb.save(CAMINHO_PLANILHA)
        wb.close()

        return linhas_atualizadas

    except Exception as e:
        print(f"   ❌ Erro ao atualizar planilha: {e}")
        return 0

def salvar_planilha(df):
    """Função mantida por compatibilidade, mas não usada"""
    # Esta função não é mais necessária pois usamos atualizar_planilha_excel
    pass

def formatar_valor_br(valor):
    """Formata valor monetário no padrão brasileiro (R$ 1.234,56)"""
    return f"R$ {valor:,.2f}".replace(",", "X").replace(".", ",").replace("X", ".")

def gerar_html_email(df_dia, df_pendentes):
    """Gera HTML do email com lançamentos do dia e pendentes"""

    hoje = date.today()
    hoje_str = hoje.strftime("%d/%m/%Y")

    # Separar receitas e despesas do dia
    despesas_dia = df_dia[df_dia['Tipo'] == 'Despesa'].copy()
    receitas_dia = df_dia[df_dia['Tipo'] == 'Receita'].copy()

    # Calcular totais do dia
    total_despesas_dia = abs(despesas_dia['Previsto'].sum())
    total_receitas_dia = receitas_dia['Previsto'].sum()
    saldo_dia = total_receitas_dia - total_despesas_dia

    # Separar receitas e despesas pendentes
    despesas_pendentes = df_pendentes[df_pendentes['Tipo'] == 'Despesa'].copy()
    receitas_pendentes = df_pendentes[df_pendentes['Tipo'] == 'Receita'].copy()

    # Calcular totais pendentes
    total_despesas_pendentes = abs(despesas_pendentes['Previsto'].sum())
    total_receitas_pendentes = receitas_pendentes['Previsto'].sum()

    html = f"""
    <!DOCTYPE html>
    <html>
    <head>
        <meta charset="UTF-8">
        <meta name="viewport" content="width=device-width, initial-scale=1.0">
        <style>
            * {{ margin: 0; padding: 0; box-sizing: border-box; }}
            body {{
                font-family: 'Helvetica Neue', Arial, sans-serif;
                line-height: 1.6;
                color: #333;
                background: #f5f5f5;
                padding: 20px;
            }}
            .container {{
                max-width: 700px;
                margin: 0 auto;
                background: white;
                border: 1px solid #ddd;
            }}
            .header {{
                background: #2c3e50;
                color: white;
                padding: 30px;
                border-bottom: 4px solid #34495e;
            }}
            .header h1 {{
                font-size: 24px;
                font-weight: 400;
                margin: 0;
            }}
            .content {{ padding: 30px; }}

            .secao {{ margin-bottom: 35px; }}
            .secao-titulo {{
                font-size: 16px;
                font-weight: 600;
                color: #2c3e50;
                margin-bottom: 15px;
                padding-bottom: 8px;
                border-bottom: 2px solid #2c3e50;
                text-transform: uppercase;
                letter-spacing: 0.5px;
            }}

            .secao-destaque {{
                margin-top: 50px;
                padding-top: 30px;
                border-top: 3px solid #e67e22;
            }}

            .secao-destaque .secao-titulo {{
                color: #e67e22;
                border-bottom: 2px solid #e67e22;
            }}

            table {{
                width: 100%;
                border-collapse: collapse;
                margin-bottom: 15px;
            }}
            th {{
                background: #ecf0f1;
                color: #2c3e50;
                padding: 12px 10px;
                text-align: left;
                font-weight: 600;
                font-size: 12px;
                text-transform: uppercase;
                letter-spacing: 0.3px;
                border-bottom: 2px solid #bdc3c7;
            }}
            td {{
                padding: 12px 10px;
                border-bottom: 1px solid #ecf0f1;
                font-size: 14px;
            }}
            tr:last-child td {{ border-bottom: none; }}
            tr:hover {{ background: #f8f9fa; }}

            .status-col {{
                width: 40px;
                text-align: center;
                font-size: 18px;
            }}
            .valor-col {{
                text-align: right;
                font-weight: 600;
                width: 130px;
                font-family: 'Courier New', monospace;
            }}
            .check {{ color: #27ae60; }}
            .warning {{ color: #e74c3c; }}
            .valor-despesa {{ color: #c0392b; }}
            .valor-receita {{ color: #27ae60; }}

            .total-linha {{
                text-align: right;
                padding: 15px 10px;
                margin-bottom: 10px;
                border-left: 4px solid #2c3e50;
                font-weight: 600;
                font-size: 15px;
                background: #f8f9fa;
            }}

            .saldo-final {{
                text-align: right;
                padding: 20px 10px;
                margin-top: 30px;
                border-left: 4px solid #2c3e50;
                background: #ecf0f1;
                font-size: 18px;
                font-weight: 700;
            }}

            .footer {{
                background: #f8f9fa;
                padding: 20px;
                text-align: center;
                color: #7f8c8d;
                font-size: 12px;
                border-top: 1px solid #ddd;
            }}
        </style>
    </head>
    <body>
        <div class="container">
            <div class="header">
                <h1>Relatório de Lançamentos Diários - {hoje_str}</h1>
            </div>

            <div class="content">
    """

    # ========== SEÇÃO 1: LANÇAMENTOS DO DIA ==========

    # Despesas do Dia
    if len(despesas_dia) > 0:
        html += """
                <div class="secao">
                    <div class="secao-titulo">Despesas do Dia</div>
                    <table>
                        <thead>
                            <tr>
                                <th class="status-col"></th>
                                <th>Descrição</th>
                                <th class="valor-col">Valor</th>
                            </tr>
                        </thead>
                        <tbody>
        """

        for _, row in despesas_dia.iterrows():
            # Status: ✅ se conciliado (coluna Conciliado tem valor), ❌ se não
            conciliado_valor = str(row.get('Conciliado', '')).strip()
            tem_conciliacao = conciliado_valor and conciliado_valor not in ['', 'nan', 'NÃO', 'NAO', '0', '0.0']

            status = '✅' if tem_conciliacao else '❌'
            status_class = 'check' if tem_conciliacao else 'warning'

            html += f"""
                            <tr>
                                <td class="status-col {status_class}">{status}</td>
                                <td>{row['Lancamento']}</td>
                                <td class="valor-col valor-despesa">{formatar_valor_br(abs(row['Previsto']))}</td>
                            </tr>
            """

        html += f"""
                        </tbody>
                    </table>
                    <div class="total-linha">
                        Total de Despesas: <span style="color: #c0392b;">{formatar_valor_br(total_despesas_dia)}</span>
                    </div>
                </div>
        """

    # Receitas do Dia
    if len(receitas_dia) > 0:
        html += """
                <div class="secao">
                    <div class="secao-titulo">Receitas do Dia</div>
                    <table>
                        <thead>
                            <tr>
                                <th class="status-col"></th>
                                <th>Descrição</th>
                                <th class="valor-col">Valor</th>
                            </tr>
                        </thead>
                        <tbody>
        """

        for _, row in receitas_dia.iterrows():
            # Status: ✅ se conciliado (coluna Conciliado tem valor), ❌ se não
            conciliado_valor = str(row.get('Conciliado', '')).strip()
            tem_conciliacao = conciliado_valor and conciliado_valor not in ['', 'nan', 'NÃO', 'NAO', '0', '0.0']

            status = '✅' if tem_conciliacao else '❌'
            status_class = 'check' if tem_conciliacao else 'warning'

            html += f"""
                            <tr>
                                <td class="status-col {status_class}">{status}</td>
                                <td>{row['Lancamento']}</td>
                                <td class="valor-col valor-receita">{formatar_valor_br(row['Previsto'])}</td>
                            </tr>
            """

        html += f"""
                        </tbody>
                    </table>
                    <div class="total-linha">
                        Total de Receitas: <span style="color: #27ae60;">{formatar_valor_br(total_receitas_dia)}</span>
                    </div>
                </div>
        """

    # Saldo do Dia
    cor_saldo = '#27ae60' if saldo_dia >= 0 else '#c0392b'
    html += f"""
                <div class="total-linha" style="margin-top: 20px;">
                    Saldo do Dia: <span style="color: {cor_saldo};">{formatar_valor_br(saldo_dia)}</span>
                </div>
    """

    # ========== SEÇÃO 2: LANÇAMENTOS PENDENTES DE CONCILIAÇÃO ==========

    if len(df_pendentes) > 0:
        html += """
                <div class="secao secao-destaque">
                    <div class="secao-titulo">⚠️ Lançamentos Pendentes de Conciliação</div>
        """

        # Despesas Pendentes
        if len(despesas_pendentes) > 0:
            html += """
                    <div style="margin-bottom: 25px;">
                        <h3 style="font-size: 14px; color: #c0392b; margin-bottom: 10px;">Despesas Pendentes</h3>
                        <table>
                            <thead>
                                <tr>
                                    <th>Data</th>
                                    <th>Descrição</th>
                                    <th class="valor-col">Valor</th>
                                </tr>
                            </thead>
                            <tbody>
            """

            for _, row in despesas_pendentes.iterrows():
                # Formatar data usando pd.Timestamp para garantir compatibilidade
                if pd.notna(row['Data']):
                    try:
                        data_obj = pd.Timestamp(row['Data'])
                        data_formatada = data_obj.strftime("%d/%m/%Y")
                    except:
                        data_formatada = str(row['Data'])[:10]
                else:
                    data_formatada = ""

                html += f"""
                                <tr>
                                    <td style="width: 100px;">{data_formatada}</td>
                                    <td>{row['Lancamento']}</td>
                                    <td class="valor-col valor-despesa">{formatar_valor_br(abs(row['Previsto']))}</td>
                                </tr>
                """

            html += f"""
                            </tbody>
                        </table>
                        <div class="total-linha" style="border-left-color: #e67e22;">
                            Total: <span style="color: #c0392b;">{formatar_valor_br(total_despesas_pendentes)}</span>
                        </div>
                    </div>
            """

        # Receitas Pendentes
        if len(receitas_pendentes) > 0:
            html += """
                    <div style="margin-bottom: 25px;">
                        <h3 style="font-size: 14px; color: #27ae60; margin-bottom: 10px;">Receitas Pendentes</h3>
                        <table>
                            <thead>
                                <tr>
                                    <th>Data</th>
                                    <th>Descrição</th>
                                    <th class="valor-col">Valor</th>
                                </tr>
                            </thead>
                            <tbody>
            """

            for _, row in receitas_pendentes.iterrows():
                # Formatar data usando pd.Timestamp para garantir compatibilidade
                if pd.notna(row['Data']):
                    try:
                        data_obj = pd.Timestamp(row['Data'])
                        data_formatada = data_obj.strftime("%d/%m/%Y")
                    except:
                        data_formatada = str(row['Data'])[:10]
                else:
                    data_formatada = ""

                html += f"""
                                <tr>
                                    <td style="width: 100px;">{data_formatada}</td>
                                    <td>{row['Lancamento']}</td>
                                    <td class="valor-col valor-receita">{formatar_valor_br(row['Previsto'])}</td>
                                </tr>
                """

            html += f"""
                            </tbody>
                        </table>
                        <div class="total-linha" style="border-left-color: #e67e22;">
                            Total: <span style="color: #27ae60;">{formatar_valor_br(total_receitas_pendentes)}</span>
                        </div>
                    </div>
            """

        html += """
                </div>
        """

    # Footer
    html += f"""
            </div>

            <div class="footer">
                <p>ControleGlower - Sistema de Controle de Lançamentos</p>
                <p>Gerado automaticamente em {hoje_str} às {datetime.now().strftime('%H:%M')}</p>
            </div>
        </div>
    </body>
    </html>
    """

    return html

def enviar_email(assunto, corpo_html):
    """Envia email via Gmail SMTP"""
    try:
        msg = MIMEMultipart('alternative')
        msg['From'] = EMAIL_REMETENTE
        msg['To'] = EMAIL_DESTINATARIO
        msg['Subject'] = assunto

        parte_html = MIMEText(corpo_html, 'html', 'utf-8')
        msg.attach(parte_html)

        with smtplib.SMTP_SSL('smtp.gmail.com', 465) as servidor:
            servidor.login(EMAIL_REMETENTE, SENHA_APP)
            servidor.send_message(msg)

        print("✅ EMAIL ENVIADO COM SUCESSO!")
        return True

    except Exception as e:
        print(f"❌ Erro ao enviar email: {e}")
        return False

# ================================================================================
# FUNÇÃO PRINCIPAL
# ================================================================================

def main():
    """Função principal"""
    print("\n" + "="*70)
    print("📊 CONTROLEGLOWER - SISTEMA DE CONTROLE DE LANÇAMENTOS")
    print("="*70 + "\n")

    # 1. Carregar planilha
    print("📂 Carregando planilha...")
    df = carregar_planilha()

    if df is None:
        return

    print(f"✅ Planilha carregada: {len(df)} lançamentos totais\n")

    # 2. Filtrar lançamentos do dia (para o email)
    print("📅 Filtrando lançamentos do dia...")
    df_dia = filtrar_lancamentos_do_dia(df)
    print(f"✅ {len(df_dia)} lançamento(s) do dia\n")

    # 3. Filtrar TODOS os lançamentos pendentes até hoje (para conciliação)
    print("⚠️  Filtrando lançamentos pendentes de conciliação (até hoje)...")
    df_pendentes = filtrar_lancamentos_pendentes(df)
    print(f"✅ {len(df_pendentes)} lançamento(s) pendente(s) até hoje\n")

    # 4. Carregar comprovantes
    hoje = date.today()
    mes_ano = hoje.strftime("%Y-%m")

    print("📄 Carregando comprovantes...")
    comprovantes = carregar_comprovantes(mes_ano)
    print(f"✅ {len(comprovantes)} comprovante(s) encontrado(s)\n")

    # 5. Conciliar TODOS os lançamentos pendentes (não apenas do dia)
    if len(df_pendentes) > 0 and len(comprovantes) > 0:
        print("🔗 Conciliando lançamentos pendentes com comprovantes...")
        print(f"   Tentando conciliar {len(df_pendentes)} lançamento(s)...\n")

        df_pendentes, total_auto, comprovantes_nao_usados = conciliar_lancamentos(df_pendentes, comprovantes)

        if total_auto > 0:
            print(f"\n✅ {total_auto} lançamento(s) conciliado(s) automaticamente")
        else:
            print(f"\nℹ️  Nenhum lançamento foi conciliado automaticamente nesta execução")

        # Conciliação manual para comprovantes não usados
        total_manual = 0
        if len(comprovantes_nao_usados) > 0:
            # Filtrar apenas comprovantes que NÃO têm lançamento com esse arquivo na coluna Conciliado
            comprovantes_realmente_pendentes = []

            for comp in comprovantes_nao_usados:
                # Verificar se já existe algum lançamento com esse comprovante
                ja_usado = df[df['Conciliado'].astype(str).str.strip() == comp['arquivo']].shape[0] > 0

                if not ja_usado:
                    comprovantes_realmente_pendentes.append(comp)

            if len(comprovantes_realmente_pendentes) > 0:
                print(f"⚠️  {len(comprovantes_realmente_pendentes)} comprovante(s) não usado(s)")

                # Chamar conciliação manual
                df_pendentes, total_manual = conciliacao_manual_interativa(comprovantes_realmente_pendentes, df_pendentes)

                if total_manual > 0:
                    print(f"✅ {total_manual} lançamento(s) conciliado(s) manualmente")
            else:
                print(f"ℹ️  Todos os comprovantes já foram conciliados anteriormente")

        print()

        total_conciliados = total_auto + total_manual

        # 6. Atualizar planilha Excel (usando openpyxl)
        if total_conciliados > 0:
            print("💾 Atualizando planilha Excel...")
            linhas_atualizadas = atualizar_planilha_excel(df, df_pendentes)

            if linhas_atualizadas > 0:
                print(f"✅ {linhas_atualizadas} linha(s) atualizada(s) na planilha")
                if total_auto > 0 and total_manual > 0:
                    print(f"   ({total_auto} automáticas + {total_manual} manuais)")
                print("   - Coluna 'Realizado': preenchida com valor do comprovante")
                print("   - Coluna 'Conciliado': preenchida com nome do arquivo\n")
            else:
                print("⚠️  Nenhuma linha foi atualizada na planilha\n")
        else:
            print("ℹ️  Nenhuma atualização necessária na planilha\n")

        # Recarregar planilha após atualização
        if total_conciliados > 0:
            df = carregar_planilha()
            # Atualizar df_dia e df_pendentes com dados novos
            df_dia = filtrar_lancamentos_do_dia(df)
            df_pendentes = filtrar_lancamentos_pendentes(df)
    else:
        if len(df_pendentes) == 0:
            print("ℹ️  Nenhum lançamento pendente para conciliar\n")
        else:
            print("ℹ️  Sem comprovantes para conciliar\n")

    # 7. Gerar email
    print("📧 Gerando email...")
    html = gerar_html_email(df_dia, df_pendentes)

    # 8. Enviar email
    assunto = f"Controle de Lançamentos - {hoje.strftime('%d/%m/%Y')}"

    print("📤 Enviando email...")
    enviar_email(assunto, html)

    print("\n" + "="*70)
    print("✅ PROCESSO CONCLUÍDO!")
    print("="*70 + "\n")

if __name__ == "__main__":
    main()
