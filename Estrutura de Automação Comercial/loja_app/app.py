import os
import re
import io
import pandas as pd
from flask import Flask, render_template, request, redirect, url_for, send_file, jsonify
from werkzeug.utils import secure_filename
import openpyxl

# Imports para geração de PDF de etiquetas
from reportlab.lib.pagesizes import A4
from reportlab.platypus import SimpleDocTemplate, Table, TableStyle, Paragraph, Spacer
from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
from reportlab.lib import colors
from reportlab.graphics.barcode import code128

app = Flask(__name__)
app.secret_key = 'chave_secreta_loja_app'

UPLOAD_FOLDER = os.path.join('static', 'uploads')
ALLOWED_EXTENSIONS = {'png', 'jpg', 'jpeg', 'gif', 'webp', 'xlsx', 'xls'}
app.config['UPLOAD_FOLDER'] = UPLOAD_FOLDER
os.makedirs(UPLOAD_FOLDER, exist_ok=True)

ARQUIVO_PADRAO = 'produtos.xlsx'

class SafeDict(dict):
    def __getitem__(self, item):
        return super().get(item, 0)
    def __getattr__(self, item):
        return super().get(item, 0)

def extensao_permitida(filename):
    return '.' in filename and filename.rsplit('.', 1)[1].lower() in ALLOWED_EXTENSIONS

def limpar_preco(val):
    if pd.isna(val) or val is None or val == '':
        return 0.0
    if isinstance(val, (int, float)):
        return float(val)
    val_str = str(val).strip()
    val_str = re.sub(r'[^\d,\.]', '', val_str)
    if ',' in val_str and '.' in val_str:
        val_str = val_str.replace('.', '').replace(',', '.')
    elif ',' in val_str:
        val_str = val_str.replace(',', '.')
    try:
        return float(val_str)
    except:
        return 0.0

def processar_planilha_recebida(filepath):
    try:
        df_raw = pd.read_excel(filepath, header=None)
    except Exception:
        return pd.DataFrame()

    if df_raw is None or len(df_raw) == 0:
        return pd.DataFrame()

    header_idx = 0
    palavras_chave = ['id', 'nome', 'produto', 'preço', 'preco', 'quantidade', 'estoque', 'categoria', 'item']
    
    for idx in range(min(15, len(df_raw))):
        linha_txt = " ".join([str(v).lower() for v in df_raw.iloc[idx].values if pd.notna(v)])
        matches = sum(1 for kw in palavras_chave if kw in linha_txt)
        if matches >= 1:
            header_idx = idx
            break

    df = pd.read_excel(filepath, header=header_idx)

    map_interno = {}
    for col in df.columns:
        c_clean = str(col).strip().lower()
        if any(k in c_clean for k in ['id', 'código', 'codigo', 'sku']) and 'id' not in map_interno.values():
            map_interno[col] = 'id'
        elif any(k in c_clean for k in ['nome', 'produto', 'item']) and 'nome' not in map_interno.values():
            map_interno[col] = 'nome'
        elif any(k in c_clean for k in ['descrição', 'descricao', 'categoria', 'tipo']) and 'categoria' not in map_interno.values():
            map_interno[col] = 'categoria'
        elif any(k in c_clean for k in ['preço', 'preco', 'valor', 'custo']) and 'preco' not in map_interno.values():
            map_interno[col] = 'preco'
        elif any(k in c_clean for k in ['quantidade', 'qtd', 'estoque', 'saldo']) and 'quantidade' not in map_interno.values():
            map_interno[col] = 'quantidade'
        elif any(k in c_clean for k in ['imagem', 'foto', 'img']) and 'imagem' not in map_interno.values():
            map_interno[col] = 'imagem'

    df_normalizado = df.copy()
    for col_orig, chave in map_interno.items():
        df_normalizado[chave] = df[col_orig]

    for req in ['id', 'nome', 'categoria', 'preco', 'quantidade', 'imagem']:
        if req not in df_normalizado.columns:
            df_normalizado[req] = ''

    if df_normalizado['id'].astype(str).str.strip().eq('').all():
        df_normalizado['id'] = range(1, len(df_normalizado) + 1)

    df_normalizado = df_normalizado[df_normalizado['nome'].astype(str).str.strip().str.lower().replace(['nan', 'none'], '') != ''].copy()
    df_normalizado['id'] = df_normalizado['id'].astype(str).str.strip().replace(['nan', 'None'], '')
    df_normalizado['nome'] = df_normalizado['nome'].astype(str).str.strip()
    df_normalizado['categoria'] = df_normalizado['categoria'].astype(str).replace(['', 'nan', 'None'], 'Geral').str.strip()
    df_normalizado['preco'] = df_normalizado['preco'].apply(limpar_preco)
    df_normalizado['quantidade'] = pd.to_numeric(df_normalizado['quantidade'], errors='coerce').fillna(0).astype(int)
    df_normalizado['imagem'] = df_normalizado['imagem'].fillna('').astype(str).replace(['nan', 'None', 'NAType'], '').str.strip()

    return df_normalizado

def carregar_produtos(nome_arquivo=ARQUIVO_PADRAO):
    if not os.path.exists(nome_arquivo):
        df_vazio = pd.DataFrame(columns=['id', 'nome', 'categoria', 'preco', 'quantidade', 'imagem'])
        df_vazio.to_excel(nome_arquivo, index=False, sheet_name='Estoque')
        return []

    try:
        df_norm = processar_planilha_recebida(nome_arquivo)
        if not df_norm.empty:
            df_norm['imagem'] = df_norm['imagem'].fillna('').astype(str).replace(['nan', 'None', 'NAType'], '')
            return df_norm.to_dict(orient='records')
        
        df = pd.read_excel(nome_arquivo).fillna('')
        if 'imagem' in df.columns:
            df['imagem'] = df['imagem'].fillna('').astype(str).replace(['nan', 'None', 'NAType'], '')
        return df.to_dict(orient='records')
    except Exception as e:
        print(f"Erro ao carregar o arquivo {nome_arquivo}: {e}")
        return []

def guardar_produtos(lista_produtos, nome_arquivo=ARQUIVO_PADRAO):
    df_novo = pd.DataFrame(lista_produtos)

    if os.path.exists(nome_arquivo):
        try:
            wb = openpyxl.load_workbook(nome_arquivo)
            ws = wb.active
            
            header_row = 1
            colunas_cabecalho = {}
            for r in range(1, min(10, ws.max_row + 1)):
                encontrou = False
                for c in range(1, ws.max_column + 1):
                    val = str(ws.cell(row=r, column=c).value or '').strip().lower()
                    if any(k in val for k in ['nome', 'produto', 'id', 'preço', 'quantidade']):
                        header_row = r
                        encontrou = True
                if encontrou:
                    break

            for c in range(1, ws.max_column + 1):
                val = str(ws.cell(row=header_row, column=c).value or '').strip().lower()
                if any(k in val for k in ['id', 'código', 'codigo', 'sku']):
                    colunas_cabecalho['id'] = c
                elif any(k in val for k in ['nome', 'produto', 'item']):
                    colunas_cabecalho['nome'] = c
                elif any(k in val for k in ['descrição', 'descricao', 'categoria', 'tipo']):
                    colunas_cabecalho['categoria'] = c
                elif any(k in val for k in ['preço', 'preco', 'valor', 'custo']):
                    colunas_cabecalho['preco'] = c
                elif any(k in val for k in ['quantidade', 'qtd', 'estoque', 'saldo']):
                    colunas_cabecalho['quantidade'] = c
                elif any(k in val for k in ['imagem', 'foto', 'img']):
                    colunas_cabecalho['imagem'] = c

            if ws.max_row > header_row:
                ws.delete_rows(header_row + 1, ws.max_row - header_row)

            for idx, row in df_novo.iterrows():
                row_idx = header_row + 1 + idx
                if 'id' in colunas_cabecalho:
                    ws.cell(row=row_idx, column=colunas_cabecalho['id'], value=row.get('id', ''))
                if 'nome' in colunas_cabecalho:
                    ws.cell(row=row_idx, column=colunas_cabecalho['nome'], value=row.get('nome', ''))
                if 'categoria' in colunas_cabecalho:
                    ws.cell(row=row_idx, column=colunas_cabecalho['categoria'], value=row.get('categoria', ''))
                if 'preco' in colunas_cabecalho:
                    ws.cell(row=row_idx, column=colunas_cabecalho['preco'], value=limpar_preco(row.get('preco', 0)))
                if 'quantidade' in colunas_cabecalho:
                    ws.cell(row=row_idx, column=colunas_cabecalho['quantidade'], value=int(row.get('quantidade', 0)))
                if 'imagem' in colunas_cabecalho:
                    ws.cell(row=row_idx, column=colunas_cabecalho['imagem'], value=row.get('imagem', ''))

            wb.save(nome_arquivo)
            return
        except Exception as e:
            print(f"Erro ao atualizar mantendo formato e ordem: {e}")

    df_novo.to_excel(nome_arquivo, index=False, sheet_name='Estoque')

# --- ROTAS DA APLICAÇÃO ---

@app.route('/')
@app.route('/admin')
def admin():
    produtos = carregar_produtos(ARQUIVO_PADRAO)
    valor_total = sum(p['preco'] * p['quantidade'] for p in produtos)
    total_unidades = sum(p['quantidade'] for p in produtos)
    
    d = SafeDict({
        'loja_nome': 'Minha Loja',
        'faturamento_mes': valor_total,
        'valor_total': valor_total,
        'total_produtos': len(produtos),
        'total_unidades': total_unidades,
        'vendas_hoje': 0
    })
    
    if os.path.exists('templates/dashboard.html'):
        return render_template('dashboard.html', d=d, produtos=produtos, total_produtos=len(produtos), valor_total=valor_total, total_unidades=total_unidades)
    return redirect(url_for('estoque'))

@app.route('/estoque', methods=['GET'])
def estoque():
    produtos = carregar_produtos(ARQUIVO_PADRAO)
    busca = request.args.get('busca', '').strip().lower()
    categoria_selecionada = request.args.get('cat', '').strip()

    categorias_disponiveis = sorted(list(set(str(p.get('categoria', 'Geral')).strip() for p in produtos if p.get('categoria'))))

    if categoria_selecionada and categoria_selecionada != 'Todas':
        produtos = [p for p in produtos if str(p.get('categoria', '')).strip().lower() == categoria_selecionada.lower()]

    if busca:
        produtos = [
            p for p in produtos 
            if busca in str(p.get('nome', '')).lower() or 
               busca in str(p.get('categoria', '')).lower() or 
               busca in str(p.get('id', '')).lower()
        ]

    valor_total = sum(p['preco'] * p['quantidade'] for p in produtos)
    total_unidades = sum(p['quantidade'] for p in produtos)

    return render_template(
        'estoque.html', 
        produtos=produtos, 
        valor_total=valor_total, 
        total_unidades=total_unidades, 
        busca=busca,
        categorias=categorias_disponiveis,
        categoria_atual=categoria_selecionada
    )

@app.route('/estoque/guardar', methods=['POST'])
def guardar_produto():
    produtos = carregar_produtos(ARQUIVO_PADRAO)
    prod_id = request.form.get('id', '').strip()
    nome = request.form.get('nome', '').strip()
    categoria = request.form.get('categoria', 'Geral').strip()
    preco = limpar_preco(request.form.get('preco', 0))
    
    try: quantidade = int(request.form.get('quantidade', 0))
    except: quantidade = 0
    
    imagem_filename = request.form.get('imagem_atual', '')
    if 'imagem' in request.files:
        file = request.files['imagem']
        if file and file.filename != '' and extensao_permitida(file.filename):
            filename = secure_filename(file.filename)
            nome_unico = f"{int(os.urandom(4).hex(), 16)}_{filename}"
            file.save(os.path.join(app.config['UPLOAD_FOLDER'], nome_unico))
            imagem_filename = nome_unico

    if prod_id:
        for p in produtos:
            if str(p['id']) == str(prod_id):
                p['nome'] = nome
                p['categoria'] = categoria
                p['preco'] = preco
                p['quantidade'] = quantidade
                p['imagem'] = imagem_filename
                break
    else:
        ids_existentes = [int(p['id']) for p in produtos if str(p['id']).isdigit()]
        novo_id = max(ids_existentes) + 1 if ids_existentes else 1
        produtos.append({
            'id': novo_id,
            'nome': nome,
            'categoria': categoria,
            'preco': preco,
            'quantidade': quantidade,
            'imagem': imagem_filename
        })

    guardar_produtos(produtos, ARQUIVO_PADRAO)
    return redirect(url_for('estoque'))

@app.route('/estoque/eliminar/<id>', methods=['POST'])
def eliminar_produto(id):
    produtos = carregar_produtos(ARQUIVO_PADRAO)
    produtos = [p for p in produtos if str(p.get('id')) != str(id)]
    guardar_produtos(produtos, ARQUIVO_PADRAO)
    return redirect(url_for('estoque'))

@app.route('/estoque/exportar')
def exportar_estoque():
    produtos = carregar_produtos(ARQUIVO_PADRAO)
    df = pd.DataFrame(produtos)
    
    renomear = {
        'id': 'ID de estoque',
        'nome': 'Nome',
        'categoria': 'Descrição',
        'preco': 'Preço unitário',
        'quantidade': 'Quantidade em estoque',
        'imagem': 'Imagem'
    }
    df = df.rename(columns=renomear)
    if 'Preço unitário' in df.columns and 'Quantidade em estoque' in df.columns:
        df['Valor de estoque'] = df['Preço unitário'] * df['Quantidade em estoque']
    
    output = io.BytesIO()
    with pd.ExcelWriter(output, engine='openpyxl') as writer:
        df.to_excel(writer, index=False, sheet_name='Lista de estoque')
    output.seek(0)
    
    return send_file(
        output,
        mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
        as_attachment=True,
        download_name='Relatorio_Lista_de_Estoque.xlsx'
    )

@app.route('/estoque/etiqueta/<id>')
def gerar_etiqueta(id):
    produtos = carregar_produtos(ARQUIVO_PADRAO)
    produto = next((p for p in produtos if str(p.get('id')) == str(id)), None)
    
    if not produto:
        return "Produto não encontrado", 404

    output = io.BytesIO()
    doc = SimpleDocTemplate(output, pagesize=A4, rightMargin=30, leftMargin=30, topMargin=30, bottomMargin=30)
    story = []
    
    styles = getSampleStyleSheet()
    style_titulo = ParagraphStyle(
        'TituloEtiqueta', parent=styles['Normal'], fontName='Helvetica-Bold', fontSize=12, leading=14, alignment=1
    )
    style_preco = ParagraphStyle(
        'PrecoEtiqueta', parent=styles['Normal'], fontName='Helvetica-Bold', fontSize=16, leading=18, alignment=1, textColor=colors.HexColor('#0984e3')
    )
    style_id = ParagraphStyle(
        'IdEtiqueta', parent=styles['Normal'], fontName='Helvetica', fontSize=9, leading=11, alignment=1, textColor=colors.HexColor('#636e72')
    )

    nome_prod = str(produto.get('nome', ''))
    preco_prod = f"R$ {float(produto.get('preco', 0)):.2f}"
    codigo_prod = f"ID: #{produto.get('id')}"

    conteudo_etiqueta = []
    conteudo_etiqueta.append(Paragraph(nome_prod, style_titulo))
    conteudo_etiqueta.append(Spacer(1, 6))
    conteudo_etiqueta.append(Paragraph(preco_prod, style_preco))
    conteudo_etiqueta.append(Spacer(1, 6))
    conteudo_etiqueta.append(Paragraph(codigo_prod, style_id))
    conteudo_etiqueta.append(Spacer(1, 8))
    
    try:
        barcode = code128.Code128(str(produto.get('id')), barWidth=1.2, barHeight=30)
        conteudo_etiqueta.append(barcode)
    except Exception as e:
        print(f"Erro ao gerar código de barras: {e}")

    tabela_etiqueta = Table([[conteudo_etiqueta]], colWidths=[200])
    tabela_etiqueta.setStyle(TableStyle([
        ('BOX', (0,0), (-1,-1), 1, colors.HexColor('#b2bec3')),
        ('TOPPADDING', (0,0), (-1,-1), 12),
        ('BOTTOMPADDING', (0,0), (-1,-1), 12),
        ('LEFTPADDING', (0,0), (-1,-1), 15),
        ('RIGHTPADDING', (0,0), (-1,-1), 15),
        ('ALIGN', (0,0), (-1,-1), 'CENTER'),
        ('VALIGN', (0,0), (-1,-1), 'MIDDLE'),
    ]))

    story.append(tabela_etiqueta)
    doc.build(story)
    output.seek(0)

    safe_nome_file = "".join(c for c in str(produto.get('nome', ''))[:10] if c.isalnum() or c in (' ', '_')).strip()
    return send_file(
        output, mimetype='application/pdf', as_attachment=True, download_name=f"Etiqueta_{produto.get('id')}_{safe_nome_file}.pdf"
    )

@app.route('/estoque/baixo')
def estoque_baixo():
    produtos = carregar_produtos(ARQUIVO_PADRAO)
    limite_baixo = 5
    produtos_baixos = [p for p in produtos if int(p.get('quantidade', 0)) <= limite_baixo]
    valor_total = sum(p['preco'] * p['quantidade'] for p in produtos)
    total_unidades = sum(p['quantidade'] for p in produtos)

    return render_template('estoque_baixo.html', produtos=produtos_baixos, total_baixo=len(produtos_baixos), valor_total=valor_total, total_unidades=total_unidades)

@app.route('/estoque/baixo/exportar')
def exportar_estoque_baixo():
    produtos = carregar_produtos(ARQUIVO_PADRAO)
    limite_baixo = 5
    produtos_baixos = [p for p in produtos if int(p.get('quantidade', 0)) <= limite_baixo]
    
    df = pd.DataFrame(produtos_baixos)
    if df.empty:
        df = pd.DataFrame(columns=['id', 'nome', 'categoria', 'preco', 'quantidade', 'imagem'])
    
    renomear = {
        'id': 'ID de estoque',
        'nome': 'Nome do Produto',
        'categoria': 'Categoria / Descrição',
        'preco': 'Preço Unitário (R$)',
        'quantidade': 'Qtd Restante',
        'imagem': 'Imagem'
    }
    df = df.rename(columns=renomear)
    if 'Qtd Restante' in df.columns:
        df['Status Crítico'] = df['Qtd Restante'].apply(lambda x: 'Esgotado' if int(x) == 0 else 'Stock Baixo')
        df['Sugestão de Compra'] = df['Qtd Restante'].apply(lambda x: max(10 - int(x), 5))
    
    output = io.BytesIO()
    with pd.ExcelWriter(output, engine='openpyxl') as writer:
        df.to_excel(writer, index=False, sheet_name='Reposição de Stock')
    output.seek(0)
    
    return send_file(
        output, mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet', as_attachment=True, download_name='Relatorio_Reposicao_Stock_Baixo.xlsx'
    )

# --- ROTAS DE ABAS DINÂMICAS E PLANILHAS ---

@app.route('/planilha')
@app.route('/planilha/<nome_aba>')
def planilha_interativa(nome_aba='produtos'):
    nome_aba_limpo = re.sub(r'[^a-zA-Z0-9_\-]', '', nome_aba)
    if not nome_aba_limpo:
        nome_aba_limpo = 'produtos'
    
    arquivo_alvo = f"{nome_aba_limpo}.xlsx"
    
    abas_disponiveis = [f.replace('.xlsx', '') for f in os.listdir('.') if f.endswith('.xlsx')]
    if 'produtos' not in abas_disponiveis:
        abas_disponiveis.insert(0, 'produtos')

    produtos = carregar_produtos(arquivo_alvo)
    return render_template('planilha.html', produtos=produtos, aba_atual=nome_aba_limpo, abas=abas_disponiveis)

@app.route('/api/salvar_planilha', methods=['POST'])
@app.route('/api/salvar_planilha/<nome_aba>', methods=['POST'])
def api_salvar_planilha(nome_aba='produtos'):
    try:
        nome_aba_limpo = re.sub(r'[^a-zA-Z0-9_\-]', '', nome_aba)
        if not nome_aba_limpo:
            nome_aba_limpo = 'produtos'
            
        arquivo_alvo = f"{nome_aba_limpo}.xlsx"
        dados = request.get_json()
        
        if isinstance(dados, list):
            guardar_produtos(dados, arquivo_alvo)
            if nome_aba_limpo == 'produtos':
                guardar_produtos(dados, ARQUIVO_PADRAO)

            return jsonify({'status': 'sucesso', 'mensagem': f'Aba "{nome_aba_limpo}" salva com sucesso!'})
        return jsonify({'status': 'erro', 'mensagem': 'Formato de dados inválido.'}), 400
    except Exception as e:
        return jsonify({'status': 'erro', 'mensagem': str(e)}), 500

@app.route('/importar', methods=['GET', 'POST'])
def importar():
    if request.method == 'POST':
        file = None
        if request.files:
            file = list(request.files.values())[0]
            
        if file and file.filename != '':
            filename = secure_filename(file.filename)
            nome_base = os.path.splitext(filename)[0]
            nome_aba_limpo = re.sub(r'[^a-zA-Z0-9_\-]', '', nome_base).lower()
            if not nome_aba_limpo:
                nome_aba_limpo = 'importado'
                
            caminho_destino = f"{nome_aba_limpo}.xlsx"
            file.save(caminho_destino)
            
            try:
                df_limpo = processar_planilha_recebida(caminho_destino)
                if not df_limpo.empty:
                    lista_convertida = df_limpo.to_dict(orient='records')
                    guardar_produtos(lista_convertida, ARQUIVO_PADRAO)
            except Exception as e:
                print(f"Erro ao processar importação: {e}")
            
            return redirect(url_for('planilha_interativa', nome_aba=nome_aba_limpo))

    if os.path.exists('templates/importar.html'):
        return render_template('importar.html')
    return redirect(url_for('estoque'))

@app.route('/baixar/<nome_aba>')
def baixar_planilha(nome_aba):
    nome_aba_limpo = re.sub(r'[^a-zA-Z0-9_\-]', '', nome_aba)
    arquivo_alvo = f"{nome_aba_limpo}.xlsx"
    
    if os.path.exists(arquivo_alvo):
        return send_file(arquivo_alvo, as_attachment=True, download_name=f"Planilha_{nome_aba_limpo}_Atualizada.xlsx")
    return "Planilha não encontrada", 404

if __name__ == '__main__':
    app.run(debug=True, port=5000)