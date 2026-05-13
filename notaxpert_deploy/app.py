from flask import Flask, render_template, request, send_file, jsonify
import os
import uuid
from xml.etree import ElementTree as ET
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
import io
import zipfile

app = Flask(__name__)
app.config['MAX_CONTENT_LENGTH'] = 50 * 1024 * 1024  # 50MB

NS = {'nfe': 'http://www.portalfiscal.inf.br/nfe'}

def extract_text(element, path, ns=NS):
    node = element.find(path, ns)
    return node.text.strip() if node is not None and node.text else ''

def parse_nfe(xml_content):
    try:
        root = ET.fromstring(xml_content)
        # Suporte a envelopes com ou sem NFe raiz
        nfe = root.find('.//nfe:NFe', NS) or root.find('.//nfe:nfeProc/nfe:NFe', NS) or root
        inf = nfe.find('.//nfe:infNFe', NS)
        if inf is None:
            inf = root.find('.//{http://www.portalfiscal.inf.br/nfe}infNFe')
        if inf is None:
            return None

        # Emitente
        emit = inf.find('nfe:emit', NS)
        # Destinatário
        dest = inf.find('nfe:dest', NS)
        # Totais
        total = inf.find('nfe:total/nfe:ICMSTot', NS)
        # Identificação
        ide = inf.find('nfe:ide', NS)
        # Transporte
        transp = inf.find('nfe:transp', NS)

        # Produtos / Itens
        dets = inf.findall('nfe:det', NS)
        itens = []
        for det in dets:
            prod = det.find('nfe:prod', NS)
            if prod is not None:
                itens.append({
                    'num_item': det.get('nItem', ''),
                    'codigo_produto': extract_text(prod, 'nfe:cProd'),
                    'descricao_produto': extract_text(prod, 'nfe:xProd'),
                    'ncm': extract_text(prod, 'nfe:NCM'),
                    'cfop': extract_text(prod, 'nfe:CFOP'),
                    'unidade': extract_text(prod, 'nfe:uCom'),
                    'quantidade': extract_text(prod, 'nfe:qCom'),
                    'valor_unitario': extract_text(prod, 'nfe:vUnCom'),
                    'valor_total_produto': extract_text(prod, 'nfe:vProd'),
                })

        data = {
            # Identificação
            'chave_acesso': inf.get('Id', '').replace('NFe', ''),
            'numero_nf': extract_text(ide, 'nfe:nNF') if ide is not None else '',
            'serie': extract_text(ide, 'nfe:serie') if ide is not None else '',
            'data_emissao': extract_text(ide, 'nfe:dhEmi') if ide is not None else '',
            'data_saida_entrada': extract_text(ide, 'nfe:dhSaiEnt') if ide is not None else '',
            'natureza_operacao': extract_text(ide, 'nfe:natOp') if ide is not None else '',
            'tipo_operacao': '1 - Saída' if extract_text(ide, 'nfe:tpNF') == '1' else '0 - Entrada',
            # Emitente
            'emit_cnpj': extract_text(emit, 'nfe:CNPJ') if emit is not None else '',
            'emit_nome': extract_text(emit, 'nfe:xNome') if emit is not None else '',
            'emit_ie': extract_text(emit, 'nfe:IE') if emit is not None else '',
            'emit_uf': extract_text(emit, 'nfe:enderEmit/nfe:UF') if emit is not None else '',
            'emit_municipio': extract_text(emit, 'nfe:enderEmit/nfe:xMun') if emit is not None else '',
            # Destinatário
            'dest_cnpj_cpf': extract_text(dest, 'nfe:CNPJ') or extract_text(dest, 'nfe:CPF') if dest is not None else '',
            'dest_nome': extract_text(dest, 'nfe:xNome') if dest is not None else '',
            'dest_ie': extract_text(dest, 'nfe:IE') if dest is not None else '',
            'dest_uf': extract_text(dest, 'nfe:enderDest/nfe:UF') if dest is not None else '',
            'dest_municipio': extract_text(dest, 'nfe:enderDest/nfe:xMun') if dest is not None else '',
            # Totais
            'vbc': extract_text(total, 'nfe:vBC') if total is not None else '',
            'vicms': extract_text(total, 'nfe:vICMS') if total is not None else '',
            'vpis': extract_text(total, 'nfe:vPIS') if total is not None else '',
            'vcofins': extract_text(total, 'nfe:vCOFINS') if total is not None else '',
            'vipi': extract_text(total, 'nfe:vIPI') if total is not None else '',
            'vst': extract_text(total, 'nfe:vST') if total is not None else '',
            'vfrete': extract_text(total, 'nfe:vFrete') if total is not None else '',
            'vdesc': extract_text(total, 'nfe:vDesc') if total is not None else '',
            'vprod': extract_text(total, 'nfe:vProd') if total is not None else '',
            'vnf': extract_text(total, 'nfe:vNF') if total is not None else '',
            # Transporte
            'modalidade_frete': extract_text(transp, 'nfe:modFrete') if transp is not None else '',
            # Itens
            'itens': itens,
        }
        return data
    except Exception as e:
        return None

def build_excel(notas):
    wb = Workbook()

    # ── Aba 1: Cabeçalho das NF-e ──────────────────────────────────
    ws1 = wb.active
    ws1.title = 'Cabeçalho NF-e'

    header_fill = PatternFill('solid', start_color='1B3A5C')
    alt_fill    = PatternFill('solid', start_color='EBF2FA')
    header_font = Font(bold=True, color='FFFFFF', name='Calibri', size=10)
    data_font   = Font(name='Calibri', size=10)
    center      = Alignment(horizontal='center', vertical='center', wrap_text=True)
    left        = Alignment(horizontal='left',   vertical='center', wrap_text=True)
    thin        = Side(style='thin', color='C5D5E8')
    border      = Border(left=thin, right=thin, top=thin, bottom=thin)

    cols_cab = [
        ('Chave de Acesso', 44), ('Número NF', 12), ('Série', 7),
        ('Data Emissão', 20), ('Data Saída/Entrada', 20), ('Natureza da Operação', 28),
        ('Tipo Operação', 14),
        ('CNPJ Emitente', 18), ('Emitente', 32), ('IE Emitente', 16), ('UF Emit.', 8), ('Município Emit.', 22),
        ('CNPJ/CPF Dest.', 18), ('Destinatário', 32), ('IE Dest.', 16), ('UF Dest.', 8), ('Município Dest.', 22),
        ('BC ICMS (R$)', 14), ('ICMS (R$)', 14), ('PIS (R$)', 12), ('COFINS (R$)', 12),
        ('IPI (R$)', 12), ('ST (R$)', 12), ('Frete (R$)', 12), ('Desconto (R$)', 14),
        ('Valor Produtos (R$)', 18), ('Valor Total NF (R$)', 18),
        ('Modalidade Frete', 16),
    ]

    for col_idx, (title, width) in enumerate(cols_cab, 1):
        cell = ws1.cell(row=1, column=col_idx, value=title)
        cell.font = header_font
        cell.fill = header_fill
        cell.alignment = center
        cell.border = border
        ws1.column_dimensions[get_column_letter(col_idx)].width = width

    ws1.row_dimensions[1].height = 32

    for row_idx, nf in enumerate(notas, 2):
        fill = alt_fill if row_idx % 2 == 0 else PatternFill('solid', start_color='FFFFFF')
        row_vals = [
            nf['chave_acesso'], nf['numero_nf'], nf['serie'],
            nf['data_emissao'], nf['data_saida_entrada'], nf['natureza_operacao'], nf['tipo_operacao'],
            nf['emit_cnpj'], nf['emit_nome'], nf['emit_ie'], nf['emit_uf'], nf['emit_municipio'],
            nf['dest_cnpj_cpf'], nf['dest_nome'], nf['dest_ie'], nf['dest_uf'], nf['dest_municipio'],
            nf['vbc'], nf['vicms'], nf['vpis'], nf['vcofins'],
            nf['vipi'], nf['vst'], nf['vfrete'], nf['vdesc'],
            nf['vprod'], nf['vnf'], nf['modalidade_frete'],
        ]
        for col_idx, val in enumerate(row_vals, 1):
            cell = ws1.cell(row=row_idx, column=col_idx, value=val)
            cell.font = data_font
            cell.fill = fill
            cell.border = border
            cell.alignment = center if col_idx in (1, 3, 7, 11, 15, 16, 28) else left

    ws1.freeze_panes = 'A2'
    ws1.auto_filter.ref = ws1.dimensions

    # ── Aba 2: Itens das NF-e ──────────────────────────────────────
    ws2 = wb.create_sheet('Itens NF-e')

    cols_item = [
        ('Chave de Acesso', 44), ('Número NF', 12), ('Emitente', 32), ('Destinatário', 32),
        ('Nº Item', 8), ('Código Produto', 16), ('Descrição do Produto', 40),
        ('NCM', 10), ('CFOP', 8), ('Unidade', 10),
        ('Quantidade', 14), ('Valor Unitário (R$)', 18), ('Valor Total Item (R$)', 18),
    ]

    for col_idx, (title, width) in enumerate(cols_item, 1):
        cell = ws2.cell(row=1, column=col_idx, value=title)
        cell.font = header_font
        cell.fill = header_fill
        cell.alignment = center
        cell.border = border
        ws2.column_dimensions[get_column_letter(col_idx)].width = width

    ws2.row_dimensions[1].height = 32

    row_idx = 2
    for nf in notas:
        for item in nf.get('itens', []):
            fill = alt_fill if row_idx % 2 == 0 else PatternFill('solid', start_color='FFFFFF')
            row_vals = [
                nf['chave_acesso'], nf['numero_nf'], nf['emit_nome'], nf['dest_nome'],
                item['num_item'], item['codigo_produto'], item['descricao_produto'],
                item['ncm'], item['cfop'], item['unidade'],
                item['quantidade'], item['valor_unitario'], item['valor_total_produto'],
            ]
            for col_idx, val in enumerate(row_vals, 1):
                cell = ws2.cell(row=row_idx, column=col_idx, value=val)
                cell.font = data_font
                cell.fill = fill
                cell.border = border
                cell.alignment = left
            row_idx += 1

    ws2.freeze_panes = 'A2'
    ws2.auto_filter.ref = ws2.dimensions

    output = io.BytesIO()
    wb.save(output)
    output.seek(0)
    return output

@app.route('/')
def index():
    return render_template('index.html')

@app.route('/processar', methods=['POST'])
def processar():
    files = request.files.getlist('xmlfiles')
    if not files:
        return jsonify({'erro': 'Nenhum arquivo enviado.'}), 400

    notas = []
    erros = []

    for f in files:
        if not f.filename.lower().endswith('.xml'):
            erros.append(f.filename + ' — não é XML')
            continue
        try:
            content = f.read()
            nf = parse_nfe(content)
            if nf:
                notas.append(nf)
            else:
                erros.append(f.filename + ' — XML inválido ou não é NF-e')
        except Exception as e:
            erros.append(f.filename + f' — erro: {str(e)}')

    if not notas:
        return jsonify({'erro': 'Nenhuma NF-e válida encontrada.', 'erros': erros}), 400

    excel = build_excel(notas)
    total_itens = sum(len(n['itens']) for n in notas)

    response = send_file(
        excel,
        mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
        as_attachment=True,
        download_name='NotaXpert_Exportacao.xlsx'
    )
    response.headers['X-Total-NF'] = str(len(notas))
    response.headers['X-Total-Itens'] = str(total_itens)
    response.headers['X-Erros'] = str(len(erros))
    return response

if __name__ == '__main__':
    app.run()