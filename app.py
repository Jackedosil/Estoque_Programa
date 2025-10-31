import os
import time
import logging
from io import BytesIO
from flask import Flask, render_template, request, redirect, url_for, flash, session, send_file, send_from_directory
from flask_login import LoginManager, UserMixin, login_user, login_required, logout_user, current_user
from werkzeug.security import generate_password_hash, check_password_hash
from reportlab.pdfgen import canvas
from reportlab.graphics.barcode import code128
from reportlab.lib.units import mm
from openpyxl import Workbook
import random
import sqlite3
import threading

# Configuração de logging
logging.basicConfig(level=logging.DEBUG, format='%(asctime)s - %(levelname)s - %(message)s')

app = Flask(__name__)
app.secret_key = 'minha_chave_secreta'  # Altere para uma chave única e segura

# Configuração do Flask-Login
login_manager = LoginManager()
login_manager.init_app(app)
login_manager.login_view = 'login'

class User(UserMixin):
    def __init__(self, id, username, role):
        self.id = id
        self.username = username
        self.role = role

@login_manager.user_loader
def load_user(user_id):
    with conectar_db() as conexao:
        cursor = conexao.cursor()
        cursor.execute("SELECT id, usuario, role FROM usuarios WHERE id = ?", (user_id,))
        user = cursor.fetchone()
        if user:
            return User(user['id'], user['usuario'], user['role'])
    return None

def conectar_db():
    conexao = sqlite3.connect('estoque.db')
    conexao.row_factory = sqlite3.Row  # Acesso a colunas por nome
    return conexao

def init_db():
    with conectar_db() as conexao:
        cursor = conexao.cursor()
        cursor.execute('''CREATE TABLE IF NOT EXISTS usuarios (
                            id INTEGER PRIMARY KEY AUTOINCREMENT,
                            usuario TEXT NOT NULL UNIQUE,
                            senha TEXT NOT NULL,
                            role TEXT NOT NULL DEFAULT 'user')''')
        cursor.execute('''CREATE TABLE IF NOT EXISTS materiais (
                            id_material TEXT PRIMARY KEY,
                            apresentacao TEXT NOT NULL,
                            material TEXT NOT NULL,
                            quantidade INTEGER NOT NULL DEFAULT 0)''')
        cursor.execute('''CREATE TABLE IF NOT EXISTS especialidades (
                            id INTEGER PRIMARY KEY AUTOINCREMENT,
                            especialidade TEXT NOT NULL UNIQUE)''')
        cursor.execute('''CREATE TABLE IF NOT EXISTS funcionarios (
                            id INTEGER PRIMARY KEY AUTOINCREMENT,
                            funcionario TEXT NOT NULL UNIQUE)''')
        cursor.execute('''CREATE TABLE IF NOT EXISTS operacoes (
                            id INTEGER PRIMARY KEY AUTOINCREMENT,
                            id_material TEXT NOT NULL,
                            operacao TEXT NOT NULL,
                            quantidade INTEGER NOT NULL DEFAULT 1,
                            responsavel TEXT,
                            especialidade TEXT,
                            material TEXT,
                            responsavel_estorno TEXT,
                            data_operacao DATETIME DEFAULT CURRENT_TIMESTAMP,
                            FOREIGN KEY (id_material) REFERENCES materiais(id_material))''')
        cursor.execute('''CREATE TABLE IF NOT EXISTS codigos_gerados (
                            id INTEGER PRIMARY KEY AUTOINCREMENT,
                            id_material TEXT NOT NULL,
                            codigo_aleatorio TEXT NOT NULL UNIQUE,
                            operacao_id INTEGER,
                            estornado INTEGER DEFAULT 0,
                            data_geracao DATETIME DEFAULT CURRENT_TIMESTAMP,
                            FOREIGN KEY (id_material) REFERENCES materiais(id_material),
                            FOREIGN KEY (operacao_id) REFERENCES operacoes(id))''')
        cursor.execute("INSERT OR IGNORE INTO usuarios (usuario, senha, role) VALUES (?, ?, ?)",
                       ('admin', generate_password_hash('admin123'), 'admin'))
        cursor.execute("INSERT OR IGNORE INTO usuarios (usuario, senha, role) VALUES (?, ?, ?)",
                       ('usuario', generate_password_hash('usuario123'), 'user'))
        cursor.execute("INSERT OR IGNORE INTO usuarios (usuario, senha, role) VALUES (?, ?, ?)",
                       ('comum', generate_password_hash('comum123'), 'common'))
        conexao.commit()
        logging.debug("Banco de dados inicializado com sucesso.")

# Thread para limpeza automática de PDFs
def cleanup_pdfs():
    while True:
        if 'pdf_info' in session:
            pdf_info = session.get('pdf_info')
            pdf_path = pdf_info.get('path')
            timestamp = pdf_info.get('timestamp')
            current_time = time.time()
            # Excluir após 5 minutos (300 segundos)
            if current_time - timestamp > 300:
                try:
                    if os.path.exists(pdf_path):
                        os.remove(pdf_path)
                        logging.info(f"PDF excluído automaticamente: {pdf_path}")
                    session.pop('pdf_info', None)
                except Exception as e:
                    logging.error(f"Erro ao excluir PDF: {str(e)}")
        time.sleep(60)  # Verifica a cada 1 minuto

# Iniciar o thread de limpeza
cleanup_thread = threading.Thread(target=cleanup_pdfs, daemon=True)
cleanup_thread.start()

def gerar_codigo_de_barras_pdf(id_material, id_especialidade, id_responsavel, quantidade_codigos, layout, quantidade=None):
    try:
        pdf_dir = os.path.abspath('static/pdfs')
        os.makedirs(pdf_dir, exist_ok=True)
        pdf_path = os.path.join(pdf_dir, f"codigo_barras_{id_material}.pdf")
        
        c = canvas.Canvas(pdf_path, pagesize=(210*mm, 297*mm))
        
        etiqueta_largura = 31*mm
        etiqueta_altura = 16*mm
        colunas = 6
        linhas = 16
        margem_esquerda = 10*mm
        margem_superior = 10*mm
        espaçamento_lateral = 1*mm
        espaçamento_vertical = 1*mm
        
        total_por_pagina = colunas * linhas
        num_paginas = (quantidade_codigos + total_por_pagina - 1) // total_por_pagina
        
        codigos_aleatorios = []
        
        with conectar_db() as conexao:
            cursor = conexao.cursor()
            cursor.execute("SELECT especialidade FROM especialidades WHERE id = ?", (id_especialidade,))
            especialidade_result = cursor.fetchone()
            especialidade_nome = especialidade_result['especialidade'] if especialidade_result else "Desconhecida"
            
            cursor.execute("SELECT funcionario FROM funcionarios WHERE id = ?", (id_responsavel,))
            responsavel_result = cursor.fetchone()
            responsavel_nome = responsavel_result['funcionario'] if responsavel_result else "Desconhecido"
            
            cursor.execute("SELECT material FROM materiais WHERE id_material = ?", (id_material,))
            material_result = cursor.fetchone()
            material_nome = material_result['material'] if material_result else "Desconhecido"
            
            for pagina in range(num_paginas):
                for i in range(min(quantidade_codigos - pagina * total_por_pagina, total_por_pagina)):
                    while True:
                        codigo_aleatorio = str(random.randint(100000, 999999))
                        cursor.execute("SELECT codigo_aleatorio FROM codigos_gerados WHERE codigo_aleatorio = ?", (codigo_aleatorio,))
                        if not cursor.fetchone():
                            break
                    
                    codigos_aleatorios.append(codigo_aleatorio)
                    cursor.execute("INSERT INTO operacoes (id_material, operacao, quantidade, responsavel, especialidade, material) VALUES (?, ?, ?, ?, ?, ?)",
                                   (id_material, 'Dispensa', 1, responsavel_nome, especialidade_nome, material_nome))
                    operacao_id = cursor.lastrowid
                    cursor.execute("INSERT INTO codigos_gerados (id_material, codigo_aleatorio, operacao_id) VALUES (?, ?, ?)",
                                   (id_material, codigo_aleatorio, operacao_id))
                    conexao.commit()
                    logging.debug(f"Código {codigo_aleatorio} gerado para {id_material}, operacao_id={operacao_id}")

                    codigo = codigo_aleatorio
                    largura_desejada = 20*mm
                    bar_height = 6*mm
                    margem_interna = 3*mm
                    largura_util = etiqueta_largura - 2 * margem_interna
                    quiet_zone = 2*mm
                    num_caracteres = len(codigo)
                    largura_barras = largura_desejada - 2 * quiet_zone
                    bar_width = largura_barras / (num_caracteres * 11)
                    altura_texto = 3*mm
                    altura_total_conteudo = bar_height + 1*mm + altura_texto
                    altura_util = etiqueta_altura - 2 * margem_interna
                    if altura_total_conteudo > altura_util:
                        bar_height = altura_util - 1*mm - altura_texto

                    col = i % colunas
                    lin = i // colunas
                    x = margem_esquerda + (col * (etiqueta_largura + espaçamento_lateral))
                    y = (297*mm - margem_superior) - (lin * (etiqueta_altura + espaçamento_vertical)) - etiqueta_altura

                    c.setStrokeColorRGB(0, 0, 0)
                    c.setLineWidth(0.2)
                    c.rect(x, y, etiqueta_largura, etiqueta_altura)

                    x_offset = -2*mm
                    y_offset = (etiqueta_altura - altura_total_conteudo) / 2
                    barcode = code128.Code128(codigo, barHeight=bar_height, barWidth=bar_width)
                    barcode_x = x + x_offset
                    barcode_y = y + y_offset
                    barcode.drawOn(c, barcode_x, barcode_y)

                    c.setFont("Helvetica", 8)
                    texto = codigo_aleatorio
                    texto_x = x + (etiqueta_largura / 2)
                    texto_y = y + y_offset + bar_height + 1*mm
                    c.drawCentredString(texto_x, texto_y, texto)

                if pagina < num_paginas - 1:
                    c.showPage()
        
            cursor.execute("UPDATE materiais SET quantidade = quantidade - ? WHERE id_material = ?", (quantidade_codigos, id_material))
            conexao.commit()

        c.save()
        time.sleep(0.5)
        if not os.path.exists(pdf_path):
            raise FileNotFoundError(f"Arquivo PDF não foi criado: {pdf_path}")
        
        # Armazenar caminho e timestamp na sessão para exclusão automática
        session['pdf_info'] = {
            'path': pdf_path,
            'timestamp': time.time()
        }
        session['codigos_aleatorios'] = codigos_aleatorios
        return pdf_path
    except Exception as e:
        logging.error(f"Erro ao gerar PDF: {str(e)}")
        flash(f"Erro ao gerar PDF: {str(e)}")
        return None

def gerar_codigo_de_barras_pdf_elgin(id_material, id_especialidade, id_responsavel, quantidade_codigos, quantidade=None):
    try:
        pdf_dir = os.path.abspath('static/pdfs')
        os.makedirs(pdf_dir, exist_ok=True)
        pdf_path = os.path.join(pdf_dir, f"etiquetas_{id_material}_elgin.pdf")
        
        # Configuração do PDF: 3 etiquetas por linha, 1 linha por página (96 mm x 22 mm)
        etiqueta_largura = 32 * mm  # Largura de uma etiqueta
        etiqueta_altura = 22 * mm   # Altura de uma etiqueta
        etiquetas_por_linha = 3     # 3 etiquetas horizontalmente
        pagina_largura = etiqueta_largura * etiquetas_por_linha  # 96 mm
        pagina_altura = etiqueta_altura  # 22 mm por página
        
        c = canvas.Canvas(pdf_path, pagesize=(pagina_largura, pagina_altura))
        
        codigos_aleatorios = []
        
        with conectar_db() as conexao:
            cursor = conexao.cursor()
            cursor.execute("SELECT especialidade FROM especialidades WHERE id = ?", (id_especialidade,))
            especialidade_result = cursor.fetchone()
            especialidade_nome = especialidade_result['especialidade'] if especialidade_result else "Desconhecida"
            
            cursor.execute("SELECT funcionario FROM funcionarios WHERE id = ?", (id_responsavel,))
            responsavel_result = cursor.fetchone()
            responsavel_nome = responsavel_result['funcionario'] if responsavel_result else "Desconhecido"
            
            cursor.execute("SELECT material FROM materiais WHERE id_material = ?", (id_material,))
            material_result = cursor.fetchone()
            material_nome = material_result['material'] if material_result else "Desconhecido"
            
            # Geração de códigos aleatórios
            num_paginas = (quantidade_codigos + etiquetas_por_linha - 1) // etiquetas_por_linha
            
            for pagina in range(num_paginas):
                inicio = pagina * etiquetas_por_linha
                fim = min(inicio + etiquetas_por_linha, quantidade_codigos)
                
                for i in range(inicio, fim):
                    while True:
                        codigo_aleatorio = str(random.randint(100000, 999999))
                        cursor.execute("SELECT codigo_aleatorio FROM codigos_gerados WHERE codigo_aleatorio = ?", (codigo_aleatorio,))
                        if not cursor.fetchone():
                            break
                    
                    codigos_aleatorios.append(codigo_aleatorio)
                    cursor.execute("INSERT INTO operacoes (id_material, operacao, quantidade, responsavel, especialidade, material) VALUES (?, ?, ?, ?, ?, ?)",
                                   (id_material, 'Dispensa', 1, responsavel_nome, especialidade_nome, material_nome))
                    operacao_id = cursor.lastrowid
                    cursor.execute("INSERT INTO codigos_gerados (id_material, codigo_aleatorio, operacao_id) VALUES (?, ?, ?)",
                                   (id_material, codigo_aleatorio, operacao_id))
                    conexao.commit()
                    logging.debug(f"Código {codigo_aleatorio} gerado para {id_material}, operacao_id={operacao_id}")

                    # Posicionamento da etiqueta na linha (horizontal)
                    posicao = i % etiquetas_por_linha  # 0, 1, 2
                    x = posicao * etiqueta_largura  # 0, 32, 64 mm

                    # Desenho da etiqueta
                    barcode = code128.Code128(codigo_aleatorio, barHeight=10*mm, barWidth=0.25*mm)
                    barcode.drawOn(c, x + 2*mm, 8*mm)  # Código de barras
                    c.setFont("Helvetica", 8)
                    c.drawCentredString(x + etiqueta_largura/2, 2*mm, codigo_aleatorio)  # Número abaixo

                if pagina < num_paginas - 1:
                    c.showPage()

            cursor.execute("UPDATE materiais SET quantidade = quantidade - ? WHERE id_material = ?", (quantidade_codigos, id_material))
            conexao.commit()

        c.save()
        time.sleep(0.5)
        if not os.path.exists(pdf_path):
            raise FileNotFoundError(f"Arquivo PDF não foi criado: {pdf_path}")
        
        # Armazenar caminho e timestamp na sessão para exclusão automática
        session['pdf_info'] = {
            'path': pdf_path,
            'timestamp': time.time()
        }
        session['codigos_aleatorios'] = codigos_aleatorios
        return pdf_path
    except Exception as e:
        logging.error(f"Erro ao gerar PDF para Elgin: {str(e)}")
        flash(f"Erro ao gerar PDF: {str(e)}")
        return None

@app.route('/selecionar_impressora', methods=['GET', 'POST'])
@login_required
def selecionar_impressora():
    pdf_path = session.get('pdf_path')
    if not pdf_path or not os.path.exists(pdf_path):
        flash("Erro: Arquivo PDF não encontrado!")
        logging.error("PDF não encontrado em /selecionar_impressora.")
        return redirect(url_for('menu'))
    
    if request.method == 'POST':
        if 'download' in request.form:
            flash("Baixando o PDF...")
            session.pop('pdf_path', None)
            return send_file(pdf_path, as_attachment=True, download_name=f"etiquetas_{os.path.basename(pdf_path)}")
        elif 'print' in request.form:
            flash("Imprima o PDF e ele será excluído automaticamente após 5 minutos.")
            return redirect(url_for('preview_pdf'))
    
    return render_template('preview_options.html', pdf_path=pdf_path)

@app.route('/preview_pdf')
@login_required
def preview_pdf():
    pdf_path = session.get('pdf_path')
    if not pdf_path or not os.path.exists(pdf_path):
        flash("Erro: Arquivo PDF não encontrado para prévia!")
        logging.error("PDF não encontrado em /preview_pdf.")
        return redirect(url_for('menu'))
    
    return send_from_directory(os.path.dirname(pdf_path), os.path.basename(pdf_path), mimetype='application/pdf')

# Rotas e funções não ajustadas permanecem inalteradas
@app.route('/')
def index():
    return render_template('login.html')

@app.route('/login', methods=['POST'])
def login_post():
    usuario = request.form['usuario']
    senha = request.form['senha']
    with conectar_db() as conexao:
        cursor = conexao.cursor()
        cursor.execute("SELECT id, usuario, senha, role FROM usuarios WHERE usuario = ?", (usuario,))
        user = cursor.fetchone()
    if user and check_password_hash(user['senha'], senha):
        login_user(User(user['id'], user['usuario'], user['role']))
        logging.debug(f"Usuário {usuario} logado com sucesso.")
        return redirect(url_for('menu'))
    flash("Usuário ou senha inválidos!")
    logging.warning(f"Tentativa de login falhou para usuário {usuario}.")
    return render_template('login.html')

@app.route('/logout')
@login_required
def logout():
    logging.debug(f"Usuário {current_user.username} desconectado.")
    logout_user()
    flash("Você foi desconectado com sucesso!")
    return redirect(url_for('index'))

@app.route('/menu')
@login_required
def menu():
    return render_template('menu.html', role=current_user.role)

@app.route('/menu_admin', methods=['GET', 'POST'])
@login_required
def menu_admin():
    if current_user.role != 'admin':
        flash("Acesso negado! Apenas administradores podem cadastrar materiais.")
        logging.warning(f"Usuário {current_user.username} tentou acessar /menu_admin sem permissão.")
        return redirect(url_for('menu'))
    if request.method == 'GET':
        return render_template('cadastro_material.html')
    else:
        id_material = request.form.get('id_material', '').strip()
        apresentacao = request.form.get('apresentacao', '').strip()
        material = request.form.get('material', '').strip()
        quantidade = request.form.get('quantidade', '').strip()

        if not id_material or not apresentacao or not material or not quantidade:
            flash("Todos os campos são obrigatórios!")
            return render_template('cadastro_material.html')

        if not id_material.isdigit():
            flash("ID do Material deve conter apenas números!")
            return render_template('cadastro_material.html')

        try:
            quantidade = int(quantidade)
            if quantidade <= 0:
                flash("Quantidade deve ser maior que zero!")
                return render_template('cadastro_material.html')
        except ValueError:
            flash("Quantidade deve ser um número válido!")
            return render_template('cadastro_material.html')

        with conectar_db() as conexao:
            cursor = conexao.cursor()
            cursor.execute("SELECT quantidade FROM materiais WHERE id_material = ?", (id_material,))
            existente = cursor.fetchone()
            if existente:
                nova_quantidade = existente['quantidade'] + quantidade
                cursor.execute("UPDATE materiais SET quantidade = ? WHERE id_material = ?",
                               (nova_quantidade, id_material))
            else:
                cursor.execute('''INSERT INTO materiais (id_material, apresentacao, material, quantidade)
                                  VALUES (?, ?, ?, ?)''', (id_material, apresentacao, material, quantidade))
            cursor.execute('''INSERT INTO operacoes (id_material, operacao, quantidade, material)
                              VALUES (?, ?, ?, ?)''', (id_material, 'Entrada', quantidade, material))
            conexao.commit()
            logging.debug(f"Material {material} (ID: {id_material}) cadastrado/atualizado com {quantidade} unidades.")
        flash("Material cadastrado/atualizado com sucesso!")
        return render_template('cadastro_material.html')

@app.route('/menu_usuario', methods=['GET', 'POST'])
@login_required
def menu_usuario():
    if current_user.role not in ['user', 'common']:
        flash("Acesso negado! Apenas usuários podem dispensar materiais.")
        logging.warning(f"Usuário {current_user.username} tentou acessar /menu_usuario sem permissão.")
        return redirect(url_for('menu'))
    
    with conectar_db() as conexao:
        cursor = conexao.cursor()
        cursor.execute("SELECT id, especialidade FROM especialidades")
        especialidades = cursor.fetchall()
        cursor.execute("SELECT id_material, material, apresentacao, quantidade FROM materiais")
        estoque = cursor.fetchall()
        cursor.execute("SELECT id, funcionario FROM funcionarios")
        funcionarios = cursor.fetchall()
    
    if request.method == 'GET':
        return render_template('dispensa_material.html', especialidades=especialidades, estoque=estoque, funcionarios=funcionarios)
    else:
        id_material = request.form.get('id_material', '').strip()
        material = request.form.get('material', '').strip()
        quantidade = request.form.get('quantidade')
        id_especialidade = request.form.get('especialidade')
        id_responsavel = request.form.get('responsavel')
        quantidade_codigos = request.form.get('quantidade_codigos')
        
        if not id_material and not material:
            flash("É necessário preencher pelo menos ID do Material ou Nome do Material!")
            return render_template('dispensa_material.html', especialidades=especialidades, estoque=estoque, funcionarios=funcionarios)
        
        if not id_especialidade or not id_responsavel or not quantidade or not quantidade_codigos:
            flash("Todos os campos são obrigatórios!")
            return render_template('dispensa_material.html', especialidades=especialidades, estoque=estoque, funcionarios=funcionarios)
        
        try:
            quantidade = int(quantidade)
            quantidade_codigos = int(quantidade_codigos)
            if quantidade <= 0 or quantidade_codigos <= 0:
                flash("Quantidade e número de etiquetas devem ser maiores que zero!")
                return render_template('dispensa_material.html', especialidades=especialidades, estoque=estoque, funcionarios=funcionarios)
        except ValueError:
            flash("Quantidade e número de etiquetas devem ser números válidos!")
            return render_template('dispensa_material.html', especialidades=especialidades, estoque=estoque, funcionarios=funcionarios)

        with conectar_db() as conexao:
            cursor = conexao.cursor()
            if id_material:
                cursor.execute("SELECT id_material, material, quantidade FROM materiais WHERE id_material = ?", (id_material,))
            else:
                cursor.execute("SELECT id_material, material, quantidade FROM materiais WHERE material = ?", (material,))
            result = cursor.fetchone()
            if not result:
                flash("Material não encontrado!")
                return render_template('dispensa_material.html', especialidades=especialidades, estoque=estoque, funcionarios=funcionarios)
            
            id_material, material_db, estoque_atual = result
            if estoque_atual < quantidade:
                flash(f"Quantidade insuficiente em estoque! Disponível: {estoque_atual}")
                return render_template('dispensa_material.html', especialidades=especialidades, estoque=estoque, funcionarios=funcionarios)
        
        session['pdf_data'] = {
            'id_material': id_material,
            'id_especialidade': id_especialidade,
            'id_responsavel': id_responsavel,
            'quantidade_codigos': quantidade_codigos,
            'quantidade': quantidade
        }
        return redirect(url_for('selecionar_layout'))

@app.route('/selecionar_layout', methods=['GET', 'POST'])
@login_required
def selecionar_layout():
    if 'pdf_data' not in session:
        flash("Erro: Dados de impressão não encontrados!")
        logging.warning("Acesso a /selecionar_layout sem dados na sessão.")
        return redirect(url_for('menu'))
    
    if request.method == 'GET':
        return render_template('selecionar_layout.html')
    else:
        layout = request.form.get('layout')
        logging.debug(f"Valor de 'layout' recebido: {layout}")
        pdf_data = session.pop('pdf_data', None)
        
        if layout == '96':
            pdf_path = gerar_codigo_de_barras_pdf(
                pdf_data['id_material'], 
                pdf_data['id_especialidade'], 
                pdf_data['id_responsavel'], 
                pdf_data['quantidade_codigos'], 
                layout,
                quantidade=pdf_data.get('quantidade')
            )
            if pdf_path:
                session['pdf_path'] = pdf_path
                return redirect(url_for('selecionar_impressora'))
            else:
                return redirect(url_for('menu'))
        
        elif layout == 'elgin':
            pdf_path = gerar_codigo_de_barras_pdf_elgin(
                pdf_data['id_material'], 
                pdf_data['id_especialidade'], 
                pdf_data['id_responsavel'], 
                pdf_data['quantidade_codigos'], 
                quantidade=pdf_data.get('quantidade')
            )
            if pdf_path:
                session['pdf_path'] = pdf_path
                return redirect(url_for('selecionar_impressora'))
            else:
                return redirect(url_for('menu'))
        
        else:
            flash(f"Layout inválido! Valor recebido: '{layout}'")
            logging.warning(f"Layout inválido recebido: {layout}")
            return render_template('selecionar_layout.html')

@app.route('/menu_estorno', methods=['GET', 'POST'])
@login_required
def menu_estorno():
    if current_user.role not in ['user', 'common']:
        flash("Acesso negado! Apenas usuários podem estornar materiais.")
        logging.warning(f"Usuário {current_user.username} tentou acessar /menu_estorno sem permissão.")
        return redirect(url_for('menu'))
    
    with conectar_db() as conexao:
        cursor = conexao.cursor()
        cursor.execute("SELECT id, funcionario FROM funcionarios")
        funcionarios = cursor.fetchall()
    
    if request.method == 'GET':
        return render_template('estorno_material.html', funcionarios=funcionarios)
    else:
        codigo_aleatorio = request.form['codigo_barras'].strip()
        id_responsavel_estorno = request.form['funcionario']
        
        with conectar_db() as conexao:
            cursor = conexao.cursor()
            codigo_aleatorio = codigo_aleatorio.zfill(6)
            cursor.execute("SELECT id_material, estornado, operacao_id FROM codigos_gerados WHERE codigo_aleatorio = ?", (codigo_aleatorio,))
            resultado = cursor.fetchone()
            if not resultado:
                flash(f"Código '{codigo_aleatorio}' não encontrado!")
                return render_template('estorno_material.html', funcionarios=funcionarios)
            id_material, estornado, operacao_id = resultado
            
            if estornado:
                flash("Este código já foi estornado!")
                return render_template('estorno_material.html', funcionarios=funcionarios)
            
            cursor.execute("SELECT responsavel, material FROM operacoes WHERE id = ?", (operacao_id,))
            dispensa_result = cursor.fetchone()
            responsavel_original = dispensa_result['responsavel'] if dispensa_result else "Desconhecido"
            material_nome = dispensa_result['material'] if dispensa_result else "Desconhecido"
            
            cursor.execute("SELECT quantidade FROM materiais WHERE id_material = ?", (id_material,))
            material = cursor.fetchone()
            if not material:
                flash("Material não encontrado!")
                return render_template('estorno_material.html', funcionarios=funcionarios)
            
            cursor.execute("SELECT funcionario FROM funcionarios WHERE id = ?", (id_responsavel_estorno,))
            estorno_result = cursor.fetchone()
            responsavel_estorno = estorno_result['funcionario'] if estorno_result else "Desconhecido"
            
            cursor.execute("UPDATE materiais SET quantidade = quantidade + 1 WHERE id_material = ?", (id_material,))
            cursor.execute("UPDATE codigos_gerados SET estornado = 1 WHERE codigo_aleatorio = ?", (codigo_aleatorio,))
            cursor.execute("INSERT INTO operacoes (id_material, operacao, quantidade, responsavel, material, responsavel_estorno) VALUES (?, ?, ?, ?, ?, ?)",
                           (id_material, 'Estorno', 1, responsavel_original, material_nome, responsavel_estorno))
            conexao.commit()
            logging.debug(f"Estorno registrado: {codigo_aleatorio}, material={material_nome}, estoque atualizado={material['quantidade']+1}")
        
        flash(f"Material estornado com sucesso para o código '{codigo_aleatorio}' (1 unidade)!")
        return render_template('estorno_material.html', funcionarios=funcionarios)

@app.route('/menu_especialidade', methods=['GET', 'POST'])
@login_required
def menu_especialidade():
    if current_user.role != 'admin':
        flash("Acesso negado! Apenas administradores podem cadastrar especialidades.")
        logging.warning(f"Usuário {current_user.username} tentou acessar /menu_especialidade sem permissão.")
        return redirect(url_for('menu'))
    if request.method == 'GET':
        return render_template('cadastro_especialidade.html')
    else:
        especialidade = request.form['especialidade'].strip()
        if not especialidade:
            flash("Especialidade é obrigatória!")
            return render_template('cadastro_especialidade.html')
        with conectar_db() as conexao:
            cursor = conexao.cursor()
            cursor.execute("SELECT especialidade FROM especialidades WHERE UPPER(especialidade) = UPPER(?)", (especialidade,))
            existente = cursor.fetchone()
            if existente:
                flash(f"A especialidade '{especialidade}' já está cadastrada!")
                return render_template('cadastro_especialidade.html')
            cursor.execute('INSERT INTO especialidades (especialidade) VALUES (?)', (especialidade,))
            conexao.commit()
            logging.debug(f"Especialidade {especialidade} cadastrada.")
        flash("Especialidade cadastrada com sucesso!")
        return render_template('cadastro_especialidade.html')

@app.route('/menu_funcionario', methods=['GET', 'POST'])
@login_required
def menu_funcionario():
    if current_user.role != 'admin':
        flash("Acesso negado! Apenas administradores podem cadastrar funcionários.")
        logging.warning(f"Usuário {current_user.username} tentou acessar /menu_funcionario sem permissão.")
        return redirect(url_for('menu'))
    if request.method == 'GET':
        return render_template('cadastro_funcionario.html')
    else:
        funcionario = request.form['funcionario'].strip()
        if not funcionario:
            flash("Funcionário é obrigatório!")
            return render_template('cadastro_funcionario.html')
        with conectar_db() as conexao:
            cursor = conexao.cursor()
            cursor.execute("SELECT funcionario FROM funcionarios WHERE UPPER(funcionario) = UPPER(?)", (funcionario,))
            existente = cursor.fetchone()
            if existente:
                flash(f"O funcionário '{funcionario}' já está cadastrado!")
                return render_template('cadastro_funcionario.html')
            cursor.execute('INSERT INTO funcionarios (funcionario) VALUES (?)', (funcionario,))
            conexao.commit()
            logging.debug(f"Funcionário {funcionario} cadastrado.")
        flash("Funcionário cadastrado com sucesso!")
        return render_template('cadastro_funcionario.html')

@app.route('/listar_cadastros')
@login_required
def listar_cadastros():
    if current_user.role != 'admin':
        flash("Acesso negado! Apenas administradores podem listar cadastros.")
        logging.warning(f"Usuário {current_user.username} tentou acessar /listar_cadastros sem permissão.")
        return redirect(url_for('menu'))
    with conectar_db() as conexao:
        cursor = conexao.cursor()
        cursor.execute("SELECT id, especialidade FROM especialidades ORDER BY especialidade")
        especialidades = cursor.fetchall()
        cursor.execute("SELECT id, funcionario FROM funcionarios ORDER BY funcionario")
        funcionarios = cursor.fetchall()
    return render_template('listar_cadastros.html', especialidades=especialidades, funcionarios=funcionarios)

@app.route('/editar_especialidade/<int:id>', methods=['GET', 'POST'])
@login_required
def editar_especialidade(id):
    if current_user.role != 'admin':
        flash("Acesso negado! Apenas administradores podem editar especialidades.")
        return redirect(url_for('menu'))
    with conectar_db() as conexao:
        cursor = conexao.cursor()
        if request.method == 'GET':
            cursor.execute("SELECT id, especialidade FROM especialidades WHERE id = ?", (id,))
            especialidade = cursor.fetchone()
            if not especialidade:
                flash("Especialidade não encontrada!")
                return redirect(url_for('listar_cadastros'))
            return render_template('editar_especialidade.html', especialidade=especialidade)
        else:
            nova_especialidade = request.form['especialidade'].strip()
            if not nova_especialidade:
                flash("Especialidade é obrigatória!")
                return redirect(url_for('editar_especialidade', id=id))
            cursor.execute("UPDATE especialidades SET especialidade = ? WHERE id = ?", (nova_especialidade, id))
            conexao.commit()
            flash("Especialidade atualizada com sucesso!")
            return redirect(url_for('listar_cadastros'))

@app.route('/excluir_especialidade/<int:id>')
@login_required
def excluir_especialidade(id):
    if current_user.role != 'admin':
        flash("Acesso negado! Apenas administradores podem excluir especialidades.")
        return redirect(url_for('menu'))
    with conectar_db() as conexao:
        cursor = conexao.cursor()
        cursor.execute("SELECT especialidade FROM especialidades WHERE id = ?", (id,))
        especialidade = cursor.fetchone()
        if not especialidade:
            flash("Especialidade não encontrada!")
            return redirect(url_for('listar_cadastros'))
        cursor.execute("SELECT COUNT(*) as count FROM operacoes WHERE especialidade = ?", (especialidade['especialidade'],))
        uso = cursor.fetchone()
        if uso['count'] > 0:
            flash("Não é possível excluir esta especialidade, pois ela está vinculada a operações!")
            return redirect(url_for('listar_cadastros'))
        cursor.execute("DELETE FROM especialidades WHERE id = ?", (id,))
        conexao.commit()
        flash("Especialidade excluída com sucesso!")
    return redirect(url_for('listar_cadastros'))

@app.route('/editar_funcionario/<int:id>', methods=['GET', 'POST'])
@login_required
def editar_funcionario(id):
    if current_user.role != 'admin':
        flash("Acesso negado! Apenas administradores podem editar funcionários.")
        return redirect(url_for('menu'))
    with conectar_db() as conexao:
        cursor = conexao.cursor()
        if request.method == 'GET':
            cursor.execute("SELECT id, funcionario FROM funcionarios WHERE id = ?", (id,))
            funcionario = cursor.fetchone()
            if not funcionario:
                flash("Funcionário não encontrado!")
                return redirect(url_for('listar_cadastros'))
            return render_template('editar_funcionario.html', funcionario=funcionario)
        else:
            novo_funcionario = request.form['funcionario'].strip()
            if not novo_funcionario:
                flash("Funcionário é obrigatório!")
                return redirect(url_for('editar_funcionario', id=id))
            cursor.execute("UPDATE funcionarios SET funcionario = ? WHERE id = ?", (novo_funcionario, id))
            conexao.commit()
            flash("Funcionário atualizado com sucesso!")
            return redirect(url_for('listar_cadastros'))

@app.route('/excluir_funcionario/<int:id>')
@login_required
def excluir_funcionario(id):
    if current_user.role != 'admin':
        flash("Acesso negado! Apenas administradores podem excluir funcionários.")
        return redirect(url_for('menu'))
    with conectar_db() as conexao:
        cursor = conexao.cursor()
        cursor.execute("SELECT funcionario FROM funcionarios WHERE id = ?", (id,))
        funcionario = cursor.fetchone()
        if not funcionario:
            flash("Funcionário não encontrado!")
            return redirect(url_for('listar_cadastros'))
        cursor.execute("SELECT COUNT(*) as count FROM operacoes WHERE responsavel = ? OR responsavel_estorno = ?", 
                       (funcionario['funcionario'], funcionario['funcionario']))
        uso = cursor.fetchone()
        if uso['count'] > 0:
            flash("Não é possível excluir este funcionário, pois ele está vinculado a operações!")
            return redirect(url_for('listar_cadastros'))
        cursor.execute("DELETE FROM funcionarios WHERE id = ?", (id,))
        conexao.commit()
        flash("Funcionário excluído com sucesso!")
    return redirect(url_for('listar_cadastros'))

@app.route('/relatorio', methods=['GET'])
@login_required
def relatorio():
    if current_user.role != 'admin':
        flash("Acesso negado! Apenas administradores podem ver o relatório.")
        logging.warning(f"Usuário {current_user.username} tentou acessar /relatorio sem permissão.")
        return redirect(url_for('menu'))
    with conectar_db() as conexao:
        cursor = conexao.cursor()
        cursor.execute('''SELECT m.id_material, m.material, m.quantidade, m.apresentacao FROM materiais m''')
        estoque = cursor.fetchall()
        logging.debug(f"Estoque carregado: {estoque}")
    return render_template('relatorio.html', estoque=estoque)

@app.route('/relatorio_dispensas', methods=['GET'])
@login_required
def relatorio_dispensas():
    if current_user.role != 'admin':
        flash("Acesso negado! Apenas administradores podem ver o relatório.")
        logging.warning(f"Usuário {current_user.username} tentou acessar /relatorio_dispensas sem permissão.")
        return redirect(url_for('menu'))
    with conectar_db() as conexao:
        cursor = conexao.cursor()
        cursor.execute('''SELECT m.id_material, m.material, m.quantidade, m.apresentacao 
                          FROM materiais m''')
        estoque = cursor.fetchall()
        cursor.execute('''SELECT o.id_material, o.material, SUM(o.quantidade) as quantidade_total, 
                          GROUP_CONCAT(DISTINCT o.responsavel) as responsaveis, 
                          GROUP_CONCAT(DISTINCT o.especialidade) as especialidades, 
                          MIN(o.data_operacao) as primeira_data, MAX(o.data_operacao) as ultima_data
                          FROM operacoes o 
                          WHERE o.operacao = 'Dispensa'
                          GROUP BY o.id_material, o.material''')
        saidas = cursor.fetchall()
        logging.debug(f"Dispensas totais carregadas: {saidas}")
    return render_template('relatorio.html', estoque=estoque, saidas=saidas)

@app.route('/relatorio_estornos', methods=['GET'])
@login_required
def relatorio_estornos():
    if current_user.role != 'admin':
        flash("Acesso negado! Apenas administradores podem ver o relatório.")
        logging.warning(f"Usuário {current_user.username} tentou acessar /relatorio_estornos sem permissão.")
        return redirect(url_for('menu'))
    with conectar_db() as conexao:
        cursor = conexao.cursor()
        cursor.execute('''SELECT m.id_material, m.material, m.quantidade, m.apresentacao 
                          FROM materiais m''')
        estoque = cursor.fetchall()
        cursor.execute('''SELECT o.id_material, o.material, SUM(o.quantidade) as quantidade_total, 
                          GROUP_CONCAT(DISTINCT o.responsavel) as responsaveis, 
                          GROUP_CONCAT(DISTINCT o.responsavel_estorno) as responsaveis_estorno, 
                          MIN(o.data_operacao) as primeira_data, MAX(o.data_operacao) as ultima_data
                          FROM operacoes o 
                          WHERE o.operacao = 'Estorno'
                          GROUP BY o.id_material, o.material''')
        estornos = cursor.fetchall()
        logging.debug(f"Estornos totais carregados: {estornos}")
    return render_template('relatorio.html', estoque=estoque, estornos=estornos)

@app.route('/download_relatorio')
@login_required
def download_relatorio():
    if current_user.role != 'admin':
        flash("Acesso negado! Apenas administradores podem baixar o relatório.")
        logging.warning(f"Usuário {current_user.username} tentou acessar /download_relatorio sem permissão.")
        return redirect(url_for('menu'))
    
    with conectar_db() as conexao:
        cursor = conexao.cursor()
        cursor.execute('''SELECT m.id_material, m.material, m.quantidade, m.apresentacao FROM materiais m''')
        estoque = cursor.fetchall()
        cursor.execute('''SELECT o.id_material, o.material, SUM(o.quantidade) as quantidade_total, 
                          GROUP_CONCAT(DISTINCT o.responsavel) as responsaveis, 
                          GROUP_CONCAT(DISTINCT o.especialidade) as especialidades, 
                          MIN(o.data_operacao) as primeira_data, MAX(o.data_operacao) as ultima_data
                          FROM operacoes o WHERE o.operacao = 'Dispensa' 
                          GROUP BY o.id_material, o.material''')
        saidas = cursor.fetchall()
        cursor.execute('''SELECT o.id_material, o.material, SUM(o.quantidade) as quantidade_total, 
                          GROUP_CONCAT(DISTINCT o.responsavel) as responsaveis, 
                          GROUP_CONCAT(DISTINCT o.responsavel_estorno) as responsaveis_estorno, 
                          MIN(o.data_operacao) as primeira_data, MAX(o.data_operacao) as ultima_data
                          FROM operacoes o WHERE o.operacao = 'Estorno' 
                          GROUP BY o.id_material, o.material''')
        estornos = cursor.fetchall()
    
    wb = Workbook()
    ws_estoque = wb.active
    ws_estoque.title = "Estoque Atual"
    ws_estoque.append(["ID Material", "Material", "Quantidade", "Apresentação"])
    for item in estoque:
        ws_estoque.append([item['id_material'], item['material'], item['quantidade'], item['apresentacao']])
    
    ws_saidas = wb.create_sheet("Saída de Material")
    ws_saidas.append(["ID Material", "Material", "Quantidade Total", "Responsáveis", "Especialidades", "Primeira Data", "Última Data"])
    for saida in saidas:
        ws_saidas.append([saida['id_material'], saida['material'], saida['quantidade_total'], saida['responsaveis'], saida['especialidades'], saida['primeira_data'], saida['ultima_data']])
    
    ws_estornos = wb.create_sheet("Estornos")
    ws_estornos.append(["ID Material", "Material", "Quantidade Total", "Responsáveis Dispensa", "Responsáveis Estorno", "Primeira Data", "Última Data"])
    for estorno in estornos:
        ws_estornos.append([estorno['id_material'], estorno['material'], estorno['quantidade_total'], estorno['responsaveis'], estorno['responsaveis_estorno'], estorno['primeira_data'], estorno['ultima_data']])
    
    output = BytesIO()
    wb.save(output)
    output.seek(0)
    logging.debug("Relatório em Excel gerado com sucesso.")
    return send_file(output, as_attachment=True, download_name="relatorio_operacoes.xlsx")

if __name__ == '__main__':
    if not os.path.exists('estoque.db'):
        init_db()
    app.run(host='0.0.0.0', port=5000, debug=True)