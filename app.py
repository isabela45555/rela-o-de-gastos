from flask import Flask, render_template, jsonify, send_file, redirect, url_for, request
from flask_sqlalchemy import SQLAlchemy
import pandas as pd
from datetime import datetime
import os
import schedule
import threading
import time
import logging
from io import BytesIO
import smtplib
from email.message import EmailMessage
from datetime import timedelta
import requests

# watchdog usado para detecção imediata de alterações em arquivos (VS Excel salvo)
# import opcional para evitar erros se a biblioteca não estiver instalada
watchdog_available = False
try:
    from watchdog.observers import Observer  # type: ignore[import]
    from watchdog.events import FileSystemEventHandler  # type: ignore[import]
    watchdog_available = True
except ImportError:
    logger = logging.getLogger(__name__)
    logger.warning("watchdog não disponível; atualização instantânea será ignorada")


# =========================
# CONFIGURAÇÃO DE LOGGING
# =========================
logging.basicConfig(
    level=logging.INFO,
    format='%(asctime)s - %(levelname)s - %(message)s'
)
logger = logging.getLogger(__name__)

# =========================
# CONFIGURAÇÃO BÁSICA
# =========================
app = Flask(__name__)

app.config["SQLALCHEMY_DATABASE_URI"] = "sqlite:///despesas.db"
app.config["SQLALCHEMY_TRACK_MODIFICATIONS"] = False
app.config["JSON_SORT_KEYS"] = False

db = SQLAlchemy(app)

# =========================
# MODEL
# =========================
class Despesa(db.Model):
    id = db.Column(db.Integer, primary_key=True)
    produto = db.Column(db.String(200))
    fornecedor = db.Column(db.String(200))
    valor = db.Column(db.Float)
    centro_custo = db.Column(db.String(100))
    nf = db.Column(db.String(50))
    forma_pagamento = db.Column(db.String(100))
    data_vencimento = db.Column(db.Date)
    data_lancamento = db.Column(db.Date)
    numero_lancamento = db.Column(db.String(50))
    enviado_pagamento = db.Column(db.String(20))


# Registro de notificações enviadas para evitar duplicatas
class Notificacao(db.Model):
    id = db.Column(db.Integer, primary_key=True)
    despesa_id = db.Column(db.Integer)
    tipo = db.Column(db.String(50))
    data_notificacao = db.Column(db.DateTime)

# =========================
# CRIAR BANCO
# =========================
with app.app_context():
    db.create_all()

# =========================
# CONVERTER VALOR DO EXCEL
# =========================
def parse_valor_excel(valor):
    """Converte valores de diferentes formatos para float."""
    try:
        if pd.isna(valor):
            return 0.0

        s = str(valor)
        s = s.replace("_x000D_", "").strip()
        s = s.replace("R$", "").replace(" ", "")

        if "," in s:
            s = s.replace(".", "").replace(",", ".")

        return float(s)
    except (ValueError, TypeError) as e:
        logger.warning(f"Erro ao converter valor '{valor}': {e}")
        return 0.0

# =========================
# IMPORTAR PLANILHA
# =========================
def importar_planilha():
    """Importa dados de arquivo Excel/CSV para o banco de dados."""
    arquivos_suportados = [
        "Controle de Despesas - TI.xlsx",
        "Controle de Despesas - TI.xls",
        "Controle de Despesas - TI.csv"
    ]
    
    arquivo_encontrado = None
    for arquivo in arquivos_suportados:
        if os.path.exists(arquivo):
            arquivo_encontrado = arquivo
            break
    
    if not arquivo_encontrado:
        logger.warning("Nenhum arquivo de despesas encontrado.")
        return

    try:
        # Tentar abrir o arquivo com retries para lidar com locks enquanto o usuário salva
        max_attempts = 3
        attempt = 0
        while True:
            try:
                if arquivo_encontrado.endswith('.csv'):
                    df = pd.read_csv(arquivo_encontrado, encoding='utf-8')
                else:
                    df = pd.read_excel(arquivo_encontrado, dtype={8: str})
                break
            except Exception as e:
                attempt += 1
                logger.warning(f"Falha ao ler arquivo (tentativa {attempt}/{max_attempts}): {e}")
                if attempt >= max_attempts:
                    raise
                time.sleep(1)
        
        # Limpar linhas vazias
        df = df.dropna(how='all')
        
        # Garantir que operações com o banco ocorram dentro do app context (scheduler roda em thread)
        with app.app_context():
            Despesa.query.delete()
            db.session.commit()

            for _, row in df.iterrows():
                data_venc = pd.to_datetime(row.iloc[6], errors="coerce")
                data_lanc = pd.to_datetime(row.iloc[7], errors="coerce")

                despesa = Despesa(
                    produto=None if pd.isna(row.iloc[0]) else str(row.iloc[0]).strip(),
                    fornecedor=None if pd.isna(row.iloc[1]) else str(row.iloc[1]).strip(),
                    valor=parse_valor_excel(row.iloc[2]),
                    centro_custo=None if pd.isna(row.iloc[3]) else str(row.iloc[3]).strip(),
                    nf=None if pd.isna(row.iloc[4]) else str(row.iloc[4]).strip(),
                    forma_pagamento=None if pd.isna(row.iloc[5]) else str(row.iloc[5]).strip(),
                    data_vencimento=data_venc.date() if pd.notna(data_venc) else None,
                    data_lancamento=data_lanc.date() if pd.notna(data_lanc) else None,
                    numero_lancamento=None if pd.isna(row.iloc[8]) else str(row.iloc[8]).replace(".0", "").strip(),
                    enviado_pagamento=None if pd.isna(row.iloc[9]) else str(row.iloc[9]).strip(),
                )

                db.session.add(despesa)

            db.session.commit()
            logger.info(f"Planilha importada com sucesso! ({len(df)} registros)")
    except Exception as e:
        logger.error(f"Erro ao importar planilha: {e}")
        db.session.rollback()
        raise

# =========================
# VERIFICAR E REIMPORTAR PLANILHA
# =========================
ultima_modificacao = None

def verificar_e_reimportar():
    """Verifica se o arquivo foi modificado e reimporta se necessário.

    Essa função é chamada periodicamente pelo scheduler como fallback, mas na
    maioria dos casos o watchdog iniciará a importação instantaneamente quando
    o Excel grava o arquivo.
    """
    global ultima_modificacao
    
    arquivos = [
        "Controle de Despesas - TI.xlsx",
        "Controle de Despesas - TI.xls",
        "Controle de Despesas - TI.csv"
    ]
    
    arquivo = None
    for a in arquivos:
        if os.path.exists(a):
            arquivo = a
            break
    
    if not arquivo:
        return
    
    modificacao_atual = os.path.getmtime(arquivo)
    
    if ultima_modificacao is None:
        ultima_modificacao = modificacao_atual
        return
    
    if modificacao_atual > ultima_modificacao:
        logger.info(f"Arquivo modificado! Reimportando {arquivo}...")
        try:
            importar_planilha()
            ultima_modificacao = modificacao_atual
        except Exception as e:
            logger.error(f"Erro ao reimportar: {e}")


def enviar_lembrete_email(despesa, dias):
    """Envia e-mail de lembrete sobre uma despesa próxima do vencimento.

    Requer variáveis de ambiente: EMAIL_HOST, EMAIL_PORT, EMAIL_USER, EMAIL_PASS, EMAIL_TO
    """
    host = os.environ.get('EMAIL_HOST')
    port = int(os.environ.get('EMAIL_PORT', '587'))
    user = os.environ.get('EMAIL_USER')
    pwd = os.environ.get('EMAIL_PASS')
    to = os.environ.get('EMAIL_TO', 'isabela.santiago@actdigital.com')
    sms_number = os.environ.get('SMS_NUMBER', '11989271131')

    if not (host and user and pwd and to):
        logger.warning('Config de e-mail incompleta; pulando envio de lembrete')
        return False

    subject = f"Lembrete: fatura '{despesa.produto}' vence em {dias} dia(s)"
    body = f"Produto/Serviço: {despesa.produto}\nFornecedor: {despesa.fornecedor}\nValor: R$ {despesa.valor}\nVencimento: {despesa.data_vencimento.strftime('%d/%m/%Y')}\n\nAcesse o sistema para mais detalhes."

    msg = EmailMessage()
    msg['From'] = user
    msg['To'] = to
    msg['Subject'] = subject
    msg.set_content(body)

    try:
        with smtplib.SMTP(host, port, timeout=10) as smtp:
            smtp.starttls()
            smtp.login(user, pwd)
            smtp.send_message(msg)
        logger.info(f"E-mail enviado para {to} sobre despesa {despesa.id}")
        # Tentar enviar SMS via Twilio se credenciais fornecidas
        tw_sid = os.environ.get('TWILIO_ACCOUNT_SID')
        tw_token = os.environ.get('TWILIO_AUTH_TOKEN')
        tw_from = os.environ.get('TWILIO_FROM')
        if tw_sid and tw_token and tw_from and sms_number:
            enviar_sms_via_twilio(sms_number, f"{despesa.produto} vence em {dias} dia(s). Valor: R$ {despesa.valor}", tw_sid, tw_token, tw_from)
        return True
    except Exception as e:
        logger.error(f"Erro ao enviar e-mail: {e}")
        return False


def enviar_sms_via_twilio(phone, body, sid, token, from_number):
    """Envia SMS via API Twilio (se configurado)."""
    url = f"https://api.twilio.com/2010-04-01/Accounts/{sid}/Messages.json"
    to = phone
    data = {
        'From': from_number,
        'To': to,
        'Body': body
    }
    try:
        resp = requests.post(url, data=data, auth=(sid, token), timeout=10)
        if resp.status_code in (200, 201):
            logger.info(f"SMS enviado para {to} (Twilio)")
            return True
        else:
            logger.error(f"Falha SMS Twilio: {resp.status_code} {resp.text}")
            return False
    except Exception as e:
        logger.error(f"Erro ao enviar SMS via Twilio: {e}")
        return False


def verificar_e_enviar_lembretes(dias_antecedencia=3):
    """Verifica despesas próximas e envia lembretes por e-mail.

    - dias_antecedencia: quantos dias antes do vencimento enviar (padrão 3)
    """
    with app.app_context():
        hoje = datetime.now().date()
        limite = hoje + timedelta(days=dias_antecedencia)

        despesas = Despesa.query.all()
        for d in despesas:
            if not d.data_vencimento:
                continue
            if d.data_vencimento < hoje:
                continue
            dias = (d.data_vencimento - hoje).days
            if 0 <= dias <= dias_antecedencia:
                # verificar se já existiu notificação hoje
                recente = Notificacao.query.filter_by(despesa_id=d.id, tipo='vencimento').order_by(Notificacao.data_notificacao.desc()).first()
                if recente and (datetime.now() - recente.data_notificacao).days < 1:
                    continue

                enviado = enviar_lembrete_email(d, dias)
                if enviado:
                    n = Notificacao(despesa_id=d.id, tipo='vencimento', data_notificacao=datetime.now())
                    db.session.add(n)
                    db.session.commit()
                    logger.info(f"Notificação registrada para despesa {d.id}")


def agendar_verificacao():
    # Reimporta a planilha quando alterada (fallback programado)
    schedule.every(5).minutes.do(verificar_e_reimportar)
    # Envia lembretes diários às 08:00 sobre faturas vencendo em até N dias
    # Dias de antecedência podem ser configurados pela variável EMAIL_DIAS_ANTECEDENCIA
    dias = int(os.environ.get('EMAIL_DIAS_ANTECEDENCIA', '3'))
    schedule.every().day.at("08:00").do(lambda: verificar_e_enviar_lembretes(dias))
    
    while True:
        schedule.run_pending()
        time.sleep(1)


def iniciar_watchdog():
    """Inicializa o observador de sistema de arquivos para detectar alterações no
    arquivo de despesas imediatamente após ele ser salvo.

    Se `watchdog` não estiver disponível, retorna None imediatamente.
    """
    if not watchdog_available:
        logger.warning("iniciar_watchdog chamado, mas watchdog não está instalado.")
        return None

    arquivos = [
        "Controle de Despesas - TI.xlsx",
        "Controle de Despesas - TI.xls",
        "Controle de Despesas - TI.csv"
    ]
    
    class PlanilhaHandler(FileSystemEventHandler):
        def on_modified(self, event):
            # o Excel pode gerar vários eventos; filtramos apenas pelo nome base
            nome = os.path.basename(event.src_path)
            if nome in arquivos:
                logger.info(f"Detectada modificação em {nome} via watchdog, reimportando...")
                try:
                    importar_planilha()
                    # atualizar timestamp para evitar que o agendador também reimporte
                    global ultima_modificacao
                    ultima_modificacao = os.path.getmtime(event.src_path)
                except Exception as e:
                    logger.error(f"Erro ao reimportar via watchdog: {e}")
    
    observer = Observer()
    observer.schedule(PlanilhaHandler(), path='.', recursive=False)
    observer.daemon = True
    observer.start()
    return observer

# =========================
# ROTA PRINCIPAL
# =========================
@app.route("/")
def index():
    """Renderiza a página principal com resumo de despesas."""
    try:
        despesas = Despesa.query.all()
        # detectar parâmetros de URL
        atualizado = request.args.get('atualizado') == '1'
        filtro = request.args.get('filtrar')  # atualmente só suportamos 'vencidas'

        dados = []
        proximas = []
        total = 0

        hoje = datetime.now().date()
        ano_atual = hoje.year

        vencidas_count = 0
        proximas_upcoming_count = 0
        vencidas_total = 0.0

        for d in despesas:
            if not d.data_vencimento:
                continue

            # Apenas este ano
            if d.data_vencimento.year != ano_atual:
                continue

            valor = float(d.valor) if d.valor else 0.0
            dias_para_vencer = (d.data_vencimento - hoje).days

            # Verificar se foi enviada para pagamento
            foi_enviada = d.enviado_pagamento and str(d.enviado_pagamento).strip().lower() == "sim"

            # Atualizar contadores globais indiferente de filtro
            if dias_para_vencer < 0 and not foi_enviada:
                vencidas_count += 1
                vencidas_total += valor
            if not foi_enviada and 0 <= dias_para_vencer <= 30:
                total += valor
                proximas_upcoming_count += 1

            # aplicar filtro, se houver
            if filtro == 'vencidas' and not (dias_para_vencer < 0 and not foi_enviada):
                continue

            # preencher listas para exibição normal ou filtrada
            if not foi_enviada and 0 <= dias_para_vencer <= 30:
                proximas.append({
                    "Produto/Serviço": d.produto,
                    "Fornecedor": d.fornecedor,
                    "Nº do Lançamento": str(int(float(d.numero_lancamento))) if d.numero_lancamento and str(d.numero_lancamento).replace(".", "", 1).isdigit() else (d.numero_lancamento or ""),
                    "Valor_fmt": formatar_moeda(valor),
                    "Data de Vencimento_fmt": d.data_vencimento.strftime("%d/%m/%Y"),
                    "Dias para Vencer": dias_para_vencer
                })

            dados.append({
                "Produto/Serviço": d.produto,
                "Fornecedor": d.fornecedor,
                "Valor": formatar_moeda(valor),
                "Centro de Custo": d.centro_custo,
                "Nº da NF": d.nf,
                "Forma de Pagamento": d.forma_pagamento,
                "Data de Vencimento": d.data_vencimento.strftime("%d/%m/%Y"),
                "Data de Lançamento": d.data_lancamento.strftime("%d/%m/%Y") if d.data_lancamento else "",
                "Nº do Lançamento": d.numero_lancamento or "",
                "Enviado para Pagamento?": d.enviado_pagamento,
                "Dias para Vencer": dias_para_vencer
            })

        total_fmt = formatar_moeda(total)
        vencidas_total_fmt = formatar_moeda(vencidas_total)
        columns = list(dados[0].keys()) if dados else []

        # sinalizamos para o template qual filtro está ativo (ou None)
        filtro_ativo = filtro

        # preparar timestamp para exibir quando a última importação ocorreu
        ultima = None
        if ultima_modificacao:
            ultima = datetime.fromtimestamp(ultima_modificacao).strftime("%d/%m/%Y %H:%M:%S")

        return render_template(
            "index.html",
            dados=dados,
            proximas=proximas,
            total=total_fmt,
            vencidas_count=vencidas_count,
            vencidas_total=vencidas_total_fmt,
            proximas_upcoming_count=proximas_upcoming_count,
            columns=columns,
            ultima_importacao=ultima,
            atualizado=atualizado,
            filtro=filtro_ativo
        )
    except Exception as e:
        logger.error(f"Erro ao renderizar página principal: {e}")
        return render_template("index.html", erro="Erro ao carregar dados"), 500

# =========================
# ROTA PARA ATUALIZAR MANUALMENTE
# =========================
@app.route("/atualizar")
def atualizar():
    """Gatilho manual para reler a planilha e repopular o banco.

    Ao concluir redireciona para a página principal com um parâmetro
    `?atualizado=1` que aciona uma mensagem de confirmação.
    O mesmo fluxo gera um snapshot HTML do layout atual para que o
    arquivo `Controle de Gastos da Empresa.html` reflita os dados da
    planilha.
    """
    try:
        importar_planilha()
        logger.info("Atualização manual solicitada via rota /atualizar")

        # gerar cópia estática atualizada (sem meta-refresh)
        try:
            html = index()  # chamamos a função de visualização para montar o conteúdo
            # se index retornar Response, extrair texto
            if hasattr(html, 'get_data'):
                html = html.get_data(as_text=True)
            with open("Controle de Gastos da Empresa.html", "w", encoding="utf-8") as f:
                f.write(html)
            logger.info("HTML estático atualizado com os dados da planilha")
        except Exception as e:
            logger.error(f"Erro ao gerar HTML estático: {e}")
    except Exception as e:
        logger.error(f"Erro durante atualização manual: {e}")
    return redirect(url_for('index', atualizado=1))

# =========================
# ROTA DE EXPORTAÇÃO
# =========================
@app.route("/exportar")
def exportar_csv():
    """Exporta os dados em formato CSV."""
    try:
        despesas = Despesa.query.all()
        
        dados = []
        hoje = datetime.now().date()
        ano_atual = hoje.year
        
        for d in despesas:
            if d.data_vencimento and d.data_vencimento.year == ano_atual:
                valor = float(d.valor) if d.valor else 0.0
                dados.append({
                    "Produto/Serviço": d.produto or "",
                    "Fornecedor": d.fornecedor or "",
                    "Valor": valor,
                    "Centro de Custo": d.centro_custo or "",
                    "Nº da NF": d.nf or "",
                    "Forma de Pagamento": d.forma_pagamento or "",
                    "Data de Vencimento": d.data_vencimento.strftime("%d/%m/%Y") if d.data_vencimento else "",
                    "Data de Lançamento": d.data_lancamento.strftime("%d/%m/%Y") if d.data_lancamento else "",
                    "Nº do Lançamento": d.numero_lancamento or "",
                    "Enviado para Pagamento": d.enviado_pagamento or ""
                })
        
        if not dados:
            return jsonify({"erro": "Nenhum dado para exportar"}), 404
        
        df = pd.DataFrame(dados)
        
        output = BytesIO()
        df.to_csv(output, index=False, encoding='utf-8-sig')
        output.seek(0)
        
        return send_file(
            output,
            mimetype="text/csv",
            as_attachment=True,
            download_name=f"despesas_{datetime.now().strftime('%d_%m_%Y')}.csv"
        )
    except Exception as e:
        logger.error(f"Erro ao exportar CSV: {e}")
        return jsonify({"erro": "Erro ao exportar dados"}), 500

# =========================
# ROTA DE API
# =========================
@app.route("/api/resumo")
def api_resumo():
    """Retorna um resumo em JSON."""
    try:
        despesas = Despesa.query.all()
        
        hoje = datetime.now().date()
        ano_atual = hoje.year
        
        vencidas_count = 0
        proximas_count = 0
        total = 0
        vencidas_total = 0.0
        
        for d in despesas:
            if not d.data_vencimento or d.data_vencimento.year != ano_atual:
                continue
            
            valor = float(d.valor) if d.valor else 0.0
            dias = (d.data_vencimento - hoje).days
            foi_enviada = d.enviado_pagamento and str(d.enviado_pagamento).strip().lower() == "sim"
            
            if dias < 0 and not foi_enviada:
                vencidas_count += 1
                vencidas_total += valor
            
            if not foi_enviada and 0 <= dias <= 30:
                proximas_count += 1
                total += valor
        
        # também incluímos o momento da última importação para que o front
        # possa detectar automaticamente quando reabastecer os dados
        ultima = None
        if ultima_modificacao:
            ultima = datetime.fromtimestamp(ultima_modificacao).isoformat()

        return jsonify({
            "vencidas": vencidas_count,
            "vencidas_total": vencidas_total,
            "proximas": proximas_count,
            "total": total,
            "data_atualizacao": datetime.now().isoformat(),
            "ultima_importacao": ultima
        })
    except Exception as e:
        logger.error(f"Erro na API de resumo: {e}")
        return jsonify({"erro": str(e)}), 500

# =========================
# FUNÇÕES AUXILIARES
# =========================
def formatar_moeda(valor):
    """Formata um valor numérico como moeda brasileira."""
    return f"{valor:,.2f}".replace(",", "X").replace(".", ",").replace("X", ".")

# =========================
# TRATAMENTO DE ERROS GLOBAL
# =========================
@app.errorhandler(404)
def not_found(error):
    return jsonify({"erro": "Página não encontrada"}), 404

@app.errorhandler(500)
def internal_error(error):
    logger.error(f"Erro interno: {error}")
    return jsonify({"erro": "Erro interno do servidor"}), 500

# =========================
# IMPORTAR AO INICIAR
# =========================
with app.app_context():
    try:
        db.create_all()
        importar_planilha()
        logger.info("Aplicação inicializada com sucesso!")
    except Exception as e:
        logger.error(f"Erro ao inicializar aplicação: {e}")

# =========================
# INICIAR SCHEDULER EM BACKGROUND
# =========================
thread_scheduler = threading.Thread(target=agendar_verificacao, daemon=True)
thread_scheduler.start()
logger.info("Scheduler iniciado em background")

# inicia observador de arquivos para atualizações instantâneas
try:
    observer = iniciar_watchdog()
    if observer is not None:
        logger.info("Watchdog iniciado para monitorar alterações no arquivo de despesas")
    else:
        logger.info("Watchdog não foi ativado (biblioteca ausente ou falha na importação)")
except Exception as e:
    logger.error(f"Não foi possível iniciar watchdog: {e}")

# =========================
# START
# =========================
if __name__ == "__main__":
    logger.info("Iniciando aplicação Flask...")
    app.run(debug=False, host="0.0.0.0", port=5000)
