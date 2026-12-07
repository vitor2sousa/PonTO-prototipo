# app.py — Sistema de Ponto (protótipo) para órgãos públicos do Tocantins
# Requisitos:
#   pip install -r requirements.txt
#   sudo dnf install zbar -y
# Configuração via arquivo .env (veja .env.example)

import os
import re
import ssl
import smtplib
import calendar
import csv
import threading
import unicodedata
from email.message import EmailMessage
from datetime import date, datetime
from zoneinfo import ZoneInfo

# Carrega variáveis de ambiente do .env
from dotenv import load_dotenv
load_dotenv()

# Hash de senhas
import bcrypt

os.environ["ZBAR_DEBUG"] = "0"

import cv2
import qrcode
from PIL import Image, ImageDraw, ImageFont
from pyzbar.pyzbar import decode

# Feriados nacionais/estaduais (opcional — fallback seguro se ausente)
try:
    import holidays as _holidays_lib
    _HOLIDAYS_OK = True
except Exception:
    _holidays_lib = None
    _HOLIDAYS_OK = False

# Geração de .pdf (opcional — fallback seguro se ausente)
try:
    from reportlab.lib.pagesizes import A4
    from reportlab.lib.units import mm
    from reportlab.lib import colors
    from reportlab.lib.enums import TA_CENTER, TA_LEFT, TA_RIGHT
    from reportlab.lib.styles import ParagraphStyle
    from reportlab.platypus import (
        SimpleDocTemplate, Paragraph, Table, TableStyle, Spacer, PageBreak,
    )
    _PDF_OK = True
except Exception:
    A4 = None
    _PDF_OK = False

# Leitura/escrita de .xlsx (opcional — fallback seguro se ausente)
try:
    from openpyxl import Workbook, load_workbook
    _OPENPYXL_OK = True
except Exception:
    _OPENPYXL_OK = False

import customtkinter as ctk
from tkinter import messagebox, filedialog, BooleanVar
from sqlalchemy import (
    create_engine, Column, Integer, String, Boolean, DateTime, Date, Time,
    ForeignKey, CheckConstraint, UniqueConstraint, func
)
from sqlalchemy.orm import declarative_base, sessionmaker

# ---------------------------------------------------------------------------
# CONFIGURAÇÃO (via .env)
# ---------------------------------------------------------------------------
DB_URL = os.getenv(
    "DB_URL",
    "postgresql+psycopg2://ponto_user:sua_senha@localhost:5432/ponto",
)

SMTP_HOST = os.getenv("SMTP_HOST", "smtp.seudominio.com")
SMTP_PORT = int(os.getenv("SMTP_PORT", "587"))
SMTP_USER = os.getenv("SMTP_USER", "no-reply@seudominio.com")
SMTP_PASS = os.getenv("SMTP_PASS", "senha")
EMAIL_ATIVO = os.getenv("EMAIL_ATIVO", "false").lower() == "true"

GESTOR_CPF = os.getenv("GESTOR_CPF", "07914957100")
GESTOR_SENHA = os.getenv("GESTOR_SENHA", "051286.v")
GESTOR_NUM_FUNCIONAL = os.getenv("GESTOR_NUM_FUNCIONAL", "12010766-2")
GESTOR_NOME = os.getenv("GESTOR_NOME", "Vitor")
GESTOR_EMAIL = os.getenv("GESTOR_EMAIL", "vitor@exemplo.com")

# Fuso horário padrão (Tocantins = America/Araguaina)
TZ_PADRAO = os.getenv("TZ_PADRAO", "America/Araguaina")

# Modo desenvolvimento: quando True, valida só o formato do CPF/CNPJ
# (11/14 dígitos, não todos iguais) sem checar os dígitos verificadores.
# Útil para cadastrar funcionários de TESTE com CPFs inventados.
# DEIXE False EM PRODUÇÃO (validação rigorosa ligada por padrão).
CPF_DEV = os.getenv("CPF_DEV", "false").lower() == "true"

# ---------------------------------------------------------------------------
# CONSTANTES DE IDIOMA (PT-BR, independente do locale do SO)
# ---------------------------------------------------------------------------
MESES_PT = [
    "", "Janeiro", "Fevereiro", "Março", "Abril", "Maio", "Junho",
    "Julho", "Agosto", "Setembro", "Outubro", "Novembro", "Dezembro",
]
DIAS_SEMANA_PT = [
    "Segunda-feira", "Terça-feira", "Quarta-feira",
    "Quinta-feira", "Sexta-feira", "Sábado", "Domingo",
]

NIVEL_LABELS = {0: "Gestor", 1: "RH", 2: "Funcionário"}
LABEL_NIVEL = {v: k for k, v in NIVEL_LABELS.items()}

# Fusos horários brasileiros selecionáveis na abertura
ZONAS_BR = [
    ("America/Araguaina", "Tocantins (Araguaína / Palmas)"),
    ("America/Sao_Paulo", "Brasília / SP / RJ / MG"),
    ("America/Belem", "Belém / PA"),
    ("America/Fortaleza", "Fortaleza / CE"),
    ("America/Recife", "Recife / PE"),
    ("America/Maceio", "Maceió / AL"),
    ("America/Bahia", "Salvador / BA"),
    ("America/Cuiaba", "Cuiabá / MT"),
    ("America/Campo_Grande", "Campo Grande / MS"),
    ("America/Manaus", "Manaus / AM"),
    ("America/Porto_Velho", "Porto Velho / RO"),
    ("America/Rio_Branco", "Rio Branco / AC"),
    ("America/Noronha", "Fernando de Noronha"),
]

# ---------------------------------------------------------------------------
# VALIDAÇÃO DE CPF E CNPJ (com dígitos verificadores)
# ---------------------------------------------------------------------------
def normalizar_cpf(cpf: str) -> str:
    return re.sub(r"\D", "", cpf or "")


def normalizar_cnpj(cnpj: str) -> str:
    return re.sub(r"\D", "", cnpj or "")


def validar_cpf(cpf: str) -> bool:
    cpf = normalizar_cpf(cpf)
    if len(cpf) != 11:
        return False
    if cpf == cpf[0] * 11:
        return False
    if CPF_DEV:
        # Modo desenvolvimento: só confere o formato (11 dígitos, não repetidos).
        return True
    for i in (9, 10):
        soma = sum(int(cpf[j]) * ((i + 1) - j) for j in range(i))
        d = (soma * 10) % 11
        if d == 10:
            d = 0
        if d != int(cpf[i]):
            return False
    return True


def validar_cnpj(cnpj: str) -> bool:
    cnpj = normalizar_cnpj(cnpj)
    if len(cnpj) != 14:
        return False
    if cnpj == cnpj[0] * 14:
        return False
    if CPF_DEV:
        # Modo desenvolvimento: só confere o formato (14 dígitos, não repetidos).
        return True
    pesos1 = [5, 4, 3, 2, 9, 8, 7, 6, 5, 4, 3, 2]
    pesos2 = [6] + pesos1
    soma = sum(int(cnpj[i]) * pesos1[i] for i in range(12))
    d1 = soma % 11
    d1 = 0 if d1 < 2 else 11 - d1
    if d1 != int(cnpj[12]):
        return False
    soma = sum(int(cnpj[i]) * pesos2[i] for i in range(13))
    d2 = soma % 11
    d2 = 0 if d2 < 2 else 11 - d2
    if d2 != int(cnpj[13]):
        return False
    return True


def formatar_cpf(cpf: str) -> str:
    c = normalizar_cpf(cpf)
    if len(c) != 11:
        return cpf
    return f"{c[:3]}.{c[3:6]}.{c[6:9]}-{c[9:]}"


def formatar_cnpj(cnpj: str) -> str:
    c = normalizar_cnpj(cnpj)
    if len(c) != 14:
        return cnpj
    return f"{c[:2]}.{c[2:5]}.{c[5:8]}/{c[8:12]}-{c[12:]}"


# ---------------------------------------------------------------------------
# GERAÇÃO DE QR CODE (crachá do funcionário)
# ---------------------------------------------------------------------------
def gerar_qr_imagem(conteudo: str, box_size: int = 10, border: int = 2):
    """Gera um QR code (PIL Image RGB preto/branco) a partir de um texto."""
    qr = qrcode.QRCode(
        version=None,
        error_correction=qrcode.constants.ERROR_CORRECT_M,
        box_size=box_size,
        border=border,
    )
    qr.add_data(conteudo or "")
    qr.make(fit=True)
    return qr.make_image(fill_color="black", back_color="white").convert("RGB")


def _fonte_cracha(pixels: int, bold: bool = False):
    """Localiza uma fonte TrueType (DejaVu) com fallback; lida com acentos."""
    if bold:
        candidatos = [
            "/usr/share/fonts/dejavu/DejaVuSans-Bold.ttf",
            "/usr/share/fonts/truetype/dejavu/DejaVuSans-Bold.ttf",
        ]
    else:
        candidatos = [
            "/usr/share/fonts/dejavu/DejaVuSans.ttf",
            "/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf",
        ]
    for p in candidatos:
        try:
            return ImageFont.truetype(p, pixels)
        except Exception:
            continue
    return ImageFont.load_default()


def montar_cracha(qr_img, nome: str, cpf_fmt: str, funcional: str = ""):
    """Compõe uma imagem de crachá (PIL): QR + nome + CPF + nº funcional."""
    W, H = 440, 600
    base = Image.new("RGB", (W, H), "white")
    d = ImageDraw.Draw(base)
    d.rectangle([0, 0, W - 1, H - 1], outline="#cccccc", width=2)
    # QR centralizado no topo
    qr = qr_img.resize((320, 320))
    base.paste(qr, ((W - 320) // 2, 50))
    # Textos centralizados embaixo do QR
    y = 400
    fonte_n = _fonte_cracha(26, bold=True)
    fonte_c = _fonte_cracha(20, bold=False)
    itens = [(nome, fonte_n, "black"), (cpf_fmt, fonte_c, "#333333")]
    if funcional:
        itens.append((f"Nº funcional: {funcional}", fonte_c, "#666666"))
    for texto, fonte, cor in itens:
        if not texto:
            continue
        try:
            bb = d.textbbox((0, 0), texto, font=fonte)
            tw, th = bb[2] - bb[0], bb[3] - bb[1]
        except Exception:
            tw, th = 120, 24
        d.text(((W - tw) // 2, y), texto, font=fonte, fill=cor)
        y += th + 12
    return base


# ---------------------------------------------------------------------------
# SENHAS (bcrypt + migração automática de senhas legadas em texto puro)
# ---------------------------------------------------------------------------
def hash_senha(senha: str) -> str:
    return bcrypt.hashpw(senha.encode("utf-8"), bcrypt.gensalt()).decode("utf-8")


def senha_eh_hash(s: str) -> bool:
    return bool(s) and s.startswith("$2")


def verificar_senha(senha: str, armazenada: str) -> bool:
    if not armazenada:
        return False
    if senha_eh_hash(armazenada):
        try:
            return bcrypt.checkpw(senha.encode("utf-8"), armazenada.encode("utf-8"))
        except Exception:
            return False
    # Legado: texto puro (será migrado no login)
    return senha == armazenada


# ---------------------------------------------------------------------------
# MODELOS
# ---------------------------------------------------------------------------
Base = declarative_base()


class Orgao(Base):
    __tablename__ = "orgaos"
    id = Column(Integer, primary_key=True)
    nome = Column(String, nullable=False)
    cnpj = Column(String, nullable=False, unique=True)
    criado_em = Column(DateTime, default=func.now())


class Jornada(Base):
    __tablename__ = "jornadas"
    id = Column(Integer, primary_key=True)
    orgao_id = Column(Integer, ForeignKey("orgaos.id"))
    nome = Column(String, nullable=False)
    entrada = Column(Time, nullable=False)
    saida = Column(Time, nullable=False)


class Usuario(Base):
    __tablename__ = "usuarios"
    id = Column(Integer, primary_key=True)
    orgao_id = Column(Integer, ForeignKey("orgaos.id"), nullable=True)
    jornada_id = Column(Integer, ForeignKey("jornadas.id"), nullable=True)
    nome = Column(String, nullable=False)
    cpf = Column(String, nullable=False, unique=True)
    email = Column(String, nullable=False)
    numero_funcional = Column(String, nullable=True)
    nivel = Column(Integer, nullable=False, default=2)
    ativo = Column(Boolean, default=True)
    senha = Column(String, nullable=True)
    bate_ponto = Column(Boolean, default=True)
    __table_args__ = (CheckConstraint("nivel IN (0,1,2)", name="ck_nivel"),)


class Registro(Base):
    # ATENÇÃO: registros de ponto são IMUTÁVEIS — não há função de edição
    # nem exclusão. Cada batida cria um novo Registro definitivo.
    __tablename__ = "registros"
    id = Column(Integer, primary_key=True)
    usuario_id = Column(Integer, ForeignKey("usuarios.id"))
    tipo = Column(String, nullable=False)
    timestamp = Column(DateTime, nullable=False)  # setado explicitamente (tz selecionada)
    origem = Column(String, nullable=False)
    __table_args__ = (
        CheckConstraint("tipo IN ('entrada','saida')", name="ck_tipo"),
        CheckConstraint("origem IN ('quiosque','remoto_cpf')", name="ck_origem"),
    )


class DataCalendario(Base):
    """Feriados e pontos facultativos. orgao_id NULL = geral/nacional/estadual;
    preenchido = específico do órgão."""
    __tablename__ = "datas_calendario"
    id = Column(Integer, primary_key=True)
    orgao_id = Column(Integer, ForeignKey("orgaos.id"), nullable=True)
    data = Column(Date, nullable=False)
    descricao = Column(String, nullable=False, default="")
    tipo = Column(String, nullable=False)  # 'feriado' | 'facultativo'
    __table_args__ = (
        CheckConstraint("tipo IN ('feriado','facultativo')", name="ck_tipo_data"),
    )


class OcorrenciaDia(Base):
    """Ocorrência lançada pelo RH/Gestor para um dia sem batida
    (Falta, Justificado, Atestado, Abono). A batida de ponto sempre prevalece
    na exibição do horário; a ocorrência é apenas um lançamento auditável."""
    __tablename__ = "ocorrencias_dia"
    id = Column(Integer, primary_key=True)
    usuario_id = Column(Integer, ForeignKey("usuarios.id"), nullable=False)
    data = Column(Date, nullable=False)
    tipo = Column(String, nullable=False)  # 'Falta','Justificado','Atestado','Abono'
    justificativa = Column(String, nullable=True)
    lancado_por_id = Column(Integer, ForeignKey("usuarios.id"), nullable=True)
    criado_em = Column(DateTime, default=func.now())
    __table_args__ = (
        CheckConstraint(
            "tipo IN ('Falta','Justificado','Atestado','Abono')", name="ck_ocorr_tipo"
        ),
        UniqueConstraint("usuario_id", "data", name="uq_ocorr_usuario_data"),
    )


engine = create_engine(DB_URL, echo=False, future=True)
Base.metadata.create_all(engine)
Session = sessionmaker(bind=engine, future=True)


def seed_gestor():
    """Cria o gestor inicial (se não existir) e garante que a senha esteja em hash."""
    with Session() as s:
        g = s.query(Usuario).filter_by(cpf=normalizar_cpf(GESTOR_CPF)).first()
        if g is None:
            g = Usuario(
                orgao_id=None, jornada_id=None, nome=GESTOR_NOME,
                cpf=normalizar_cpf(GESTOR_CPF), email=GESTOR_EMAIL,
                numero_funcional=GESTOR_NUM_FUNCIONAL, nivel=0, ativo=True,
                senha=hash_senha(GESTOR_SENHA), bate_ponto=False,
            )
            s.add(g)
            s.commit()
            print(f"[SEED] Gestor criado: CPF {formatar_cpf(GESTOR_CPF)}")
        elif not senha_eh_hash(g.senha or ""):
            g.senha = hash_senha(GESTOR_SENHA)
            s.commit()
            print("[SEED] Senha do gestor migrada para hash.")


seed_gestor()


# ---------------------------------------------------------------------------
# REGRAS DE NEGÓCIO
# ---------------------------------------------------------------------------
def niveis_permitidos(nivel_logado: int):
    """Níveis que o usuário logado pode criar/editar (até o próprio nível).
    Gestor (0) -> [0, 1, 2]; RH (1) -> [1, 2]; Funcionário (2) -> []."""
    if nivel_logado == 0:
        return [0, 1, 2]
    if nivel_logado == 1:
        return [1, 2]
    return []


def buscar_usuario_por_cpf(cpf, apenas_bate_ponto=False):
    cpf = normalizar_cpf(cpf)
    with Session() as s:
        q = s.query(Usuario).filter_by(cpf=cpf, ativo=True)
        if apenas_bate_ponto:
            q = q.filter_by(bate_ponto=True)
        return q.first()


def autenticar(cpf, senha):
    cpf = normalizar_cpf(cpf)
    with Session() as s:
        u = s.query(Usuario).filter_by(cpf=cpf, ativo=True).first()
        if u and verificar_senha(senha, u.senha or ""):
            # Migração automática: senhas legadas em texto puro viram hash
            if not senha_eh_hash(u.senha or ""):
                u.senha = hash_senha(senha)
                s.commit()
            return u
        return None


def registros_do_dia(usuario_id, hoje):
    with Session() as s:
        return (
            s.query(Registro)
            .filter(Registro.usuario_id == usuario_id)
            .filter(func.date(Registro.timestamp) == hoje)
            .order_by(Registro.timestamp)
            .all()
        )


def proximo_tipo(usuario_id, hoje):
    """2 pontos por dia: entrada + saída. Retorna None se o dia já fechou."""
    regs = registros_do_dia(usuario_id, hoje)
    if not regs:
        return "entrada"
    if len(regs) >= 2:
        return None
    return "saida" if regs[-1].tipo == "entrada" else "entrada"


def registrar_ponto(usuario_id, tipo, origem, tz):
    """Cria um Registro IMUTÁVEL. Lança exceção em caso de erro de BD."""
    with Session() as s:
        reg = Registro(
            usuario_id=usuario_id,
            tipo=tipo,
            origem=origem,
            timestamp=datetime.now(tz).replace(tzinfo=None),
        )
        s.add(reg)
        s.commit()
        s.refresh(reg)
        return reg


def registros_do_mes(usuario_id, ano, mes):
    primeiro = date(ano, mes, 1)
    ultimo_dia = calendar.monthrange(ano, mes)[1]
    ultimo = date(ano, mes, ultimo_dia)
    with Session() as s:
        return (
            s.query(Registro)
            .filter(Registro.usuario_id == usuario_id)
            .filter(func.date(Registro.timestamp) >= primeiro)
            .filter(func.date(Registro.timestamp) <= ultimo)
            .order_by(Registro.timestamp)
            .all()
        )


def agrupar_por_dia(registros):
    por_dia = {}
    for r in registros:
        dia = r.timestamp.date()
        if dia not in por_dia:
            por_dia[dia] = {"entrada": None, "saida": None}
        if r.tipo == "entrada" and por_dia[dia]["entrada"] is None:
            por_dia[dia]["entrada"] = r.timestamp
        elif r.tipo == "saida":
            por_dia[dia]["saida"] = r.timestamp
    return por_dia


# ---------------------------------------------------------------------------
# CALENDÁRIO (feriados/pontos facultativos) — com fallback se `holidays` ausente
# ---------------------------------------------------------------------------
def feriados_do_ano(ano, uf="TO", pais="BR"):
    """Retorna {date: nome} dos feriados nacionais/estaduais do ano.
    Requer a biblioteca `holidays`; retorna {} se não estiver instalada."""
    if not _HOLIDAYS_OK:
        return {}
    try:
        try:
            hd = _holidays_lib.country_holidays(pais, subdiv=uf, years=ano)
        except AttributeError:
            # API legada (holidays < 0.25): holidays.BR(subdiv=..., years=...)
            mod = getattr(_holidays_lib, pais, None)
            hd = mod(subdiv=uf, years=ano) if mod else {}
        return {d: nome for d, nome in dict(hd).items()}
    except Exception:
        return {}


def listar_datas_calendario(orgao_id):
    """Datas que se aplicam ao órgão: gerais (orgao_id NULL) + próprias."""
    with Session() as s:
        return (
            s.query(DataCalendario)
            .filter((DataCalendario.orgao_id == orgao_id)
                    | (DataCalendario.orgao_id.is_(None)))
            .order_by(DataCalendario.data)
            .all()
        )


def _mapa_datas_mes(orgao_id, ano, mes):
    """{date: (tipo, descricao)} para o mês, considerando gerais + do órgão."""
    out = {}
    for d in listar_datas_calendario(orgao_id):
        if d.data.year == ano and d.data.month == mes:
            out[d.data] = (d.tipo, d.descricao)
    return out


def criar_data_calendario(orgao_id, data, tipo, descricao, geral=False,
                          nivel_logado=None):
    # Datas gerais (orgao_id=None) só a administração (nível 0) pode criar/editar.
    if geral and nivel_logado != 0:
        raise PermissionError(
            "Apenas a administração (Gestor) pode gerenciar datas gerais "
            "para todos os órgãos."
        )
    with Session() as s:
        # Atualiza se já existe (mesma data, mesmo escopo órgão/geral)
        q = s.query(DataCalendario).filter(DataCalendario.data == data)
        if geral:
            q = q.filter(DataCalendario.orgao_id.is_(None))
        else:
            q = q.filter(DataCalendario.orgao_id == orgao_id)
        existente = q.first()
        oid = None if geral else orgao_id
        if existente:
            existente.orgao_id = oid
            existente.tipo = tipo
            existente.descricao = descricao
        else:
            s.add(DataCalendario(
                orgao_id=oid, data=data, tipo=tipo, descricao=descricao,
            ))
        s.commit()


def excluir_data_calendario(data_id, nivel_logado=None):
    with Session() as s:
        d = s.get(DataCalendario, data_id)
        if not d:
            return
        # Datas gerais (orgao_id=None) só a administração (nível 0) pode excluir.
        if d.orgao_id is None and nivel_logado != 0:
            raise PermissionError(
                "Apenas a administração (Gestor) pode gerenciar datas gerais "
                "para todos os órgãos."
            )
        s.delete(d)
        s.commit()


def importar_feriados_do_ano(orgao_id, ano, uf="TO", geral=False, nivel_logado=None):
    """Importa feriados nacionais/estaduais. Retorna (adicionados, total_feriados).

    Se geral=True, importa como datas gerais (orgao_id=None) — exige nível 0.
    """
    if geral and nivel_logado != 0:
        raise PermissionError(
            "Apenas a administração (Gestor) pode gerenciar datas gerais "
            "para todos os órgãos."
        )
    feriados = feriados_do_ano(ano, uf)
    adicionados = 0
    oid = None if geral else orgao_id
    with Session() as s:
        for d, nome in feriados.items():
            if geral:
                existe = (
                    s.query(DataCalendario)
                    .filter(DataCalendario.data == d)
                    .filter(DataCalendario.orgao_id.is_(None))
                    .first()
                )
            else:
                existe = (
                    s.query(DataCalendario)
                    .filter(DataCalendario.data == d)
                    .filter((DataCalendario.orgao_id == orgao_id)
                            | (DataCalendario.orgao_id.is_(None)))
                    .first()
                )
            if not existe:
                s.add(DataCalendario(
                    orgao_id=oid, data=d, tipo="feriado", descricao=nome,
                ))
                adicionados += 1
        s.commit()
    return adicionados, len(feriados)


# ---------------------------------------------------------------------------
# OCORRÊNCIAS DO DIA (lançadas pelo RH/Gestor)
# ---------------------------------------------------------------------------
def listar_ocorrencias_mes(usuario_id, ano, mes):
    primeiro = date(ano, mes, 1)
    ultimo = date(ano, mes, calendar.monthrange(ano, mes)[1])
    with Session() as s:
        return (
            s.query(OcorrenciaDia)
            .filter(OcorrenciaDia.usuario_id == usuario_id)
            .filter(OcorrenciaDia.data >= primeiro)
            .filter(OcorrenciaDia.data <= ultimo)
            .all()
        )


def salvar_ocorrencia(usuario_id, data, tipo, justificativa, lancado_por_id):
    with Session() as s:
        o = s.query(OcorrenciaDia).filter_by(
            usuario_id=usuario_id, data=data,
        ).first()
        if o:
            o.tipo = tipo
            o.justificativa = justificativa
            o.lancado_por_id = lancado_por_id
        else:
            s.add(OcorrenciaDia(
                usuario_id=usuario_id, data=data, tipo=tipo,
                justificativa=justificativa, lancado_por_id=lancado_por_id,
            ))
        s.commit()


def excluir_ocorrencia(ocorrencia_id):
    with Session() as s:
        o = s.get(OcorrenciaDia, ocorrencia_id)
        if o:
            s.delete(o)
            s.commit()


# ---------------------------------------------------------------------------
# CLASSIFICAÇÃO DE UM DIA DO ESPELHO (regras de avaliação, pronta para backend)
# ---------------------------------------------------------------------------
# Cores dos status (hex) — autocontidas para facilitar extração p/ FastAPI.
COR_COMPLETO = "#2e7d32"
COR_ABERTO = "#b8860b"
COR_FALTA = "#c62828"
COR_FERIADO = "#7b1fa2"
COR_FACULT = "#1565c0"
COR_JUSTIFICADO = "#0f766e"
COR_CINZA = "gray60"


def classificar_dia_espelho(data, batida, datas_cal, ocorr, hoje):
    """Avalia um dia do espelho mensal.

    Parâmetros:
      data: datetime.date do dia avaliado.
      batida: dict {"entrada": ts|None, "saida": ts|None} ou None.
      datas_cal: {date: (tipo, descricao)} do mês (feriados/facultativos).
      ocorr: {date: OcorrenciaDia} do mês (ocorrências lançadas).
      hoje: datetime.date de hoje (na tz do órgão).

    Retorna dict: entrada, saida, total, status, cor, observacao,
                  acao (bool: permite lançar/editar ocorrência), ocorr_id.
    Ordem (sem batida): feriado > facultativo > sábado/domingo >
                        ocorrência > não registrado > em aberto (hoje) > futuro.
    """
    tipo_cal, desc_cal = datas_cal.get(data, (None, None))
    occ = ocorr.get(data)
    res = dict(
        entrada="—", saida="—", total="—", status="—", cor=COR_CINZA,
        observacao="", acao=False, ocorr_id=(occ.id if occ else None),
    )
    tem_e = bool(batida) and batida.get("entrada")
    tem_s = bool(batida) and batida.get("saida")

    # 1) HÁ BATIDA (entrada e/ou saída) — horário real prevalece
    if tem_e or tem_s:
        res["entrada"] = tem_e.strftime("%H:%M:%S") if tem_e else "—"
        res["saida"] = tem_s.strftime("%H:%M:%S") if tem_s else "—"
        if tem_e and tem_s:
            horas = (tem_s - tem_e).total_seconds() / 3600
            res["total"] = f"{int(horas)}h{int((horas % 1) * 60):02d}"
            res["status"] = "Completo"
            res["cor"] = COR_COMPLETO
        elif tem_e:
            res["status"] = "Em aberto" if data < hoje else "Hoje (em aberto)"
            res["cor"] = COR_ABERTO
        # observação de contexto quando trabalhou em dia especial
        ctx = []
        if tipo_cal == "feriado":
            ctx.append(f"Feriado{': ' + desc_cal if desc_cal else ''}")
        elif tipo_cal == "facultativo":
            ctx.append(f"Facultativo{': ' + desc_cal if desc_cal else ''}")
        wd = data.weekday()
        if wd == 5:
            ctx.append("Sábado")
        elif wd == 6:
            ctx.append("Domingo")
        res["observacao"] = " · ".join(ctx)
        return res

    # 2) SEM BATIDA — segue a ordem de precedência
    wd = data.weekday()
    if tipo_cal == "feriado":
        res["status"] = "Feriado"
        res["observacao"] = desc_cal or ""
        res["cor"] = COR_FERIADO
        return res
    if tipo_cal == "facultativo":
        res["status"] = "Ponto facultativo"
        res["observacao"] = desc_cal or ""
        res["cor"] = COR_FACULT
        return res
    if wd == 5:
        res["status"] = "Sábado"
        res["cor"] = COR_CINZA
        return res
    if wd == 6:
        res["status"] = "Domingo"
        res["cor"] = COR_CINZA
        return res
    if occ:
        res["status"] = occ.tipo
        res["observacao"] = occ.justificativa or ""
        res["cor"] = COR_FALTA if occ.tipo == "Falta" else COR_JUSTIFICADO
        res["acao"] = True  # permite editar
        return res
    if data < hoje:
        res["status"] = "Não registrado"
        res["cor"] = COR_FALTA
        res["acao"] = True  # permite lançar
        return res
    if data == hoje:
        res["status"] = "Em aberto"
        res["cor"] = COR_CINZA
        return res
    # dia futuro
    res["status"] = "—"
    res["cor"] = "gray40"
    return res


# ---------------------------------------------------------------------------
# FOLHA DE FREQUÊNCIA (.pdf) — gerador desacoplado dos widgets do Tkinter.
# Recebe dados já consultados do banco + caminho/buffer de saída, pronto p/ FastAPI.
# ---------------------------------------------------------------------------
def _celulas_folha_dia(data, batida, datas_cal, ocorr):
    """Retorna (entrada, saida) para uma linha da folha de frequência.

    Regras (modelo oficial):
      - batida (entrada e/ou saída): horário HH:MM (— se faltar uma batida);
      - sem batida + ocorrência (Falta/Justificado/Atestado/Abono): rótulo em
        MAIÚSCULO nas duas colunas (ex.: JUSTIFICADO / JUSTIFICADO);
      - sem batida + feriado/facultativo: FERIADO / PONTO FACULTATIVO;
      - sem batida + sábado/domingo/não registrado/futuro: "" vazio.
    """
    tipo_cal, _desc = datas_cal.get(data, (None, None))
    occ_tipo, _occ_just = ocorr.get(data, (None, None))
    tem_e = bool(batida) and batida.get("entrada")
    tem_s = bool(batida) and batida.get("saida")
    if tem_e or tem_s:
        return (tem_e.strftime("%H:%M") if tem_e else "—",
                tem_s.strftime("%H:%M") if tem_s else "—")
    if occ_tipo:
        return (occ_tipo.upper(), occ_tipo.upper())
    if tipo_cal == "feriado":
        return ("FERIADO", "FERIADO")
    if tipo_cal == "facultativo":
        return ("PONTO FACULTATIVO", "PONTO FACULTATIVO")
    return ("", "")


def _construir_story_folha(orgao_nome, nome, numero_funcional, ano, mes,
                           por_dia, datas_cal, ocorr, hoje, ultima=False):
    """Constrói a lista de flowables (story) de UMA folha de frequência em PDF.

    Layout A4: margens 10mm (topo/base) e 12mm (esquerda/direita); cabeçalho
    institucional + tabela 4 colunas (soma 186mm) + rodapé, tudo centralizado.
    Se não for a última do lote, acrescenta PageBreak() ao final.
    """
    mes_nome = MESES_PT[mes].upper()
    orgao_up = (orgao_nome or "ÓRGÃO").upper()
    nome_up = (nome or "").upper()
    mat = numero_funcional or "—"
    ultimo_dia = calendar.monthrange(ano, mes)[1]

    st_titulo = ParagraphStyle(
        "titulo", fontName="Helvetica-Bold", fontSize=12,
        alignment=TA_CENTER, leading=14,
    )
    st_esq = ParagraphStyle("esq", fontName="Helvetica", fontSize=9.5,
                            alignment=TA_LEFT, leading=12)
    st_dir = ParagraphStyle("dir", fontName="Helvetica", fontSize=9.5,
                            alignment=TA_RIGHT, leading=12)
    st_esq9 = ParagraphStyle("esq9", fontName="Helvetica", fontSize=9,
                             alignment=TA_LEFT, leading=11)
    st_dir9 = ParagraphStyle("dir9", fontName="Helvetica", fontSize=9,
                             alignment=TA_RIGHT, leading=11)
    st_obs = ParagraphStyle("obs", fontName="Helvetica-Bold", fontSize=8.5,
                            alignment=TA_LEFT, leading=11)
    st_obs_txt = ParagraphStyle("obstxt", fontName="Helvetica", fontSize=8.5,
                                alignment=TA_LEFT, leading=11)
    st_obs_lin = ParagraphStyle("obslin", fontName="Helvetica", fontSize=8.5,
                                alignment=TA_LEFT, leading=15)
    st_ass = ParagraphStyle("ass", fontName="Helvetica", fontSize=9,
                            alignment=TA_LEFT, leading=12)

    story = []
    # Linha 1 — título centralizado em negrito (12pt)
    story.append(Paragraph("FOLHA DE FREQUÊNCIA", st_titulo))
    story.append(Spacer(1, 2 * mm))

    # Linhas 2 e 3 — tabela 2 colunas sem bordas (texto à esquerda/direita)
    sem_borda = TableStyle([
        ("BOX", (0, 0), (-1, -1), 0, colors.white),
        ("LEFTPADDING", (0, 0), (-1, -1), 0),
        ("RIGHTPADDING", (0, 0), (-1, -1), 0),
        ("TOPPADDING", (0, 0), (-1, -1), 0),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 0),
    ])
    cab2 = Table(
        [[Paragraph(orgao_up, st_esq),
          Paragraph(f"{mes_nome} DE {ano}", st_dir)]],
        colWidths=[93 * mm, 93 * mm],
    )
    cab2.setStyle(sem_borda)
    story.append(cab2)
    cab3 = Table(
        [[Paragraph(f"NOME: {nome_up}", st_esq9),
          Paragraph(f"MATRÍCULA / LOTAÇÃO: {mat}", st_dir9)]],
        colWidths=[93 * mm, 93 * mm],
    )
    cab3.setStyle(sem_borda)
    story.append(cab3)
    story.append(Spacer(1, 3 * mm))

    # Tabela principal (4 colunas, soma 186mm) com todos os dias do mês
    col_widths = [35 * mm, 51 * mm, 50 * mm, 50 * mm]
    dados = [["DATA", "DIA DA SEMANA", "ENTRADA", "SAÍDA"]]
    observacoes = []
    for d in range(1, ultimo_dia + 1):
        data = date(ano, mes, d)
        bat = por_dia.get(data)
        ent, sai = _celulas_folha_dia(data, bat, datas_cal, ocorr)
        # coleta observações relevantes (justificativas + feriados com descrição)
        tipo_cal, desc_cal = datas_cal.get(data, (None, None))
        occ_tipo, occ_just = ocorr.get(data, (None, None))
        rot = data.strftime("%d/%m/%Y")
        if occ_tipo and occ_just:
            observacoes.append(f"{rot}: {occ_tipo} — {occ_just}")
        elif tipo_cal == "feriado" and desc_cal:
            observacoes.append(f"{rot}: Feriado — {desc_cal}")
        elif tipo_cal == "facultativo" and desc_cal:
            observacoes.append(f"{rot}: Ponto facultativo — {desc_cal}")
        dia_sem = DIAS_SEMANA_PT[data.weekday()].lower()  # segunda-feira...
        dados.append([data.strftime("%d/%m/%Y"), dia_sem, ent, sai])

    row_heights = [6.5 * mm] + [5.4 * mm] * ultimo_dia
    tabela = Table(dados, colWidths=col_widths, rowHeights=row_heights)
    tabela.setStyle(TableStyle([
        ("GRID", (0, 0), (-1, -1), 0.5, colors.black),
        ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#E0E0E0")),
        ("FONTNAME", (0, 0), (-1, 0), "Helvetica-Bold"),
        ("FONTSIZE", (0, 0), (-1, 0), 8.5),
        ("FONTNAME", (0, 1), (-1, -1), "Helvetica"),
        ("FONTSIZE", (0, 1), (-1, -1), 8.5),
        ("ALIGN", (0, 0), (-1, -1), "CENTER"),
        ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
        ("TOPPADDING", (0, 0), (-1, -1), 0),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 0),
        ("LEFTPADDING", (0, 0), (-1, -1), 2),
        ("RIGHTPADDING", (0, 0), (-1, -1), 2),
    ]))
    story.append(tabela)

    # Rodapé
    story.append(Spacer(1, 4 * mm))
    story.append(Paragraph("OBSERVAÇÕES:", st_obs))
    if observacoes:
        story.append(Paragraph("; ".join(observacoes), st_obs_txt))
    else:
        # espaço limpo para preenchimento manual
        story.append(Paragraph("_" * 64, st_obs_lin))
        story.append(Paragraph("_" * 64, st_obs_lin))
    story.append(Spacer(1, 6 * mm))
    story.append(Paragraph(
        "Responsável pela conferência: ________________________________________",
        st_ass,
    ))

    if not ultima:
        story.append(PageBreak())
    return story


def gerar_folha_frequencia_pdf(caminho_ou_buffer, orgao_nome, ano, mes, hoje,
                               datas_cal, funcionarios):
    """Gera um PDF A4 com a(s) folha(s) de frequência.

    Parâmetros:
      caminho_ou_buffer: path str ou buffer (file-like) — reutilizável no FastAPI.
      orgao_nome: nome do órgão (cabeçalho).
      ano, mes: período da folha.
      hoje: datetime.date de hoje (na tz do órgão).
      datas_cal: {date: (tipo, descricao)} do órgão (feriados/facultativos).
      funcionarios: lista de dict {nome, numero_funcional, por_dia, ocorr},
                    ordenada por nome (lote = uma página A4 por funcionário).
    Retorna o número de folhas geradas.
    """
    if not _PDF_OK:
        raise RuntimeError(
            "reportlab não está instalado. Rode: pip install reportlab"
        )
    doc = SimpleDocTemplate(
        caminho_ou_buffer, pagesize=A4,
        topMargin=10 * mm, bottomMargin=10 * mm,
        leftMargin=12 * mm, rightMargin=12 * mm,
        title="Folha de Frequência",
    )
    story = []
    total = len(funcionarios)
    for idx, f in enumerate(funcionarios):
        story += _construir_story_folha(
            orgao_nome, f["nome"], f.get("numero_funcional"),
            ano, mes, f["por_dia"], datas_cal, f["ocorr"], hoje,
            ultima=(idx == total - 1),
        )
    doc.build(story)
    return total


# ---------------------------------------------------------------------------
# E-MAIL (assíncrono em thread para não travar a UI)
# ---------------------------------------------------------------------------
def enviar_comprovante(destinatario, nome, tipo, ts):
    if not EMAIL_ATIVO:
        print(f"[EMAIL SIMULADO] {destinatario} — {nome} — {tipo} — {ts}")
        return
    t = threading.Thread(
        target=_enviar_email_thread,
        args=(destinatario, nome, tipo, ts),
        daemon=True,
    )
    t.start()


def _enviar_email_thread(destinatario, nome, tipo, ts):
    msg = EmailMessage()
    msg["Subject"] = f"Comprovante de ponto — {tipo.upper()}"
    msg["From"] = SMTP_USER
    msg["To"] = destinatario
    msg.set_content(f"Olá {nome},\n\nRegistro de {tipo} em {ts}.\n")
    try:
        ctx = ssl.create_default_context()
        with smtplib.SMTP(SMTP_HOST, SMTP_PORT, timeout=10) as servidor:
            servidor.starttls(context=ctx)
            servidor.login(SMTP_USER, SMTP_PASS)
            servidor.send_message(msg)
    except Exception as e:
        print("Falha no e-mail:", e)


# ---------------------------------------------------------------------------
# CRUD — ÓRGÃOS / USUÁRIOS / JORNADAS (com validação)
# ---------------------------------------------------------------------------
def listar_orgaos():
    with Session() as s:
        return s.query(Orgao).order_by(Orgao.nome).all()


def criar_orgao(nome, cnpj):
    cnpj_norm = normalizar_cnpj(cnpj)
    if not validar_cnpj(cnpj_norm):
        raise ValueError("CNPJ inválido. Verifique os dígitos verificadores.")
    if not nome or not nome.strip():
        raise ValueError("Informe o nome do órgão.")
    with Session() as s:
        if s.query(Orgao).filter_by(cnpj=cnpj_norm).first():
            raise ValueError("Já existe um órgão cadastrado com este CNPJ.")
        s.add(Orgao(nome=nome.strip(), cnpj=cnpj_norm))
        s.commit()


def listar_usuarios_por_orgao(orgao_id):
    with Session() as s:
        return s.query(Usuario).filter_by(orgao_id=orgao_id).order_by(Usuario.nome).all()


def criar_usuario(orgao_id, nome, cpf, email, numero_funcional=None, nivel=2,
                  senha=None, jornada_id=None):
    cpf_norm = normalizar_cpf(cpf)
    if not validar_cpf(cpf_norm):
        raise ValueError("CPF inválido. Verifique os dígitos verificadores.")
    if not nome or not nome.strip():
        raise ValueError("Informe o nome.")
    if not email or "@" not in email:
        raise ValueError("E-mail inválido.")
    with Session() as s:
        existente = s.query(Usuario).filter_by(cpf=cpf_norm).first()
        if existente:
            raise ValueError("Já existe um usuário com este CPF.")
        s.add(Usuario(
            orgao_id=orgao_id, nome=nome.strip(), cpf=cpf_norm,
            email=email.strip(), numero_funcional=(numero_funcional or None),
            nivel=nivel, senha=hash_senha(senha) if senha else None,
            bate_ponto=True, jornada_id=jornada_id,
        ))
        s.commit()


def atualizar_usuario(usuario_id, **campos):
    with Session() as s:
        u = s.get(Usuario, usuario_id)
        if not u:
            raise ValueError("Usuário não encontrado.")
        if "cpf" in campos and campos["cpf"] is not None:
            cpf_norm = normalizar_cpf(campos["cpf"])
            if not validar_cpf(cpf_norm):
                raise ValueError("CPF inválido.")
            outro = s.query(Usuario).filter_by(cpf=cpf_norm).first()
            if outro and outro.id != usuario_id:
                raise ValueError("Já existe outro usuário com este CPF.")
            campos["cpf"] = cpf_norm
        if "email" in campos and campos["email"] and "@" not in campos["email"]:
            raise ValueError("E-mail inválido.")
        # Senha: só re-hash se vier preenchida
        if "senha" in campos:
            if campos["senha"]:
                campos["senha"] = hash_senha(campos["senha"])
            else:
                campos.pop("senha")  # não apaga a senha existente se vier vazia
        for k, v in campos.items():
            setattr(u, k, v)
        s.commit()


def desativar_usuario(usuario_id):
    with Session() as s:
        u = s.get(Usuario, usuario_id)
        u.ativo = False
        s.commit()


def _normalizar_cabecalho(s):
    """Minúsculas, sem acentos, sem espaços extras — para comparar colunas."""
    s = (s or "").strip().lower()
    s = unicodedata.normalize("NFKD", s)
    return "".join(c for c in s if not unicodedata.combining(c))


def _cel_str(cel):
    """Converte célula (xlsx/csv) em string limpa (trata números como CPF)."""
    if cel is None:
        return ""
    if isinstance(cel, float):
        return str(int(cel)) if cel.is_integer() else str(cel)
    if isinstance(cel, int):
        return str(cel)
    return str(cel).strip()


def _parse_nivel(val):
    """0/1/2 ou Gestor/RH/Funcionario → int. Padrão 2."""
    v = _normalizar_cabecalho(val)
    if v in ("0", "gestor"):
        return 0
    if v in ("1", "rh"):
        return 1
    if v in ("2", "funcionario", ""):
        return 2
    return 2


def _ler_csv(caminho):
    """Lê CSV detectando separador (; ou ,) e encoding (utf-8-sig/latin-1)."""
    for enc in ("utf-8-sig", "latin-1"):
        try:
            with open(caminho, "r", encoding=enc, newline="") as f:
                amostra = f.read(4096)
                f.seek(0)
                delim = ";" if amostra.count(";") >= amostra.count(",") else ","
                return [list(row) for row in csv.reader(f, delimiter=delim)]
        except UnicodeDecodeError:
            continue
    with open(caminho, "r", encoding="latin-1", newline="") as f:
        return [list(row) for row in csv.reader(f, delimiter=";")]


def _ler_xlsx(caminho):
    """Lê a primeira planilha de um .xlsx (lista de listas)."""
    wb = load_workbook(caminho, read_only=True, data_only=True)
    ws = wb.active
    linhas = [list(row) for row in ws.iter_rows(values_only=True)]
    wb.close()
    return linhas


def importar_funcionarios_planilha(orgao_id, caminho_arquivo, nivel_logado):
    """Importa funcionários de .xlsx ou .csv. Desacoplado da UI (FastAPI-ready).

    Colunas (case/acento-insensitive):
      obrigatórias: nome, cpf, email
      opcionais: numero_funcional (ou matricula), jornada (nome), nivel, senha
    Não aborta o lote por linha ruim: insere válidos e retorna resumo.
    Retorna {"importados": int, "erros": ["Linha X: motivo", ...]}.
    """
    ext = os.path.splitext(caminho_arquivo)[1].lower()
    if ext == ".csv":
        linhas = _ler_csv(caminho_arquivo)
    elif ext == ".xlsx":
        if not _OPENPYXL_OK:
            raise RuntimeError(
                "openpyxl não está instalado. Rode: pip install openpyxl"
            )
        linhas = _ler_xlsx(caminho_arquivo)
    else:
        raise ValueError("Formato não suportado. Use .xlsx ou .csv.")

    if not linhas:
        return {"importados": 0, "erros": ["Arquivo vazio."]}

    # Mapeia colunas: chave canônica -> índice
    mapa = {}
    aliases = {
        "nome": ("nome",), "cpf": ("cpf",), "email": ("email", "e-mail"),
        "numero_funcional": ("numero_funcional", "matricula"),
        "jornada": ("jornada",), "nivel": ("nivel",), "senha": ("senha",),
    }
    for i, h in enumerate(_normalizar_cabecalho(c) for c in linhas[0]):
        for chave, alts in aliases.items():
            if h in alts:
                mapa.setdefault(chave, i)
                break

    faltam = [c for c in ("nome", "cpf", "email") if c not in mapa]
    if faltam:
        return {"importados": 0,
                "erros": [f"Colunas obrigatórias ausentes: {', '.join(faltam)}."]}

    jornadas_map = {
        _normalizar_cabecalho(j.nome): j.id for j in listar_jornadas(orgao_id)
    }
    permitidos = niveis_permitidos(nivel_logado)
    erros = []
    importados = 0
    cpfs_vistos = {}  # cpf -> nº da linha (duplicata interna)

    with Session() as s:
        for idx, linha in enumerate(linhas[1:], start=2):  # linha 1 = cabeçalho
            if all(_cel_str(c) == "" for c in linha):
                continue  # ignora linha totalmente em branco
            try:
                def val(chave):
                    i = mapa.get(chave)
                    return _cel_str(linha[i]) if i is not None and i < len(linha) else ""

                nome = val("nome")
                cpf = normalizar_cpf(val("cpf"))
                email = val("email")
                if not nome:
                    raise ValueError("nome vazio")
                if not validar_cpf(cpf):
                    raise ValueError(f"CPF inválido")
                if not email or "@" not in email:
                    raise ValueError("e-mail inválido")
                if cpf in cpfs_vistos:
                    raise ValueError(
                        f"CPF duplicado na planilha (linha {cpfs_vistos[cpf]})"
                    )
                if s.query(Usuario).filter_by(cpf=cpf).first():
                    raise ValueError("CPF já cadastrado no sistema")
                nivel = _parse_nivel(val("nivel"))
                if nivel not in permitidos:
                    raise ValueError(
                        f"nível {nivel} não permitido ao seu usuário"
                    )
                jornada_id = None
                nome_j = val("jornada")
                if nome_j:
                    jornada_id = jornadas_map.get(_normalizar_cabecalho(nome_j))
                senha = val("senha")
                s.add(Usuario(
                    orgao_id=orgao_id, nome=nome, cpf=cpf, email=email,
                    numero_funcional=(val("numero_funcional") or None),
                    nivel=nivel, senha=hash_senha(senha) if senha else None,
                    bate_ponto=True, jornada_id=jornada_id,
                ))
                cpfs_vistos[cpf] = idx
                importados += 1
            except Exception as e:
                erros.append(f"Linha {idx}: {e}")
        s.commit()
    return {"importados": importados, "erros": erros}


def gerar_modelo_planilha_funcionarios(caminho_arquivo):
    """Gera um arquivo modelo (.xlsx ou .csv) com cabeçalho e linha de exemplo."""
    cabecalho = ["nome", "cpf", "email", "numero_funcional",
                 "jornada", "nivel", "senha"]
    exemplo = ["Maria da Silva", "12345678901", "maria@orgao.to.gov.br",
               "12345", "08h-12h", "Funcionario", ""]
    ext = os.path.splitext(caminho_arquivo)[1].lower()
    if ext == ".csv":
        with open(caminho_arquivo, "w", encoding="utf-8-sig", newline="") as f:
            w = csv.writer(f, delimiter=";")
            w.writerow(cabecalho)
            w.writerow(exemplo)
        return
    if not _OPENPYXL_OK:
        raise RuntimeError("openpyxl não está instalado. Rode: pip install openpyxl")
    wb = Workbook()
    ws = wb.active
    ws.title = "Funcionários"
    ws.append(cabecalho)
    ws.append(exemplo)
    for i in range(1, len(cabecalho) + 1):
        ws.column_dimensions[chr(64 + i)].width = 22
    wb.save(caminho_arquivo)


def criar_jornada(orgao_id, nome, entrada, saida):
    with Session() as s:
        s.add(Jornada(orgao_id=orgao_id, nome=nome, entrada=entrada, saida=saida))
        s.commit()


def listar_jornadas(orgao_id):
    with Session() as s:
        return s.query(Jornada).filter_by(orgao_id=orgao_id).order_by(Jornada.nome).all()


def atualizar_jornada(jornada_id, nome, entrada, saida):
    with Session() as s:
        j = s.get(Jornada, jornada_id)
        if not j:
            raise ValueError("Jornada não encontrada.")
        j.nome = nome
        j.entrada = entrada
        j.saida = saida
        s.commit()


def contar_usuarios_jornada(jornada_id):
    with Session() as s:
        return s.query(Usuario).filter_by(jornada_id=jornada_id).count()


def excluir_jornada(jornada_id):
    with Session() as s:
        j = s.get(Jornada, jornada_id)
        if not j:
            raise ValueError("Jornada não encontrada.")
        # Desvincula usuários que usam esta jornada antes de excluir (evita FK órfã).
        s.query(Usuario).filter_by(jornada_id=jornada_id).update(
            {Usuario.jornada_id: None}
        )
        s.delete(j)
        s.commit()


# ---------------------------------------------------------------------------
# MODAL GENÉRICO
# ---------------------------------------------------------------------------
class Modal(ctk.CTkToplevel):
    def __init__(self, master, titulo, largura=520, altura=720):
        super().__init__(master)
        self.title(titulo)
        self.resizable(False, True)
        self.transient(master)
        self.grab_set()
        self.bind("<Escape>", lambda e: self.destroy())

        self.update_idletasks()
        sh = self.winfo_screenheight()
        altura = min(altura, sh - 60)  # nunca maior que a tela (botão Salvar visível)
        x = (self.winfo_screenwidth() - largura) // 2
        y = max(20, (sh - altura) // 2)
        self.geometry(f"{largura}x{altura}+{x}+{y}")

        self.frame = ctk.CTkScrollableFrame(self)
        self.frame.pack(fill="both", expand=True, padx=10, pady=10)

        ctk.CTkLabel(
            self.frame, text=titulo,
            font=ctk.CTkFont(size=22, weight="bold"),
        ).pack(pady=(0, 12))


# ---------------------------------------------------------------------------
# APLICAÇÃO
# ---------------------------------------------------------------------------
ctk.set_appearance_mode("dark")
ctk.set_default_color_theme("blue")


class App(ctk.CTk):
    def __init__(self):
        super().__init__()
        self.title("Sistema de Ponto — Órgãos do Tocantins")
        self.geometry("1280x720")
        self.minsize(1024, 600)

        # Estado de câmera
        self.cap = None
        self.camera_running = False
        self.qr_detectado = False
        self.cpf_detectado = None
        self.countdown_restante = 5
        self.countdown_after_id = None
        self._frame_image = None  # mantém referência do frame p/ não sumir (GC)

        # Estado de sessão
        self.usuario_logado = None
        self.tz = None
        self.orgao_id_atual = None

        # Estado de paginação de funcionários
        self.funcionarios_todos = []
        self.pagina_func = 0
        self.busca_func = ""
        self.FUNC_POR_PAGINA = 8

        self.container = ctk.CTkFrame(self, fg_color="transparent")
        self.container.pack(fill="both", expand=True)

        self.protocol("WM_DELETE_WINDOW", self.on_closing)

        # Primeira tela: seleção de fuso horário
        self.tela_selecionar_tz()

    # ------------------------------------------------------------------
    # UTILIDADES DE UI
    # ------------------------------------------------------------------
    def limpar(self):
        for w in self.container.winfo_children():
            w.destroy()

    def parar_camera(self):
        self.camera_running = False
        if self.countdown_after_id:
            try:
                self.after_cancel(self.countdown_after_id)
            except Exception:
                pass
            self.countdown_after_id = None
        if self.cap is not None:
            try:
                self.cap.release()
            except Exception:
                pass
            self.cap = None
        self.qr_detectado = False
        self.cpf_detectado = None

    def on_closing(self):
        self.parar_camera()
        self.destroy()

    def _beep(self):
        try:
            self.bell()
        except Exception:
            pass

    def _bind_hover(self, widget, base="#2b2b2b", hover="#33373d"):
        widget.configure(fg_color=base)
        widget.bind("<Enter>", lambda e: widget.configure(fg_color=hover))
        widget.bind("<Leave>", lambda e: widget.configure(fg_color=base))

    def _header_logado(self, titulo):
        """Header com título à esquerda e usuário logado + Sair à direita."""
        header = ctk.CTkFrame(self.container, fg_color="transparent")
        header.pack(fill="x", padx=30, pady=(20, 10))
        ctk.CTkLabel(
            header, text=titulo,
            font=ctk.CTkFont(size=28, weight="bold"),
        ).pack(side="left")

        direita = ctk.CTkFrame(header, fg_color="transparent")
        direita.pack(side="right")
        if self.usuario_logado:
            inicial = (self.usuario_logado.nome or "?")[0].upper()
            avatar = ctk.CTkLabel(
                direita, text=inicial, width=38, height=38,
                fg_color="#3b8ed0", corner_radius=19, text_color="white",
                font=ctk.CTkFont(size=16, weight="bold"),
            )
            avatar.pack(side="left", padx=(0, 8))

            info = ctk.CTkFrame(direita, fg_color="transparent")
            info.pack(side="left", padx=(0, 10))
            ctk.CTkLabel(
                info, text=self.usuario_logado.nome,
                font=ctk.CTkFont(size=13, weight="bold"),
            ).pack(anchor="e")
            ctk.CTkLabel(
                info, text=NIVEL_LABELS.get(self.usuario_logado.nivel, ""),
                font=ctk.CTkFont(size=11), text_color="gray60",
            ).pack(anchor="e")

            ctk.CTkButton(
                direita, text="⎋ Sair", width=80, height=34,
                fg_color="#a13030", hover_color="#c04040",
                command=self.fazer_logout,
            ).pack(side="left")
        return header

    def fazer_logout(self):
        self.usuario_logado = None
        self.tela_quiosque()

    # ==================================================================
    # SELEÇÃO DE FUSO HORÁRIO (abertura)
    # ==================================================================
    def tela_selecionar_tz(self):
        self.parar_camera()
        self.limpar()
        self.container.grid_columnconfigure(0, weight=1)
        self.container.grid_rowconfigure((0, 1, 2, 3, 4), weight=1)

        ctk.CTkLabel(
            self.container, text="🌍",
            font=ctk.CTkFont(size=48),
        ).grid(row=0, column=0, pady=(20, 4))
        ctk.CTkLabel(
            self.container, text="Sistema de Ponto",
            font=ctk.CTkFont(size=30, weight="bold"),
        ).grid(row=1, column=0, pady=(0, 4))
        ctk.CTkLabel(
            self.container, text="Selecione o fuso horário",
            font=ctk.CTkFont(size=16), text_color="gray70",
        ).grid(row=2, column=0, pady=(0, 12))

        nomes = [nome for _, nome in ZONAS_BR]
        self.combo_tz = ctk.CTkComboBox(
            self.container, values=nomes, width=460, height=40, justify="center",
        )
        # Pré-seleciona o padrão (Tocantins)
        padrao_nome = next((n for z, n in ZONAS_BR if z == TZ_PADRAO), ZONAS_BR[0][1])
        self.combo_tz.set(padrao_nome)
        self.combo_tz.grid(row=3, column=0, pady=(0, 12))

        ctk.CTkButton(
            self.container, text="Continuar →", width=240, height=44,
            font=ctk.CTkFont(size=16, weight="bold"),
            command=self.confirmar_tz,
        ).grid(row=4, column=0)
        self.combo_tz.bind("<Return>", lambda e: self.confirmar_tz())

    def confirmar_tz(self):
        nome = self.combo_tz.get()
        zona = next((z for z, n in ZONAS_BR if n == nome), TZ_PADRAO)
        try:
            self.tz = ZoneInfo(zona)
        except Exception:
            self.tz = ZoneInfo(TZ_PADRAO)
        self.tela_quiosque()

    # ==================================================================
    # QUIOSQUE
    # ==================================================================
    def tela_quiosque(self):
        self.parar_camera()
        self.limpar()
        self.container.grid_columnconfigure(0, weight=1)
        self.container.grid_rowconfigure((0, 1, 2, 3, 4), weight=1)

        # Botão de login (canto sup. direito)
        ctk.CTkButton(
            self.container, text="🔑", width=44, height=44,
            font=ctk.CTkFont(size=22), corner_radius=22,
            command=self.tela_login,
        ).grid(row=0, column=0, sticky="ne", padx=20, pady=10)

        self.lbl_relogio = ctk.CTkLabel(
            self.container, text="--:--:--",
            font=ctk.CTkFont(size=64, weight="bold"),
        )
        self.lbl_relogio.grid(row=0, column=0, pady=(30, 0))

        self.lbl_data = ctk.CTkLabel(
            self.container, text="", font=ctk.CTkFont(size=16),
            text_color="gray70",
        )
        self.lbl_data.grid(row=1, column=0, pady=(0, 10))

        self.video_label = ctk.CTkLabel(self.container, text="", width=640, height=480)
        self.video_label.grid(row=2, column=0, pady=10)
        self.video_label.grid_remove()

        self.lbl_status = ctk.CTkLabel(
            self.container, text="Aponte o QR code para registrar o ponto",
            font=ctk.CTkFont(size=20),
        )
        self.lbl_status.grid(row=3, column=0, pady=10)

        self.atualizar_relogio()
        self.iniciar_camera()

    def atualizar_relogio(self):
        if not self.winfo_exists():
            return
        agora = datetime.now(self.tz)
        try:
            self.lbl_relogio.configure(text=agora.strftime("%H:%M:%S"))
            self.lbl_data.configure(
                text=f"{DIAS_SEMANA_PT[agora.weekday()]}, "
                     f"{agora.day} de {MESES_PT[agora.month]} de {agora.year}"
            )
        except Exception:
            return
        self.after(1000, self.atualizar_relogio)

    def iniciar_camera(self):
        if self.camera_running:
            return
        self.cap = cv2.VideoCapture(0)
        if not self.cap.isOpened():
            self.lbl_status.configure(text="Câmera não acessível — verifique /dev/video0")
            self.cap = None
            return
        self.camera_running = True
        self.atualizar_frame()

    def atualizar_frame(self):
        if not self.camera_running or self.cap is None:
            return
        ret, frame = self.cap.read()
        if not ret:
            self.after(100, self.atualizar_frame)
            return

        gray = cv2.cvtColor(frame, cv2.COLOR_BGR2GRAY)
        resultados = decode(gray)
        qr_visivel_agora = bool(resultados)
        cpf_atual = resultados[0].data.decode("utf-8").strip() if resultados else None

        if not self.qr_detectado and qr_visivel_agora:
            # QR recém-detectado — dispara beep e inicia countdown
            self.qr_detectado = True
            self.cpf_detectado = cpf_atual
            self.countdown_restante = 5
            self.video_label.grid()
            self.lbl_status.configure(text="QR detectado — mantenha na frente da câmera")
            self._beep()
            self.atualizar_countdown()

        elif self.qr_detectado and qr_visivel_agora:
            self.cpf_detectado = cpf_atual

        elif self.qr_detectado and not qr_visivel_agora:
            # QR saiu do enquadramento — cancela tudo
            self.qr_detectado = False
            self.cpf_detectado = None
            self.countdown_restante = 5
            if self.countdown_after_id:
                try:
                    self.after_cancel(self.countdown_after_id)
                except Exception:
                    pass
                self.countdown_after_id = None
            self.video_label.grid_remove()
            self.lbl_status.configure(text="QR removido — aponte novamente para registrar")

        if self.qr_detectado and self.camera_running:
            self._mostrar_frame(frame, resultados)
        elif not self.qr_detectado:
            self.video_label.grid_remove()

        self.after(30, self.atualizar_frame)

    def _mostrar_frame(self, frame, resultados):
        frame_rgb = cv2.cvtColor(frame, cv2.COLOR_BGR2RGB)
        pil_image = Image.fromarray(frame_rgb)
        draw = ImageDraw.Draw(pil_image)

        for r in resultados:
            pts = r.polygon
            if pts and len(pts) >= 4:
                x0 = min(p.x for p in pts)
                y0 = min(p.y for p in pts)
                x1 = max(p.x for p in pts)
                y1 = max(p.y for p in pts)
                for i in range(3):
                    draw.rectangle([x0 - i, y0 - i, x1 + i, y1 + i], outline=(0, 255, 0))

        if self.qr_detectado:
            texto = str(self.countdown_restante)
            try:
                font = ImageFont.truetype(
                    "/usr/share/fonts/dejavu/DejaVuSans-Bold.ttf", 120
                )
            except Exception:
                font = ImageFont.load_default()
            try:
                bbox = draw.textbbox((0, 0), texto, font=font)
                tw, th = bbox[2] - bbox[0], bbox[3] - bbox[1]
            except Exception:
                tw, th = 80, 120
            x = (pil_image.width - tw) // 2
            y = pil_image.height - th - 40
            draw.text((x + 2, y + 2), texto, font=font, fill=(0, 0, 0))
            draw.text((x, y), texto, font=font, fill=(255, 255, 255))

        ctk_image = ctk.CTkImage(light_image=pil_image, size=(640, 480))
        self._frame_image = ctk_image  # mantém referência (evita GC)
        self.video_label.configure(image=ctk_image)

    def atualizar_countdown(self):
        if not self.qr_detectado:
            return
        if self.countdown_restante > 0:
            self.lbl_status.configure(
                text=f"Registrando em {self.countdown_restante}s — mantenha o QR na frente"
            )
            self.countdown_restante -= 1
            self.countdown_after_id = self.after(1000, self.atualizar_countdown)
        else:
            self.finalizar_registro()

    def finalizar_registro(self):
        if not self.qr_detectado or not self.cpf_detectado:
            return
        cpf = self.cpf_detectado
        self.qr_detectado = False
        self.cpf_detectado = None
        self.video_label.grid_remove()
        self.registrar_quiosque(cpf)

    def registrar_quiosque(self, cpf):
        try:
            usuario = buscar_usuario_por_cpf(cpf, apenas_bate_ponto=True)
            if not usuario:
                self._beep()
                messagebox.showerror(
                    "Erro", f"CPF {formatar_cpf(cpf)} não encontrado, inativo ou não bate ponto."
                )
                if self.winfo_exists():
                    self.tela_quiosque()
                return

            hoje = datetime.now(self.tz).date()
            tipo = proximo_tipo(usuario.id, hoje)
            if tipo is None:
                messagebox.showinfo(
                    "Limite atingido",
                    f"{usuario.nome} já registrou os 2 pontos de hoje.",
                )
                if self.winfo_exists():
                    self.tela_quiosque()
                return

            reg = registrar_ponto(usuario.id, tipo, "quiosque", self.tz)
            enviar_comprovante(usuario.email, usuario.nome, tipo, reg.timestamp)
            self._beep()
            self.mostrar_comprovante(usuario.nome, tipo, reg.timestamp)
        except Exception as e:
            # Nunca deixa traceback cru aparecer para o usuário do quiosque
            messagebox.showerror(
                "Erro ao registrar",
                f"Não foi possível registrar o ponto.\nDetalhe: {e}",
            )
            if self.winfo_exists():
                self.tela_quiosque()

    def mostrar_comprovante(self, nome, tipo, ts):
        self.parar_camera()
        self.limpar()
        self.container.grid_rowconfigure((0, 1, 2), weight=1)
        cor = "#2e7d32" if tipo == "entrada" else "#1565c0"
        simbolo = "▼ Entrada" if tipo == "entrada" else "▲ Saída"
        ctk.CTkLabel(
            self.container, text="✔ REGISTRO EFETUADO",
            font=ctk.CTkFont(size=32, weight="bold"), text_color="green",
        ).grid(row=0, column=0, pady=20)
        ctk.CTkLabel(
            self.container, text=simbolo,
            font=ctk.CTkFont(size=22, weight="bold"), text_color=cor,
        ).grid(row=1, column=0, pady=(0, 4))
        ctk.CTkLabel(
            self.container, text=f"{nome}\n{ts.strftime('%d/%m/%Y %H:%M:%S')}",
            font=ctk.CTkFont(size=22), justify="center",
        ).grid(row=2, column=0, pady=20)
        ctk.CTkButton(
            self.container, text="Voltar", width=200,
            command=self.tela_quiosque,
        ).grid(row=3, column=0, pady=20)
        self.after(5000, self.tela_quiosque)

    # ==================================================================
    # LOGIN
    # ==================================================================
    def tela_login(self):
        self.parar_camera()
        self.limpar()
        self.container.grid_columnconfigure(0, weight=1)
        self.container.grid_rowconfigure((0, 1, 2, 3, 4, 5), weight=1)

        ctk.CTkLabel(
            self.container, text="Área Logada",
            font=ctk.CTkFont(size=30, weight="bold"),
        ).grid(row=0, column=0, pady=20)

        self.entry_login_cpf = ctk.CTkEntry(
            self.container, placeholder_text="CPF",
            width=380, height=45, justify="center",
        )
        self.entry_login_cpf.grid(row=1, column=0, pady=10)

        self.entry_login_senha = ctk.CTkEntry(
            self.container, placeholder_text="Senha",
            width=380, height=45, justify="center", show="*",
        )
        self.entry_login_senha.grid(row=2, column=0, pady=10)

        self.entry_login_cpf.bind("<Return>", lambda e: self.fazer_login())
        self.entry_login_senha.bind("<Return>", lambda e: self.fazer_login())

        ctk.CTkButton(
            self.container, text="Entrar", width=380, height=45,
            font=ctk.CTkFont(size=15, weight="bold"),
            command=self.fazer_login,
        ).grid(row=3, column=0, pady=10)

        ctk.CTkButton(
            self.container, text="Voltar", width=200, height=38,
            fg_color="transparent", border_width=1,
            command=self.tela_quiosque,
        ).grid(row=4, column=0, pady=10)

        self.entry_login_cpf.focus_set()

    def fazer_login(self):
        cpf = normalizar_cpf(self.entry_login_cpf.get())
        senha = self.entry_login_senha.get()
        if not cpf or not senha:
            messagebox.showwarning("Atenção", "Informe CPF e senha.")
            return
        usuario = autenticar(cpf, senha)
        if not usuario:
            messagebox.showerror("Erro", "CPF ou senha inválidos.")
            return
        self.usuario_logado = usuario
        if usuario.nivel == 0:
            self.tela_nivel0()
        elif usuario.nivel == 1:
            self.tela_nivel1(usuario.orgao_id)
        else:
            messagebox.showinfo("Info", "Funcionários (nível 2) não têm acesso à área logada.")

    # ==================================================================
    # NÍVEL 0 — GESTOR
    # ==================================================================
    def tela_nivel0(self):
        self.parar_camera()
        self.limpar()

        self._header_logado("Órgãos")

        self.cards_frame = ctk.CTkScrollableFrame(self.container, fg_color="transparent")
        self.cards_frame.pack(fill="both", expand=True, padx=30, pady=10)
        self.cards_frame.grid_columnconfigure((0, 1, 2), weight=1)

        # Botão "+ Novo órgão" no canto inferior direito
        ctk.CTkButton(
            self.container, text="+ Novo órgão", width=160, height=40,
            font=ctk.CTkFont(size=14, weight="bold"),
            command=self.cadastrar_orgao_modal,
        ).pack(pady=(0, 16))

        self.carregar_cards_orgaos()

    def carregar_cards_orgaos(self):
        for w in self.cards_frame.winfo_children():
            w.destroy()
        orgaos = listar_orgaos()
        if not orgaos:
            ctk.CTkLabel(
                self.cards_frame, text="Nenhum órgão cadastrado ainda.",
                font=ctk.CTkFont(size=16), text_color="gray60",
            ).grid(row=0, column=0, columnspan=3, pady=40)
            return
        for idx, o in enumerate(orgaos):
            linha, col = divmod(idx, 3)
            card = ctk.CTkFrame(
                self.cards_frame, corner_radius=12, border_width=1,
                border_color="#3b8ed0", height=150,
            )
            card.grid(row=linha, column=col, padx=12, pady=12, sticky="nsew")
            card.grid_propagate(False)
            self._bind_hover(card, base="#2b2b2b", hover="#33373d")

            ctk.CTkLabel(
                card, text=o.nome,
                font=ctk.CTkFont(size=18, weight="bold"),
                anchor="w", justify="left",
            ).pack(fill="x", padx=16, pady=(16, 4))
            ctk.CTkLabel(
                card, text=f"CNPJ: {formatar_cnpj(o.cnpj)}",
                font=ctk.CTkFont(size=13), text_color="gray60", anchor="w",
            ).pack(fill="x", padx=16)
            ctk.CTkButton(
                card, text="Gerenciar RH", height=34,
                command=lambda oid=o.id: self.tela_nivel1(oid),
            ).pack(padx=16, pady=12, fill="x", side="bottom")

    def cadastrar_orgao_modal(self):
        modal = Modal(self, "Novo órgão", largura=460, altura=360)
        ctk.CTkLabel(modal.frame, text="Nome do órgão").pack(anchor="w", pady=(0, 4))
        entry_nome = ctk.CTkEntry(modal.frame, width=380, height=38)
        entry_nome.pack(pady=(0, 8))
        ctk.CTkLabel(modal.frame, text="CNPJ").pack(anchor="w", pady=(0, 4))
        entry_cnpj = ctk.CTkEntry(modal.frame, width=380, height=38,
                                  placeholder_text="00.000.000/0000-00")
        entry_cnpj.pack(pady=(0, 12))

        def salvar():
            nome = entry_nome.get().strip()
            cnpj = entry_cnpj.get().strip()
            if not nome or not cnpj:
                messagebox.showwarning("Atenção", "Preencha nome e CNPJ.", parent=modal)
                return
            try:
                criar_orgao(nome, cnpj)
                modal.destroy()
                self.carregar_cards_orgaos()
            except Exception as e:
                messagebox.showerror("Erro", str(e), parent=modal)

        ctk.CTkButton(
            modal.frame, text="Salvar", width=180, height=40,
            command=salvar,
        ).pack()

    # ==================================================================
    # NÍVEL 1 — RH
    # ==================================================================
    def tela_nivel1(self, orgao_id):
        self.parar_camera()
        self.limpar()
        self.orgao_id_atual = orgao_id

        self.container.grid_columnconfigure(1, weight=1)
        self.container.grid_rowconfigure(0, weight=1)

        # ---- Sidebar ----
        menu = ctk.CTkFrame(self.container, width=240, corner_radius=0, fg_color="#1a1a1a")
        menu.grid(row=0, column=0, sticky="nsew")
        menu.grid_propagate(False)

        ctk.CTkLabel(
            menu, text="RH", font=ctk.CTkFont(size=24, weight="bold"),
        ).pack(pady=(24, 4), padx=20, anchor="w")

        with Session() as s:
            org = s.get(Orgao, orgao_id)
        ctk.CTkLabel(
            menu, text=org.nome if org else "",
            font=ctk.CTkFont(size=12), text_color="gray60",
            wraplength=200, justify="left",
        ).pack(padx=20, anchor="w", pady=(0, 24))

        ctk.CTkButton(
            menu, text="Funcionários", anchor="w", height=40,
            fg_color="#2a2a2a", hover_color="#3b8ed0",
            command=self.mostrar_funcionarios,
        ).pack(fill="x", padx=12, pady=4)
        ctk.CTkButton(
            menu, text="Jornadas", anchor="w", height=40,
            fg_color="#2a2a2a", hover_color="#3b8ed0",
            command=self.mostrar_jornadas,
        ).pack(fill="x", padx=12, pady=4)
        ctk.CTkButton(
            menu, text="Calendário", anchor="w", height=40,
            fg_color="#2a2a2a", hover_color="#3b8ed0",
            command=self.mostrar_calendario,
        ).pack(fill="x", padx=12, pady=4)

        # Bloco inferior: usuário logado + Sair + Voltar
        rodape = ctk.CTkFrame(menu, fg_color="transparent")
        rodape.pack(side="bottom", fill="x", padx=12, pady=12)
        if self.usuario_logado:
            inicial = (self.usuario_logado.nome or "?")[0].upper()
            avatar = ctk.CTkLabel(
                rodape, text=inicial, width=32, height=32,
                fg_color="#3b8ed0", corner_radius=16, text_color="white",
                font=ctk.CTkFont(size=13, weight="bold"),
            )
            avatar.pack(side="left", padx=(0, 8))
            box = ctk.CTkFrame(rodape, fg_color="transparent")
            box.pack(side="left", fill="x")
            ctk.CTkLabel(
                box, text=self.usuario_logado.nome,
                font=ctk.CTkFont(size=12, weight="bold"), anchor="w",
            ).pack(fill="x")
            ctk.CTkLabel(
                box, text=NIVEL_LABELS.get(self.usuario_logado.nivel, ""),
                font=ctk.CTkFont(size=10), text_color="gray60", anchor="w",
            ).pack(fill="x")
        ctk.CTkButton(
            rodape, text="⎋ Sair", height=30, fg_color="#a13030", hover_color="#c04040",
            command=self.fazer_logout,
        ).pack(fill="x", pady=(8, 4))
        # Voltar: só o gestor volta para a lista de órgãos.
        # RH só gerencia o próprio órgão (usa Sair para deixar a área logada).
        if self.usuario_logado and self.usuario_logado.nivel == 0:
            ctk.CTkButton(
                menu, text="← Voltar", anchor="w", height=36,
                fg_color="transparent", hover_color="#444",
                command=self.tela_nivel0,
            ).pack(side="bottom", fill="x", padx=12, pady=(0, 4))

        # ---- Conteúdo ----
        self.conteudo = ctk.CTkFrame(self.container, fg_color="transparent")
        self.conteudo.grid(row=0, column=1, sticky="nsew", padx=20, pady=20)

        self.mostrar_funcionarios()

    def _combo_jornadas(self, parent, jornada_id_atual=None):
        jornadas = listar_jornadas(self.orgao_id_atual)
        opcoes = ["Nenhuma"] + [j.nome for j in jornadas]
        mapa = {j.nome: j.id for j in jornadas}
        combo = ctk.CTkComboBox(parent, values=opcoes, width=440, height=36)
        if jornada_id_atual:
            for j in jornadas:
                if j.id == jornada_id_atual:
                    combo.set(j.nome)
                    break
            else:
                combo.set("Nenhuma")
        else:
            combo.set("Nenhuma")
        return combo, mapa

    def _combo_nivel(self, parent, permitidos, nivel_atual=None):
        opcoes = [NIVEL_LABELS[n] for n in sorted(permitidos)]
        combo = ctk.CTkComboBox(parent, values=opcoes, width=440, height=36)
        if nivel_atual is not None and nivel_atual in permitidos:
            combo.set(NIVEL_LABELS[nivel_atual])
        else:
            combo.set(opcoes[-1])  # maior nível permitido (default: Funcionário)
        return combo

    # ---------- funcionários (com busca + paginação) ----------
    def mostrar_funcionarios(self):
        if not hasattr(self, "conteudo") or not self.conteudo.winfo_exists():
            return
        for w in self.conteudo.winfo_children():
            w.destroy()

        # Header
        header = ctk.CTkFrame(self.conteudo, fg_color="transparent")
        header.pack(fill="x", pady=(0, 12))
        ctk.CTkLabel(
            header, text="Funcionários",
            font=ctk.CTkFont(size=24, weight="bold"),
        ).pack(side="left")
        ctk.CTkButton(
            header, text="+ Novo", width=100, height=36,
            command=self.cadastrar_funcionario_modal,
        ).pack(side="right")
        ctk.CTkButton(
            header, text="Exportar folhas (PDF)", width=170, height=36,
            fg_color="#2e7d32", hover_color="#388e3c",
            command=self.modal_exportar_folhas_mes,
        ).pack(side="right", padx=(0, 8))
        ctk.CTkButton(
            header, text="Importar planilha", width=160, height=36,
            fg_color="#0d47a1", hover_color="#1565c0",
            command=self.modal_importar_planilha,
        ).pack(side="right", padx=(0, 8))

        # Busca
        busca_frame = ctk.CTkFrame(self.conteudo, fg_color="transparent")
        busca_frame.pack(fill="x", pady=(0, 8))
        self.entry_busca_func = ctk.CTkEntry(
            busca_frame, placeholder_text="🔎 Buscar por nome ou CPF...",
            height=36,
        )
        self.entry_busca_func.pack(fill="x")
        self.entry_busca_func.bind("<KeyRelease>", self._on_busca_func)

        # Carrega lista completa
        self.funcionarios_todos = listar_usuarios_por_orgao(self.orgao_id_atual)
        self.pagina_func = 0
        self.busca_func = ""

        # Container de linhas
        self.lista_func = ctk.CTkScrollableFrame(self.conteudo, fg_color="transparent")
        self.lista_func.pack(fill="both", expand=True)

        # Rodapé de paginação
        self.pag_foot = ctk.CTkFrame(self.conteudo, fg_color="transparent")
        self.pag_foot.pack(fill="x", pady=(8, 0))

        self._render_pagina_func()

    def _on_busca_func(self, _event=None):
        self.busca_func = self.entry_busca_func.get().strip().lower()
        self.pagina_func = 0
        self._render_pagina_func()

    def _filtrar_func(self):
        b = self.busca_func
        if not b:
            return self.funcionarios_todos
        return [
            u for u in self.funcionarios_todos
            if b in (u.nome or "").lower() or b in (u.cpf or "")
        ]

    def _render_pagina_func(self):
        for w in self.lista_func.winfo_children():
            w.destroy()
        for w in self.pag_foot.winfo_children():
            w.destroy()

        filtrados = self._filtrar_func()
        total = len(filtrados)
        total_pag = max(1, (total + self.FUNC_POR_PAGINA - 1) // self.FUNC_POR_PAGINA)
        if self.pagina_func >= total_pag:
            self.pagina_func = total_pag - 1
        if self.pagina_func < 0:
            self.pagina_func = 0
        inicio = self.pagina_func * self.FUNC_POR_PAGINA
        pagina = filtrados[inicio:inicio + self.FUNC_POR_PAGINA]

        if not pagina:
            ctk.CTkLabel(
                self.lista_func,
                text="Nenhum funcionário encontrado." if self.busca_func
                     else "Nenhum funcionário cadastrado.",
                text_color="gray60",
            ).pack(pady=40)
        else:
            permitidos = niveis_permitidos(self.usuario_logado.nivel) if self.usuario_logado else []
            for u in pagina:
                linha = ctk.CTkFrame(
                    self.lista_func, corner_radius=8, fg_color="#242424", height=68,
                )
                linha.pack(fill="x", pady=4, padx=2)
                linha.pack_propagate(False)
                self._bind_hover(linha, base="#242424", hover="#2c2c2c")

                info = ctk.CTkFrame(linha, fg_color="transparent")
                info.pack(side="left", padx=16, fill="y")

                # Badge de nível
                cor_badge = {0: "#7b1fa2", 1: "#1565c0", 2: "#37474f"}.get(u.nivel, "#37474f")
                badge = ctk.CTkLabel(
                    info, text=NIVEL_LABELS.get(u.nivel, ""),
                    width=90, height=22, corner_radius=11,
                    fg_color=cor_badge, text_color="white",
                    font=ctk.CTkFont(size=10, weight="bold"),
                )
                badge.pack(anchor="w", pady=(8, 0))

                ctk.CTkLabel(
                    info, text=u.nome,
                    font=ctk.CTkFont(size=16, weight="bold"), anchor="w",
                ).pack(anchor="w")
                ctk.CTkLabel(
                    info, text=f"CPF: {formatar_cpf(u.cpf)}",
                    font=ctk.CTkFont(size=12), text_color="gray60", anchor="w",
                ).pack(anchor="w")

                # Botões: RH só edita funcionários (nível 2)
                pode_editar = u.nivel in permitidos
                ctk.CTkButton(
                    linha, text="QR", width=54, height=32,
                    fg_color="#0f766e", hover_color="#0d9488",
                    command=lambda uid=u.id: self.modal_mostrar_qr(uid),
                ).pack(side="right", padx=(0, 8))
                ctk.CTkButton(
                    linha, text="📄 Espelho", width=100, height=32,
                    command=lambda uid=u.id: self.modal_espelho(uid),
                ).pack(side="right", padx=(0, 8))
                if pode_editar:
                    ctk.CTkButton(
                        linha, text="Editar", width=80, height=32,
                        command=lambda uid=u.id: self.editar_funcionario_modal(uid),
                    ).pack(side="right", padx=(0, 8))

        # Rodapé de paginação
        if total > 0:
            ctk.CTkLabel(
                self.pag_foot, text=f"Total: {total} funcionário(s)",
                font=ctk.CTkFont(size=12), text_color="gray60",
            ).pack(side="left")
            pag_box = ctk.CTkFrame(self.pag_foot, fg_color="transparent")
            pag_box.pack(side="right")
            ctk.CTkButton(
                pag_box, text="‹ Anterior", width=90, height=30,
                state="normal" if self.pagina_func > 0 else "disabled",
                command=self._pag_anterior,
            ).pack(side="left", padx=4)
            ctk.CTkLabel(
                pag_box, text=f"{self.pagina_func + 1} / {total_pag}",
                font=ctk.CTkFont(size=12),
            ).pack(side="left", padx=8)
            ctk.CTkButton(
                pag_box, text="Próxima ›", width=90, height=30,
                state="normal" if self.pagina_func < total_pag - 1 else "disabled",
                command=self._pag_proxima,
            ).pack(side="left", padx=4)

    def _pag_anterior(self):
        if self.pagina_func > 0:
            self.pagina_func -= 1
            self._render_pagina_func()

    def _pag_proxima(self):
        self.pagina_func += 1
        self._render_pagina_func()

    # ---------- espelho de ponto ----------
    # ---------- exportação da folha de frequência (.docx) ----------
    def exportar_folha_individual(self, usuario_id, nome, ano, mes):
        """Exporta a folha de frequência de UM funcionário para .pdf."""
        if not _PDF_OK:
            messagebox.showwarning(
                "Biblioteca ausente",
                "reportlab não está instalado.\n"
                "Instale com: pip install reportlab",
                parent=self,
            )
            return
        caminho = filedialog.asksaveasfilename(
            title="Salvar folha de frequência",
            defaultextension=".pdf",
            filetypes=[("Documento PDF", "*.pdf")],
            initialfile=f"Folha_{nome}_{ano}-{mes:02d}.pdf",
        )
        if not caminho:
            return
        try:
            with Session() as s:
                u = s.get(Usuario, usuario_id)
                numero = u.numero_funcional if u else None
                org = s.get(Orgao, self.orgao_id_atual)
                orgao_nome = org.nome if org else ""
            por_dia = agrupar_por_dia(registros_do_mes(usuario_id, ano, mes))
            datas_cal = _mapa_datas_mes(self.orgao_id_atual, ano, mes)
            ocorr = {
                o.data: (o.tipo, o.justificativa)
                for o in listar_ocorrencias_mes(usuario_id, ano, mes)
            }
            hoje = datetime.now(self.tz).date()
            gerar_folha_frequencia_pdf(
                caminho, orgao_nome, ano, mes, hoje, datas_cal,
                [{"nome": nome, "numero_funcional": numero,
                  "por_dia": por_dia, "ocorr": ocorr}],
            )
            messagebox.showinfo(
                "Sucesso", f"Folha de frequência salva em:\n{caminho}",
                parent=self,
            )
        except Exception as e:
            messagebox.showerror("Erro", str(e), parent=self)

    def modal_exportar_folhas_mes(self):
        """Modal para escolher mês/ano e exportar as folhas de TODOS os
        funcionários ativos que batem ponto do órgão (lote, um único PDF)."""
        if not _PDF_OK:
            messagebox.showwarning(
                "Biblioteca ausente",
                "reportlab não está instalado.\n"
                "Instale com: pip install reportlab",
                parent=self,
            )
            return
        modal = Modal(self, "Exportar folhas do mês", largura=420, altura=360)
        ctk.CTkLabel(modal.frame, text="Mês").pack(anchor="w", pady=(0, 4))
        combo_mes = ctk.CTkComboBox(
            modal.frame,
            values=[f"{m:02d} — {MESES_PT[m]}" for m in range(1, 13)],
            width=340, height=36,
        )
        combo_mes.set(
            f"{datetime.now(self.tz).month:02d} — {MESES_PT[datetime.now(self.tz).month]}"
        )
        combo_mes.pack(pady=(0, 10))

        ctk.CTkLabel(modal.frame, text="Ano").pack(anchor="w", pady=(0, 4))
        entry_ano = ctk.CTkEntry(modal.frame, width=340, height=36)
        entry_ano.insert(0, str(datetime.now(self.tz).year))
        entry_ano.pack(pady=(0, 16))

        def gerar():
            try:
                mes = int(combo_mes.get().split(" — ")[0])
                ano = int(entry_ano.get().strip())
            except Exception:
                messagebox.showwarning("Atenção", "Mês/ano inválidos.", parent=modal)
                return
            modal.destroy()
            self._gerar_folhas_lote(ano, mes)

        ctk.CTkButton(
            modal.frame, text="Exportar", width=200, height=40, command=gerar,
        ).pack(pady=(0, 8))
        agora = datetime.now(self.tz)
        ctk.CTkButton(
            modal.frame, text="Mês atual (atalho)", width=200, height=36,
            fg_color="#444", hover_color="#555",
            command=lambda: (modal.destroy(),
                             self._gerar_folhas_lote(agora.year, agora.month)),
        ).pack()

    def _gerar_folhas_lote(self, ano, mes):
        """Gera um único PDF com a folha de frequência de todos os
        funcionários ativos que batem ponto do órgão, ordenados por nome,
        com quebra de página entre cada funcionário."""
        caminho = filedialog.asksaveasfilename(
            title="Salvar folhas de frequência",
            defaultextension=".pdf",
            filetypes=[("Documento PDF", "*.pdf")],
            initialfile=f"Folhas_{ano}-{mes:02d}.pdf",
        )
        if not caminho:
            return
        try:
            with Session() as s:
                org = s.get(Orgao, self.orgao_id_atual)
                orgao_nome = org.nome if org else ""
            usuarios = [
                u for u in listar_usuarios_por_orgao(self.orgao_id_atual)
                if u.ativo and u.bate_ponto
            ]
            if not usuarios:
                messagebox.showinfo(
                    "Aviso",
                    "Nenhum funcionário ativo que bate ponto neste órgão.",
                    parent=self,
                )
                return
            datas_cal = _mapa_datas_mes(self.orgao_id_atual, ano, mes)
            hoje = datetime.now(self.tz).date()
            funcionarios = []
            for u in usuarios:
                por_dia = agrupar_por_dia(registros_do_mes(u.id, ano, mes))
                ocorr = {
                    o.data: (o.tipo, o.justificativa)
                    for o in listar_ocorrencias_mes(u.id, ano, mes)
                }
                funcionarios.append({
                    "nome": u.nome,
                    "numero_funcional": u.numero_funcional,
                    "por_dia": por_dia,
                    "ocorr": ocorr,
                })
            n = gerar_folha_frequencia_pdf(
                caminho, orgao_nome, ano, mes, hoje, datas_cal, funcionarios,
            )
            messagebox.showinfo(
                "Sucesso",
                f"Folhas de {n} funcionário(s) salvas em:\n{caminho}",
                parent=self,
            )
        except Exception as e:
            messagebox.showerror("Erro", str(e), parent=self)

    def modal_espelho(self, usuario_id):
        with Session() as s:
            u = s.get(Usuario, usuario_id)
            if not u:
                return
            nome = u.nome

        modal = Modal(self, f"Espelho de ponto — {nome}", largura=420, altura=340)

        ctk.CTkLabel(modal.frame, text="Mês").pack(anchor="w", pady=(0, 4))
        combo_mes = ctk.CTkComboBox(
            modal.frame,
            values=[f"{m:02d} — {MESES_PT[m]}" for m in range(1, 13)],
            width=340, height=36,
        )
        combo_mes.set(f"{datetime.now(self.tz).month:02d} — {MESES_PT[datetime.now(self.tz).month]}")
        combo_mes.pack(pady=(0, 10))

        ctk.CTkLabel(modal.frame, text="Ano").pack(anchor="w", pady=(0, 4))
        entry_ano = ctk.CTkEntry(modal.frame, width=340, height=36)
        entry_ano.insert(0, str(datetime.now(self.tz).year))
        entry_ano.pack(pady=(0, 16))

        def abrir():
            try:
                mes = int(combo_mes.get().split(" — ")[0])
                ano = int(entry_ano.get().strip())
            except Exception:
                messagebox.showwarning("Atenção", "Mês/ano inválidos.", parent=modal)
                return
            modal.destroy()
            self.tela_espelho(usuario_id, nome, ano, mes)

        ctk.CTkButton(
            modal.frame, text="Ver espelho", width=200, height=40,
            command=abrir,
        ).pack(pady=(0, 8))
        agora = datetime.now(self.tz)
        ctk.CTkButton(
            modal.frame, text="Mês atual (atalho)", width=200, height=36,
            fg_color="#444", hover_color="#555",
            command=lambda: (modal.destroy(),
                             self.tela_espelho(usuario_id, nome, agora.year, agora.month)),
        ).pack()

    def tela_espelho(self, usuario_id, nome, ano, mes):
        self.parar_camera()
        self.limpar()
        self.container.grid_columnconfigure(0, weight=1)
        self.container.grid_rowconfigure(0, weight=0)
        self.container.grid_rowconfigure(1, weight=1)
        self.container.grid_rowconfigure(2, weight=0)

        hoje = datetime.now(self.tz).date()
        ultimo_dia = calendar.monthrange(ano, mes)[1]

        # Header
        header = ctk.CTkFrame(self.container, fg_color="transparent")
        header.grid(row=0, column=0, sticky="ew", padx=30, pady=(20, 8))
        ctk.CTkLabel(
            header, text=f"Espelho de ponto — {nome}",
            font=ctk.CTkFont(size=24, weight="bold"),
        ).pack(side="left")
        ctk.CTkLabel(
            header, text=f"{mes:02d}/{ano} — {MESES_PT[mes]}",
            font=ctk.CTkFont(size=18), text_color="gray70",
        ).pack(side="left", padx=12)
        ctk.CTkButton(
            header, text="Voltar", width=100, height=34,
            command=lambda: self.tela_nivel1(self.orgao_id_atual),
        ).pack(side="right")
        ctk.CTkButton(
            header, text="Exportar PDF", width=160, height=34,
            fg_color="#2e7d32", hover_color="#388e3c",
            command=lambda: self.exportar_folha_individual(usuario_id, nome, ano, mes),
        ).pack(side="right", padx=(0, 8))

        # Dados do mês: batidas, datas de calendário e ocorrências
        registros = registros_do_mes(usuario_id, ano, mes)
        por_dia = agrupar_por_dia(registros)
        datas_cal = _mapa_datas_mes(self.orgao_id_atual, ano, mes)
        ocorr = {o.data: o for o in listar_ocorrencias_mes(usuario_id, ano, mes)}

        # Planilha rolável (grade do dia 1 ao último dia do mês)
        plan = ctk.CTkScrollableFrame(self.container, fg_color="transparent")
        plan.grid(row=1, column=0, sticky="nsew", padx=30, pady=(0, 8))

        COLS = ["Data", "Entrada", "Saída", "Total", "Status", "Observação", "Ação"]
        PESOS = [3, 2, 2, 1, 2, 4, 1]
        for i, p in enumerate(PESOS):
            plan.grid_columnconfigure(i, weight=p)

        # Cabeçalho da planilha
        cab = ctk.CTkFrame(plan, fg_color="#2a2a2a", corner_radius=6)
        cab.grid(row=0, column=0, columnspan=len(COLS), sticky="ew", pady=(0, 2))
        for i, p in enumerate(PESOS):
            cab.grid_columnconfigure(i, weight=p)
        for i, texto in enumerate(COLS):
            ctk.CTkLabel(
                cab, text=texto, anchor="w",
                font=ctk.CTkFont(size=13, weight="bold"),
            ).grid(row=0, column=i, sticky="ew", padx=8, pady=6)

        sem_curto = ["Seg", "Ter", "Qua", "Qui", "Sex", "Sáb", "Dom"]
        total_horas = 0.0
        n_faltas = 0
        n_justificadas = 0

        for d in range(1, ultimo_dia + 1):
            data = date(ano, mes, d)
            bat = por_dia.get(data)
            cls = classificar_dia_espelho(data, bat, datas_cal, ocorr, hoje)

            # totais para o resumo
            if bat and bat.get("entrada") and bat.get("saida"):
                total_horas += (bat["saida"] - bat["entrada"]).total_seconds() / 3600
            if cls["status"] == "Falta":
                n_faltas += 1
            elif cls["status"] in ("Justificado", "Atestado", "Abono"):
                n_justificadas += 1

            cor_linha = "#1f1f1f" if d % 2 == 0 else "#242424"
            linha = ctk.CTkFrame(plan, fg_color=cor_linha, corner_radius=0)
            linha.grid(row=d, column=0, columnspan=len(COLS), sticky="ew", pady=(0, 1))
            for i, p in enumerate(PESOS):
                linha.grid_columnconfigure(i, weight=p)

            rotulo_data = f"{data.strftime('%d/%m/%Y')} ({sem_curto[data.weekday()]})"
            valores = [
                rotulo_data, cls["entrada"], cls["saida"], cls["total"],
                cls["status"], cls["observacao"],
            ]
            for i, v in enumerate(valores):
                kw = dict(text=v, anchor="w", font=ctk.CTkFont(size=12))
                if i == 4:  # status colorido
                    kw["text_color"] = cls["cor"]
                    kw["font"] = ctk.CTkFont(size=12, weight="bold")
                elif i == 5 and v:
                    kw["text_color"] = "gray70"
                ctk.CTkLabel(linha, **kw).grid(
                    row=0, column=i, sticky="ew", padx=8, pady=5,
                )

            # Coluna Ação: lançar/editar ocorrência em dias sem batida
            if cls["acao"]:
                rotulo_btn = "Editar" if cls["ocorr_id"] else "Ocorrência"
                ctk.CTkButton(
                    linha, text=rotulo_btn, width=90, height=26,
                    fg_color="#444", hover_color="#555",
                    font=ctk.CTkFont(size=11),
                    command=lambda uid=usuario_id, dt=data, nm=nome:
                        self.modal_ocorrencia_dia(uid, dt, nm),
                ).grid(row=0, column=6, sticky="e", padx=4, pady=4)

        # Resumo no rodapé
        resumo = ctk.CTkFrame(self.container, fg_color="transparent")
        resumo.grid(row=2, column=0, sticky="ew", padx=30, pady=(0, 16))
        ctk.CTkLabel(
            resumo,
            text=(f"Total trabalhado: {int(total_horas)}h"
                  f"{int((total_horas % 1) * 60):02d}   ·   "
                  f"Faltas: {n_faltas}   ·   "
                  f"Justificadas/atestados/abonos: {n_justificadas}"),
            font=ctk.CTkFont(size=13), text_color="gray70",
        ).pack(side="left")

    def cadastrar_funcionario_modal(self):
        modal = Modal(self, "Novo funcionário", largura=520, altura=720)
        campos = {}
        for label, chave, show in [
            ("Nome *", "nome", None), ("CPF *", "cpf", None),
            ("E-mail *", "email", None), ("Nº funcional", "numero_funcional", None),
            ("Senha (login)", "senha", "*"),
        ]:
            ctk.CTkLabel(modal.frame, text=label).pack(anchor="w", pady=(0, 4))
            e = ctk.CTkEntry(modal.frame, width=440, height=36, show=show)
            e.pack(pady=(0, 6))
            campos[chave] = e

        permitidos = niveis_permitidos(self.usuario_logado.nivel)
        ctk.CTkLabel(modal.frame, text="Nível").pack(anchor="w", pady=(0, 4))
        combo_nivel = self._combo_nivel(modal.frame, permitidos)
        combo_nivel.pack(pady=(0, 6))

        ctk.CTkLabel(modal.frame, text="Jornada").pack(anchor="w", pady=(0, 4))
        combo_jornada, mapa_jornadas = self._combo_jornadas(modal.frame)
        combo_jornada.pack(pady=(0, 12))

        def salvar():
            nome = campos["nome"].get().strip()
            cpf = campos["cpf"].get().strip()
            email = campos["email"].get().strip()
            if not nome or not cpf or not email:
                messagebox.showwarning(
                    "Atenção", "Nome, CPF e e-mail são obrigatórios.", parent=modal,
                )
                return
            nivel = LABEL_NIVEL[combo_nivel.get()]
            nome_j = combo_jornada.get()
            jornada_id = mapa_jornadas.get(nome_j) if nome_j != "Nenhuma" else None
            try:
                criar_usuario(
                    self.orgao_id_atual, nome, cpf, email,
                    campos["numero_funcional"].get().strip() or None,
                    nivel, campos["senha"].get().strip() or None,
                    jornada_id,
                )
                modal.destroy()
                self.mostrar_funcionarios()
            except Exception as e:
                messagebox.showerror("Erro", str(e), parent=modal)

        ctk.CTkButton(
            modal.frame, text="Salvar", width=200, height=40,
            command=salvar,
        ).pack(pady=(0, 10))

    def modal_importar_planilha(self):
        """Modal para importar funcionários em lote via .xlsx/.csv."""
        modal = Modal(self, "Importar funcionários via planilha",
                      largura=520, altura=620)
        ctk.CTkLabel(
            modal.frame,
            text=("Importe funcionários em lote a partir de um arquivo .xlsx ou .csv.\n\n"
                  "Colunas obrigatórias: nome, cpf, email\n"
                  "Colunas opcionais: numero_funcional (ou matricula), jornada "
                  "(nome da jornada cadastrada), nivel (0/1/2 ou "
                  "Gestor/RH/Funcionario; padrão Funcionario), senha\n\n"
                  "Linhas inválidas são ignoradas e listadas no resumo final."),
            font=ctk.CTkFont(size=12), justify="left", wraplength=460,
        ).pack(anchor="w", pady=(0, 12))

        def baixar_modelo():
            caminho = filedialog.asksaveasfilename(
                title="Salvar planilha modelo",
                defaultextension=".xlsx",
                filetypes=[("Excel", "*.xlsx"), ("CSV", "*.csv")],
                initialfile="modelo_funcionarios.xlsx",
                parent=modal,
            )
            if not caminho:
                return
            try:
                gerar_modelo_planilha_funcionarios(caminho)
                messagebox.showinfo(
                    "Modelo gerado", f"Salvo em:\n{caminho}", parent=modal,
                )
            except Exception as e:
                messagebox.showerror("Erro", str(e), parent=modal)

        def selecionar_importar():
            caminho = filedialog.askopenfilename(
                title="Selecionar planilha",
                filetypes=[("Excel", "*.xlsx"), ("CSV", "*.csv"), ("Todos", "*.*")],
                parent=modal,
            )
            if not caminho:
                return
            try:
                res = importar_funcionarios_planilha(
                    self.orgao_id_atual, caminho, self.usuario_logado.nivel,
                )
            except Exception as e:
                messagebox.showerror("Erro", str(e), parent=modal)
                return
            modal.destroy()
            self.mostrar_funcionarios()
            self._mostrar_resumo_importacao(res)

        ctk.CTkButton(
            modal.frame, text="Baixar planilha modelo (.xlsx)",
            width=300, height=40, command=baixar_modelo,
        ).pack(pady=(0, 10))
        ctk.CTkButton(
            modal.frame, text="Selecionar planilha e importar",
            width=300, height=40, fg_color="#2e7d32", hover_color="#388e3c",
            command=selecionar_importar,
        ).pack()

    def _mostrar_resumo_importacao(self, res):
        """Mostra o resumo da importação em um modal com texto rolável."""
        modal = Modal(self, "Resumo da importação", largura=520, altura=460)
        txt = ctk.CTkTextbox(modal.frame, width=480, height=320,
                             font=ctk.CTkFont(size=12))
        txt.pack(pady=(0, 12))
        txt.insert("1.0", f"Importados: {res['importados']}\n")
        if res["erros"]:
            txt.insert("end", f"\nLinhas rejeitadas ({len(res['erros'])}):\n")
            for e in res["erros"]:
                txt.insert("end", f"  • {e}\n")
        else:
            txt.insert("end", "\nNenhuma linha rejeitada.\n")
        txt.configure(state="disabled")
        ctk.CTkButton(
            modal.frame, text="Fechar", width=160, height=36,
            command=modal.destroy,
        ).pack()

    def modal_mostrar_qr(self, usuario_id):
        """Lê o CPF do funcionário e abre um modal com o QR code dele."""
        with Session() as s:
            u = s.get(Usuario, usuario_id)
            if not u:
                return
            dados = dict(
                nome=u.nome,
                cpf=u.cpf,
                numero_funcional=u.numero_funcional or "",
            )
        try:
            qr_img = gerar_qr_imagem(normalizar_cpf(dados["cpf"]))
        except Exception as e:
            messagebox.showerror(
                "Erro", f"Não foi possível gerar o QR code:\n{e}", parent=self,
            )
            return

        modal = Modal(self, "QR Code do funcionário", largura=440, altura=620)
        ctk.CTkLabel(
            modal.frame, text=dados["nome"],
            font=ctk.CTkFont(size=20, weight="bold"),
        ).pack(pady=(0, 4))
        ctk.CTkLabel(
            modal.frame, text=formatar_cpf(dados["cpf"]),
            font=ctk.CTkFont(size=14), text_color="gray70",
        ).pack(pady=(0, 4))
        if dados["numero_funcional"]:
            ctk.CTkLabel(
                modal.frame, text=f"Nº funcional: {dados['numero_funcional']}",
                font=ctk.CTkFont(size=12), text_color="gray60",
            ).pack(pady=(0, 8))

        # Imagem do QR (mantém referência para evitar garbage collection)
        self._qr_pil = qr_img
        ctk_img = ctk.CTkImage(light_image=qr_img, size=(300, 300))
        ctk.CTkLabel(modal.frame, image=ctk_img, text="").pack(pady=(8, 12))

        ctk.CTkLabel(
            modal.frame,
            text="Aponte a câmera do quiosque para este QR\npara registrar o ponto.",
            font=ctk.CTkFont(size=12), text_color="gray60",
        ).pack(pady=(0, 16))

        def salvar_png():
            nome_seguro = re.sub(r"[^\w\-]", "_", dados["nome"].strip()) or "funcionario"
            inicial = f"cracha_{nome_seguro}_{normalizar_cpf(dados['cpf'])}.png"
            caminho = filedialog.asksaveasfilename(
                defaultextension=".png",
                filetypes=[("PNG", "*.png")],
                initialfile=inicial,
                parent=modal,
            )
            if not caminho:
                return
            try:
                cracha = montar_cracha(
                    qr_img, dados["nome"], formatar_cpf(dados["cpf"]),
                    dados["numero_funcional"],
                )
                cracha.save(caminho, "PNG")
                messagebox.showinfo(
                    "Salvo", f"Crachá salvo em:\n{caminho}", parent=modal,
                )
            except Exception as e:
                messagebox.showerror("Erro ao salvar", str(e), parent=modal)

        ctk.CTkButton(
            modal.frame, text="Salvar crachá (PNG)", width=220, height=40,
            command=salvar_png,
        ).pack(pady=(0, 10))

    def editar_funcionario_modal(self, usuario_id):
        with Session() as s:
            u = s.get(Usuario, usuario_id)
            if not u:
                return
            dados = dict(
                nome=u.nome, cpf=u.cpf, email=u.email,
                numero_funcional=u.numero_funcional or "",
                nivel=u.nivel, senha=u.senha or "",
                ativo=u.ativo, jornada_id=u.jornada_id,
            )

        # RH não edita gestores/outros RH
        permitidos = niveis_permitidos(self.usuario_logado.nivel)
        if dados["nivel"] not in permitidos:
            messagebox.showwarning(
                "Acesso negado",
                "Você não tem permissão para editar este usuário.",
            )
            return

        modal = Modal(self, f"Editar — {dados['nome']}", largura=520, altura=780)
        campos = {}
        for label, chave, show in [
            ("Nome", "nome", None), ("CPF", "cpf", None),
            ("E-mail", "email", None), ("Nº funcional", "numero_funcional", None),
            ("Senha (deixe vazio para manter)", "senha", "*"),
        ]:
            ctk.CTkLabel(modal.frame, text=label).pack(anchor="w", pady=(0, 4))
            e = ctk.CTkEntry(modal.frame, width=440, height=36, show=show)
            if chave != "senha":
                e.insert(0, dados[chave])
            campos[chave] = e
            e.pack(pady=(0, 6))

        ctk.CTkLabel(modal.frame, text="Nível").pack(anchor="w", pady=(0, 4))
        combo_nivel = self._combo_nivel(modal.frame, permitidos, dados["nivel"])
        combo_nivel.pack(pady=(0, 6))

        ctk.CTkLabel(modal.frame, text="Jornada").pack(anchor="w", pady=(0, 4))
        combo_jornada, mapa_jornadas = self._combo_jornadas(modal.frame, dados["jornada_id"])
        combo_jornada.pack(pady=(0, 8))

        var_ativo = BooleanVar(value=dados["ativo"])
        ctk.CTkCheckBox(modal.frame, text="Ativo", variable=var_ativo).pack(
            anchor="w", pady=(0, 12),
        )

        def salvar():
            nivel = LABEL_NIVEL[combo_nivel.get()]
            nome_j = combo_jornada.get()
            jornada_id = mapa_jornadas.get(nome_j) if nome_j != "Nenhuma" else None
            try:
                atualizar_usuario(
                    usuario_id,
                    nome=campos["nome"].get().strip(),
                    cpf=campos["cpf"].get().strip(),
                    email=campos["email"].get().strip(),
                    numero_funcional=campos["numero_funcional"].get().strip() or None,
                    nivel=nivel,
                    senha=campos["senha"].get().strip() or None,
                    ativo=var_ativo.get(),
                    jornada_id=jornada_id,
                )
                modal.destroy()
                self.mostrar_funcionarios()
            except Exception as e:
                messagebox.showerror("Erro", str(e), parent=modal)

        ctk.CTkButton(
            modal.frame, text="Salvar alterações", width=200, height=40,
            command=salvar,
        ).pack(pady=(0, 10))

    # ---------- jornadas ----------
    def mostrar_jornadas(self):
        if not hasattr(self, "conteudo") or not self.conteudo.winfo_exists():
            return
        for w in self.conteudo.winfo_children():
            w.destroy()

        header = ctk.CTkFrame(self.conteudo, fg_color="transparent")
        header.pack(fill="x", pady=(0, 12))
        ctk.CTkLabel(
            header, text="Jornadas",
            font=ctk.CTkFont(size=24, weight="bold"),
        ).pack(side="left")
        ctk.CTkButton(
            header, text="+ Nova", width=100, height=36,
            command=self.cadastrar_jornada_modal,
        ).pack(side="right")

        jornadas = listar_jornadas(self.orgao_id_atual)
        if not jornadas:
            ctk.CTkLabel(
                self.conteudo, text="Nenhuma jornada cadastrada.",
                text_color="gray60",
            ).pack(pady=40)
            return

        lista = ctk.CTkScrollableFrame(self.conteudo, fg_color="transparent")
        lista.pack(fill="both", expand=True)
        for j in jornadas:
            linha = ctk.CTkFrame(lista, corner_radius=8, fg_color="#242424", height=60)
            linha.pack(fill="x", pady=4, padx=2)
            linha.pack_propagate(False)
            self._bind_hover(linha, base="#242424", hover="#2c2c2c")
            ctk.CTkLabel(
                linha, text=j.nome,
                font=ctk.CTkFont(size=15, weight="bold"),
            ).pack(side="left", padx=16)
            ctk.CTkLabel(
                linha, text=f"{j.entrada.strftime('%H:%M')} — {j.saida.strftime('%H:%M')}",
                text_color="gray60",
            ).pack(side="left", padx=12)
            ctk.CTkButton(
                linha, text="Editar", width=70, height=30,
                command=lambda jid=j.id: self.editar_jornada_modal(jid),
            ).pack(side="right", padx=(0, 8))
            ctk.CTkButton(
                linha, text="Excluir", width=80, height=30,
                fg_color="#a13030", hover_color="#c04040",
                command=lambda jid=j.id: self.excluir_jornada_confirma(jid),
            ).pack(side="right", padx=(0, 8))

    def cadastrar_jornada_modal(self):
        modal = Modal(self, "Nova jornada", largura=460, altura=400)
        ctk.CTkLabel(modal.frame, text="Nome").pack(anchor="w", pady=(0, 4))
        entry_nome = ctk.CTkEntry(modal.frame, width=380, height=38)
        entry_nome.pack(pady=(0, 8))
        ctk.CTkLabel(modal.frame, text="Entrada (HH:MM)").pack(anchor="w", pady=(0, 4))
        entry_entrada = ctk.CTkEntry(modal.frame, width=380, height=38, placeholder_text="08:00")
        entry_entrada.pack(pady=(0, 8))
        ctk.CTkLabel(modal.frame, text="Saída (HH:MM)").pack(anchor="w", pady=(0, 4))
        entry_saida = ctk.CTkEntry(modal.frame, width=380, height=38, placeholder_text="17:00")
        entry_saida.pack(pady=(0, 12))

        def salvar():
            nome = entry_nome.get().strip()
            entrada = entry_entrada.get().strip()
            saida = entry_saida.get().strip()
            if not nome or not entrada or not saida:
                messagebox.showwarning("Atenção", "Preencha todos os campos.", parent=modal)
                return
            try:
                h_e, m_e = map(int, entrada.split(":"))
                h_s, m_s = map(int, saida.split(":"))
                criar_jornada(
                    self.orgao_id_atual, nome,
                    datetime.min.time().replace(hour=h_e, minute=m_e),
                    datetime.min.time().replace(hour=h_s, minute=m_s),
                )
                modal.destroy()
                self.mostrar_jornadas()
            except Exception as e:
                messagebox.showerror("Erro", str(e), parent=modal)

        ctk.CTkButton(
            modal.frame, text="Salvar", width=200, height=40,
            command=salvar,
        ).pack()

    def editar_jornada_modal(self, jornada_id):
        with Session() as s:
            j = s.get(Jornada, jornada_id)
            if not j:
                return
            dados = dict(
                nome=j.nome,
                entrada=j.entrada.strftime("%H:%M"),
                saida=j.saida.strftime("%H:%M"),
            )
        modal = Modal(self, "Editar jornada", largura=460, altura=420)
        ctk.CTkLabel(modal.frame, text="Nome").pack(anchor="w", pady=(0, 4))
        entry_nome = ctk.CTkEntry(modal.frame, width=380, height=38)
        entry_nome.insert(0, dados["nome"])
        entry_nome.pack(pady=(0, 8))
        ctk.CTkLabel(modal.frame, text="Entrada (HH:MM)").pack(anchor="w", pady=(0, 4))
        entry_entrada = ctk.CTkEntry(modal.frame, width=380, height=38)
        entry_entrada.insert(0, dados["entrada"])
        entry_entrada.pack(pady=(0, 8))
        ctk.CTkLabel(modal.frame, text="Saída (HH:MM)").pack(anchor="w", pady=(0, 4))
        entry_saida = ctk.CTkEntry(modal.frame, width=380, height=38)
        entry_saida.insert(0, dados["saida"])
        entry_saida.pack(pady=(0, 12))

        def salvar():
            nome = entry_nome.get().strip()
            entrada = entry_entrada.get().strip()
            saida = entry_saida.get().strip()
            if not nome or not entrada or not saida:
                messagebox.showwarning("Atenção", "Preencha todos os campos.", parent=modal)
                return
            try:
                h_e, m_e = map(int, entrada.split(":"))
                h_s, m_s = map(int, saida.split(":"))
                atualizar_jornada(
                    jornada_id, nome,
                    datetime.min.time().replace(hour=h_e, minute=m_e),
                    datetime.min.time().replace(hour=h_s, minute=m_s),
                )
                modal.destroy()
                self.mostrar_jornadas()
            except Exception as e:
                messagebox.showerror("Erro", str(e), parent=modal)

        ctk.CTkButton(
            modal.frame, text="Salvar alterações", width=200, height=40,
            command=salvar,
        ).pack()

    def excluir_jornada_confirma(self, jornada_id):
        with Session() as s:
            j = s.get(Jornada, jornada_id)
            if not j:
                return
            nome = j.nome
            n_usuarios = contar_usuarios_jornada(jornada_id)
        msg = f'Excluir a jornada "{nome}"?'
        if n_usuarios:
            msg += f"\n\n{n_usuarios} funcionário(s) vinculado(s) ficarão sem jornada."
        if not messagebox.askyesno("Confirmar exclusão", msg, parent=self):
            return
        try:
            excluir_jornada(jornada_id)
            self.mostrar_jornadas()
        except Exception as e:
            messagebox.showerror("Erro", str(e), parent=self)

    # ---------- ocorrências do dia (espelho de ponto) ----------
    def modal_ocorrencia_dia(self, usuario_id, data, nome):
        """Lança ou edita uma ocorrência (Falta/Justificado/Atestado/Abono)
        para um dia sem batida. A batida de ponto sempre prevalece na exibição."""
        with Session() as s:
            o = s.query(OcorrenciaDia).filter_by(
                usuario_id=usuario_id, data=data,
            ).first()
            dados = (dict(tipo=o.tipo, justificativa=o.justificativa or "", id=o.id)
                     if o else None)
        titulo = f"Ocorrência — {nome} — {data.strftime('%d/%m/%Y')}"
        modal = Modal(self, titulo, largura=460, altura=420)

        ctk.CTkLabel(modal.frame, text="Tipo").pack(anchor="w", pady=(0, 4))
        combo_tipo = ctk.CTkComboBox(
            modal.frame, values=["Falta", "Justificado", "Atestado", "Abono"],
            width=380, height=36,
        )
        combo_tipo.set(dados["tipo"] if dados else "Falta")
        combo_tipo.pack(pady=(0, 8))

        ctk.CTkLabel(
            modal.frame, text="Justificativa / observação",
        ).pack(anchor="w", pady=(0, 4))
        entry_just = ctk.CTkEntry(modal.frame, width=380, height=36)
        if dados:
            entry_just.insert(0, dados["justificativa"])
        entry_just.pack(pady=(0, 12))

        def salvar():
            salvar_ocorrencia(
                usuario_id, data, combo_tipo.get(),
                entry_just.get().strip() or None, self.usuario_logado.id,
            )
            modal.destroy()
            self.tela_espelho(usuario_id, nome, data.year, data.month)

        ctk.CTkButton(
            modal.frame, text="Salvar", width=200, height=40, command=salvar,
        ).pack(pady=(0, 8))

        if dados:
            def excluir():
                if messagebox.askyesno(
                    "Confirmar", "Excluir esta ocorrência?", parent=modal,
                ):
                    excluir_ocorrencia(dados["id"])
                    modal.destroy()
                    self.tela_espelho(usuario_id, nome, data.year, data.month)
            ctk.CTkButton(
                modal.frame, text="Excluir ocorrência", width=200, height=36,
                fg_color="#a13030", hover_color="#c04040", command=excluir,
            ).pack()

    # ---------- calendário (feriados / pontos facultativos) ----------
    def mostrar_calendario(self):
        if not hasattr(self, "conteudo") or not self.conteudo.winfo_exists():
            return
        for w in self.conteudo.winfo_children():
            w.destroy()

        header = ctk.CTkFrame(self.conteudo, fg_color="transparent")
        header.pack(fill="x", pady=(0, 12))
        ctk.CTkLabel(
            header, text="Calendário — feriados e pontos facultativos",
            font=ctk.CTkFont(size=22, weight="bold"),
        ).pack(side="left")
        ctk.CTkButton(
            header, text="Importar feriados", width=160, height=36,
            fg_color="#444", hover_color="#555",
            command=self.modal_importar_feriados,
        ).pack(side="right", padx=(0, 8))
        ctk.CTkButton(
            header, text="+ Nova data", width=130, height=36,
            command=lambda: self.modal_data_calendario(),
        ).pack(side="right")

        ctk.CTkLabel(
            self.conteudo,
            text=("Datas gerais (nacionais/estaduais) aplicam-se a todos os órgãos. "
                  "Datas do órgão aplicam-se apenas a este órgão."),
            font=ctk.CTkFont(size=12), text_color="gray60",
        ).pack(anchor="w", pady=(0, 8))

        datas = listar_datas_calendario(self.orgao_id_atual)
        if not datas:
            ctk.CTkLabel(
                self.conteudo, text="Nenhuma data cadastrada.",
                text_color="gray60",
            ).pack(pady=40)
            return

        cab = ctk.CTkFrame(self.conteudo, fg_color="#2a2a2a", corner_radius=6)
        cab.pack(fill="x", pady=(0, 2))
        cab.grid_columnconfigure((0, 1, 2, 3, 4, 5), weight=1)
        for i, t in enumerate(["Data", "Dia", "Tipo", "Descrição", "Escopo", "Ações"]):
            ctk.CTkLabel(
                cab, text=t, font=ctk.CTkFont(size=13, weight="bold"), anchor="w",
            ).grid(row=0, column=i, sticky="ew", padx=8, pady=6)

        lista = ctk.CTkScrollableFrame(self.conteudo, fg_color="transparent")
        lista.pack(fill="both", expand=True)
        sem_curto = ["Seg", "Ter", "Qua", "Qui", "Sex", "Sáb", "Dom"]
        for idx, d in enumerate(datas):
            cor = "#1f1f1f" if idx % 2 == 0 else "#242424"
            linha = ctk.CTkFrame(lista, fg_color=cor, corner_radius=0)
            linha.pack(fill="x", pady=(0, 1))
            linha.grid_columnconfigure((0, 1, 2, 3, 4, 5), weight=1)
            tipo_lbl = "Feriado" if d.tipo == "feriado" else "Ponto facultativo"
            cor_tipo = "#7b1fa2" if d.tipo == "feriado" else "#1565c0"
            escopo = "Geral" if d.orgao_id is None else "Órgão"
            vals = [
                d.data.strftime("%d/%m/%Y"),
                sem_curto[d.data.weekday()],
                tipo_lbl,
                d.descricao or "—",
                escopo,
            ]
            for i, v in enumerate(vals):
                kw = dict(text=v, anchor="w", font=ctk.CTkFont(size=12))
                if i == 2:
                    kw["text_color"] = cor_tipo
                    kw["font"] = ctk.CTkFont(size=12, weight="bold")
                ctk.CTkLabel(linha, **kw).grid(
                    row=0, column=i, sticky="ew", padx=8, pady=5,
                )
            bxs = ctk.CTkFrame(linha, fg_color="transparent")
            bxs.grid(row=0, column=5, sticky="e", padx=4)
            nivel_u = self.usuario_logado.nivel if self.usuario_logado else 2
            if d.orgao_id is None and nivel_u != 0:
                ctk.CTkLabel(
                    bxs, text="Geral (somente leitura)",
                    font=ctk.CTkFont(size=11), text_color="gray60",
                ).pack(side="left", padx=2)
            else:
                ctk.CTkButton(
                    bxs, text="Editar", width=64, height=26,
                    command=lambda did=d.id: self.modal_data_calendario(did),
                ).pack(side="left", padx=2)
                ctk.CTkButton(
                    bxs, text="Excluir", width=72, height=26,
                    fg_color="#a13030", hover_color="#c04040",
                    command=lambda did=d.id: self.excluir_data_calendario_confirma(did),
                ).pack(side="left", padx=2)

    def modal_data_calendario(self, data_id=None):
        dados = None
        if data_id:
            with Session() as s:
                d = s.get(DataCalendario, data_id)
                if d:
                    dados = dict(
                        data=d.data, tipo=d.tipo, descricao=d.descricao or "",
                        geral=(d.orgao_id is None),
                    )
        nivel_u = self.usuario_logado.nivel if self.usuario_logado else 2
        modal = Modal(
            self, "Editar data" if dados else "Nova data", largura=460, altura=480,
        )

        # Bloqueia edição de data geral por usuário não-Gestor.
        if dados and dados["geral"] and nivel_u != 0:
            ctk.CTkLabel(
                modal.frame,
                text=("Esta é uma data geral (aplicada a todos os órgãos).\n\n"
                      "Apenas a administração (Gestor) pode editá-la ou excluí-la."),
                font=ctk.CTkFont(size=13), justify="left", wraplength=380,
            ).pack(pady=(20, 16))
            ctk.CTkButton(
                modal.frame, text="Fechar", width=160, height=36,
                command=modal.destroy,
            ).pack()
            return

        ctk.CTkLabel(modal.frame, text="Data (dd/mm/aaaa)").pack(anchor="w", pady=(0, 4))
        entry_data = ctk.CTkEntry(
            modal.frame, width=380, height=36, placeholder_text="01/01/2026",
        )
        if dados:
            entry_data.insert(0, dados["data"].strftime("%d/%m/%Y"))
        entry_data.pack(pady=(0, 8))

        ctk.CTkLabel(modal.frame, text="Tipo").pack(anchor="w", pady=(0, 4))
        combo_tipo = ctk.CTkComboBox(
            modal.frame, values=["Feriado", "Ponto facultativo"], width=380, height=36,
        )
        combo_tipo.set(
            "Feriado" if (not dados or dados["tipo"] == "feriado") else "Ponto facultativo"
        )
        combo_tipo.pack(pady=(0, 8))

        ctk.CTkLabel(modal.frame, text="Descrição").pack(anchor="w", pady=(0, 4))
        entry_desc = ctk.CTkEntry(modal.frame, width=380, height=36)
        if dados:
            entry_desc.insert(0, dados["descricao"])
        entry_desc.pack(pady=(0, 8))

        # Checkbox "data geral" visível apenas para Gestor (nível 0).
        # Para RH (nível 1) e demais, geral é sempre False.
        var_geral = BooleanVar(
            value=(dados["geral"] if dados else False) and nivel_u == 0,
        )
        if nivel_u == 0:
            ctk.CTkCheckBox(
                modal.frame, text="Aplicar a todos os órgãos (data geral)",
                variable=var_geral,
            ).pack(anchor="w", pady=(0, 12))

        def salvar():
            txt = entry_data.get().strip()
            try:
                dia, mes, ano = (int(x) for x in txt.split("/"))
                data = date(ano, mes, dia)
            except Exception:
                messagebox.showwarning(
                    "Atenção", "Data inválida. Use dd/mm/aaaa.", parent=modal,
                )
                return
            tipo = "feriado" if combo_tipo.get() == "Feriado" else "facultativo"
            desc = entry_desc.get().strip()
            try:
                criar_data_calendario(
                    self.orgao_id_atual, data, tipo, desc,
                    geral=var_geral.get(), nivel_logado=nivel_u,
                )
                modal.destroy()
                self.mostrar_calendario()
            except Exception as e:
                messagebox.showerror("Erro", str(e), parent=modal)

        ctk.CTkButton(
            modal.frame, text="Salvar", width=200, height=40, command=salvar,
        ).pack()

    def excluir_data_calendario_confirma(self, data_id):
        nivel_u = self.usuario_logado.nivel if self.usuario_logado else 2
        with Session() as s:
            d = s.get(DataCalendario, data_id)
            if not d:
                return
            nome = f"{d.data.strftime('%d/%m/%Y')} — {d.descricao or d.tipo}"
        if messagebox.askyesno("Confirmar exclusão", f"Excluir {nome}?", parent=self):
            try:
                excluir_data_calendario(data_id, nivel_logado=nivel_u)
            except PermissionError as e:
                messagebox.showwarning("Sem permissão", str(e), parent=self)
                return
            self.mostrar_calendario()

    def modal_importar_feriados(self):
        if not _HOLIDAYS_OK:
            messagebox.showwarning(
                "Biblioteca ausente",
                "A biblioteca 'holidays' não está instalada.\n"
                "Instale com: pip install holidays\n\n"
                "Você ainda pode cadastrar datas manualmente.",
                parent=self,
            )
            return
        modal = Modal(self, "Importar feriados do ano", largura=460, altura=400)
        agora = datetime.now(self.tz)
        ctk.CTkLabel(modal.frame, text="Ano").pack(anchor="w", pady=(0, 4))
        entry_ano = ctk.CTkEntry(modal.frame, width=380, height=36)
        entry_ano.insert(0, str(agora.year))
        entry_ano.pack(pady=(0, 8))

        ctk.CTkLabel(modal.frame, text="UF (sigla do estado)").pack(anchor="w", pady=(0, 4))
        combo_uf = ctk.CTkComboBox(
            modal.frame,
            values=["AC", "AL", "AP", "AM", "BA", "CE", "DF", "ES", "GO", "MA",
                    "MT", "MS", "MG", "PA", "PB", "PR", "PE", "PI", "RJ", "RN",
                    "RS", "RO", "RR", "SC", "SP", "SE", "TO"],
            width=380, height=36,
        )
        combo_uf.set("TO")
        combo_uf.pack(pady=(0, 8))

        nivel_u = self.usuario_logado.nivel if self.usuario_logado else 2
        ctk.CTkLabel(
            modal.frame,
            text=("Importa feriados nacionais + estaduais do ano/UF como datas "
                  "deste órgão (as já existentes não se repetem)."),
            font=ctk.CTkFont(size=12), text_color="gray60",
            wraplength=380, justify="left",
        ).pack(anchor="w", pady=(0, 12))

        # "Data geral" só visível para Gestor (nível 0).
        var_geral = BooleanVar(value=False)
        if nivel_u == 0:
            ctk.CTkCheckBox(
                modal.frame, text="Aplicar a todos os órgãos (data geral)",
                variable=var_geral,
            ).pack(anchor="w", pady=(0, 12))

        def importar():
            try:
                ano = int(entry_ano.get().strip())
            except Exception:
                messagebox.showwarning("Atenção", "Ano inválido.", parent=modal)
                return
            uf = combo_uf.get()
            try:
                adicionados, total = importar_feriados_do_ano(
                    self.orgao_id_atual, ano, uf,
                    geral=var_geral.get(), nivel_logado=nivel_u,
                )
            except PermissionError as e:
                messagebox.showwarning("Sem permissão", str(e), parent=modal)
                return
            escopo = "todos os órgãos" if var_geral.get() else "este órgão"
            messagebox.showinfo(
                "Importação concluída",
                f"{adicionados} de {total} feriados importados para {ano}/{uf} ({escopo}).",
                parent=modal,
            )
            modal.destroy()
            self.mostrar_calendario()

        ctk.CTkButton(
            modal.frame, text="Importar", width=200, height=40, command=importar,
        ).pack()


if __name__ == "__main__":
    App().mainloop()
