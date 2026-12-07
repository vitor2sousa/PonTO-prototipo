# seed.py
# Interface de terminal para gerenciar os dados de teste do sistema de ponto.
# Uso: python seed.py  (de qualquer diretório)
# Requer: o app.py na raiz do projeto.

import sys
import os
from datetime import datetime

# Garante que a raiz do projeto (onde está o app.py) esteja no sys.path,
# independentemente de onde o script seja chamado.
PROJETO_ROOT = os.path.abspath(os.path.join(os.path.dirname(__file__), ".."))
if PROJETO_ROOT not in sys.path:
    sys.path.insert(0, PROJETO_ROOT)

from sqlalchemy import create_engine
from sqlalchemy.orm import sessionmaker

from app import (
    Base, engine, Session, Orgao, Jornada, Usuario, Registro,
    GESTOR_CPF,
)

ORGAO_NOME = "SECRETARIA EXTRAORDINÁRIA DE REPRESENTAÇÃO EM BRASILIA"
ORGAO_CNPJ = "26.894.022/0001-36"

JORNADA_NOME = "Jornada Padrão 8h-17h"
JORNADA_ENTRADA = "08:00"
JORNADA_SAIDA = "17:00"

SERVIDORES_FICTICIOS = [
    {
        "nome": "Fernando Silva",
        "cpf": "11111111111",
        "email": "fernando.teste@pge.to.gov.br",
        "numero_funcional": "12010766-3",
        "nivel": 2,
    },
    {
        "nome": "Maria Souza",
        "cpf": "22222222222",
        "email": "maria.teste@pge.to.gov.br",
        "numero_funcional": "12010766-4",
        "nivel": 2,
    },
]


# ---------------------------------------------------------------------------
# Funções de negócio
# ---------------------------------------------------------------------------
def garantir_orgao(session):
    org = session.query(Orgao).filter_by(cnpj=ORGAO_CNPJ).first()
    if org:
        print(f"  [ÓRGÃO] Já existe: {org.nome} (id={org.id})")
        return org
    org = Orgao(nome=ORGAO_NOME, cnpj=ORGAO_CNPJ)
    session.add(org)
    session.commit()
    session.refresh(org)
    print(f"  [ÓRGÃO] Criado: {org.nome} (id={org.id})")
    return org


def garantir_jornada(session, orgao):
    jornada = (
        session.query(Jornada)
        .filter_by(orgao_id=orgao.id, nome=JORNADA_NOME)
        .first()
    )
    if jornada:
        print(f"  [JORNADA] Já existe: {jornada.nome} (id={jornada.id})")
        return jornada
    h_e, m_e = map(int, JORNADA_ENTRADA.split(":"))
    h_s, m_s = map(int, JORNADA_SAIDA.split(":"))
    jornada = Jornada(
        orgao_id=orgao.id,
        nome=JORNADA_NOME,
        entrada=datetime.min.time().replace(hour=h_e, minute=m_e),
        saida=datetime.min.time().replace(hour=h_s, minute=m_s),
    )
    session.add(jornada)
    session.commit()
    session.refresh(jornada)
    print(f"  [JORNADA] Criada: {jornada.nome} (id={jornada.id})")
    return jornada


def inserir_servidores(session, orgao, jornada):
    for dados in SERVIDORES_FICTICIOS:
        existente = session.query(Usuario).filter_by(cpf=dados["cpf"]).first()
        if existente:
            print(f"  [SERVIDOR] Já existe: {existente.nome} (CPF {existente.cpf})")
            continue
        u = Usuario(
            orgao_id=orgao.id,
            jornada_id=jornada.id,
            nome=dados["nome"],
            cpf=dados["cpf"],
            email=dados["email"],
            numero_funcional=dados["numero_funcional"],
            nivel=dados["nivel"],
            ativo=True,
            senha=None,
            bate_ponto=True,
        )
        session.add(u)
        session.commit()
        session.refresh(u)
        print(f"  [SERVIDOR] Criado: {u.nome} (CPF {u.cpf}, id={u.id})")


def apagar_dados(session, preservar_cpfs):
    """
    Apaga registros, usuários (exceto os CPFs em preservar_cpfs), jornadas e o
    órgão fictício. Retorna contagem do que foi apagado.
    """
    preservar_ids = []
    for cpf in preservar_cpfs:
        u = session.query(Usuario).filter_by(cpf=cpf).first()
        if u:
            preservar_ids.append(u.id)

    if preservar_ids:
        q_reg = session.query(Registro).filter(~Registro.usuario_id.in_(preservar_ids))
    else:
        q_reg = session.query(Registro)
    n_reg = q_reg.delete(synchronize_session=False)

    if preservar_ids:
        q_usr = session.query(Usuario).filter(~Usuario.id.in_(preservar_ids))
    else:
        q_usr = session.query(Usuario)
    n_usr = q_usr.delete(synchronize_session=False)

    org = session.query(Orgao).filter_by(cnpj=ORGAO_CNPJ).first()
    n_jor = 0
    n_org = 0
    if org:
        n_jor = session.query(Jornada).filter_by(orgao_id=org.id).delete(
            synchronize_session=False
        )
        session.delete(org)
        session.commit()
        n_org = 1

    session.commit()
    return {"registros": n_reg, "usuarios": n_usr, "jornadas": n_jor, "orgaos": n_org}


def listar(session):
    print("\n=== ÓRGÃOS ===")
    orgaos = session.query(Orgao).order_by(Orgao.id).all()
    if not orgaos:
        print("  (nenhum)")
    for o in orgaos:
        print(f"  id={o.id}  {o.nome}  CNPJ={o.cnpj}")

    print("\n=== USUÁRIOS ===")
    usuarios = session.query(Usuario).order_by(Usuario.id).all()
    if not usuarios:
        print("  (nenhum)")
    for u in usuarios:
        print(f"  id={u.id}  {u.nome}  CPF={u.cpf}  nível={u.nivel}  "
              f"bate_ponto={u.bate_ponto}  orgao_id={u.orgao_id}  jornada_id={u.jornada_id}")

    print("\n=== JORNADAS ===")
    jornadas = session.query(Jornada).order_by(Jornada.id).all()
    if not jornadas:
        print("  (nenhuma)")
    for j in jornadas:
        print(f"  id={j.id}  {j.nome}  {j.entrada}–{j.saida}  orgao_id={j.orgao_id}")

    print("\n=== REGISTROS (últimos 10) ===")
    regs = session.query(Registro).order_by(Registro.timestamp.desc()).limit(10).all()
    if not regs:
        print("  (nenhum)")
    for r in regs:
        print(f"  id={r.id}  usuario_id={r.usuario_id}  {r.tipo}  {r.timestamp}  origem={r.origem}")
    print()


# ---------------------------------------------------------------------------
# Interface de terminal
# ---------------------------------------------------------------------------
def menu():
    print("\n" + "=" * 60)
    print("  GERENCIADOR DE DADOS DE TESTE — SISTEMA DE PONTO")
    print("=" * 60)
    print("  1) Inserir tudo (órgão + jornada + 2 servidores)")
    print("  2) Inserir só o órgão")
    print("  3) Apagar dados (preservando o gestor)")
    print("  4) Apagar dados (escolhendo quem preservar)")
    print("  5) Listar estado atual do banco")
    print("  0) Sair")
    print("-" * 60)


def op_inserir_tudo():
    with Session() as s:
        org = garantir_orgao(s)
        jornada = garantir_jornada(s, org)
        inserir_servidores(s, org, jornada)
    print("\n  [OK] Inserção concluída.")


def op_inserir_orgao():
    with Session() as s:
        garantir_orgao(s)
    print("\n  [OK] Órgão garantido no banco.")


def op_apagar_preservando_gestor():
    with Session() as s:
        res = apagar_dados(s, preservar_cpfs=[GESTOR_CPF])
    print(f"\n  [OK] Apagados: {res['registros']} registro(s), "
          f"{res['usuarios']} usuário(s), {res['jornadas']} jornada(s), "
          f"{res['orgaos']} órgão(s). Gestor preservado.")


def op_apagar_escolhendo():
    with Session() as s:
        usuarios = s.query(Usuario).order_by(Usuario.id).all()
        if not usuarios:
            print("\n  Nenhum usuário no banco. Nada a preservar.")
            return
        print("\n  Usuários cadastrados:")
        for u in usuarios:
            marcador = " (gestor)" if u.cpf == GESTOR_CPF else ""
            print(f"    id={u.id}  {u.nome}  CPF={u.cpf}{marcador}")
        entrada = input(
            "\n  CPFs a preservar (separados por vírgula; ENTER para preservar só o gestor): "
        ).strip()
        if entrada:
            cpfs = [c.strip() for c in entrada.split(",") if c.strip()]
        else:
            cpfs = [GESTOR_CPF]
        if GESTOR_CPF not in cpfs:
            cpfs.append(GESTOR_CPF)
        res = apagar_dados(s, preservar_cpfs=cpfs)
    print(f"\n  [OK] Apagados: {res['registros']} registro(s), "
          f"{res['usuarios']} usuário(s), {res['jornadas']} jornada(s), "
          f"{res['orgaos']} órgão(s). Preservados: {', '.join(cpfs)}.")


def op_listar():
    with Session() as s:
        listar(s)


def main():
    while True:
        menu()
        escolha = input("  Escolha: ").strip()
        if escolha == "0":
            print("  Saindo.")
            return
        elif escolha == "1":
            op_inserir_tudo()
        elif escolha == "2":
            op_inserir_orgao()
        elif escolha == "3":
            op_apagar_preservando_gestor()
        elif escolha == "4":
            op_apagar_escolhendo()
        elif escolha == "5":
            op_listar()
        else:
            print("  Opção inválida.")


if __name__ == "__main__":
    main()