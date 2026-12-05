import os
import uuid
from datetime import date, datetime, timezone
import streamlit as st
from supabase import Client, create_client

SETORES_HOSPITALARES_PADRAO = [
    "Cardiologia",
    "UTI Cardiológica",
    "Clínica Médica",
    "Clínica Cirúrgica",
    "Neurologia",
    "Nefrologia",
    "Pneumologia",
    "Gastroenterologia",
    "Geriatria",
    "Ortopedia",
    "UTI Geral",
    "Pronto-Socorro / Emergência",
]


def _obter_credenciais_supabase() -> tuple[str, str]:
    url = os.getenv("SUPABASE_URL", "")
    key = os.getenv("SUPABASE_KEY", "")
    if not url or not key:
        try:
            url = url or st.secrets.get("SUPABASE_URL", "")
            key = key or st.secrets.get("SUPABASE_KEY", "")
        except Exception:
            pass
    return url.strip(), key.strip()


def supabase_configurado() -> bool:
    url, key = _obter_credenciais_supabase()
    return bool(url and key)


def get_supabase_client() -> Client | None:
    if not supabase_configurado():
        return None
    if "_sb_client" not in st.session_state:
        url, key = _obter_credenciais_supabase()
        st.session_state["_sb_client"] = create_client(url, key)

    client: Client = st.session_state["_sb_client"]
    access = st.session_state.get("sb_access_token")
    refresh = st.session_state.get("sb_refresh_token")
    if access and refresh:
        try:
            client.auth.set_session(access, refresh)
        except Exception:
            pass
    return client


def usuario_logado() -> dict | None:
    return st.session_state.get("sb_user")


def usando_modo_sem_login() -> bool:
    return bool(st.session_state.get("modo_leitos_local")) and not usuario_logado()


def ativar_modo_sem_login():
    st.session_state["modo_leitos_local"] = True
    st.session_state.setdefault("pacientes_locais", [])


def sair_modo_sem_login():
    st.session_state.pop("modo_leitos_local", None)
    st.session_state.pop("paciente_ativo_ev", None)


def fazer_login(email: str, senha: str) -> tuple[bool, str]:
    client = get_supabase_client()
    if not client:
        return False, "Supabase não configurado nos Secrets."
    try:
        resp = client.auth.sign_in_with_password({"email": email.strip(), "password": senha})
        if resp.user and resp.session:
            st.session_state["sb_user"] = {"id": resp.user.id, "email": resp.user.email}
            st.session_state["sb_access_token"] = resp.session.access_token
            st.session_state["sb_refresh_token"] = resp.session.refresh_token
            st.session_state.pop("modo_leitos_local", None)
            return True, "Login realizado com sucesso!"
        return False, "E-mail ou senha incorretos."
    except Exception as e:
        return False, f"Erro no login: {e}"


def criar_conta(email: str, senha: str) -> tuple[bool, str]:
    client = get_supabase_client()
    if not client:
        return False, "Supabase não configurado nos Secrets."
    try:
        resp = client.auth.sign_up({"email": email.strip(), "password": senha})
        if resp.user and resp.session:
            st.session_state["sb_user"] = {"id": resp.user.id, "email": resp.user.email}
            st.session_state["sb_access_token"] = resp.session.access_token
            st.session_state["sb_refresh_token"] = resp.session.refresh_token
            st.session_state.pop("modo_leitos_local", None)
            return True, "Conta criada e conectada!"
        if resp.user:
            return True, "Conta criada! Verifique seu e-mail para confirmar e depois faça login."
        return False, "Não foi possível criar a conta."
    except Exception as e:
        return False, f"Erro ao cadastrar: {e}"


def fazer_logout():
    client = get_supabase_client()
    if client:
        try:
            client.auth.sign_out()
        except Exception:
            pass
    for k in ("sb_user", "sb_access_token", "sb_refresh_token", "_sb_client", "paciente_ativo_ev"):
        st.session_state.pop(k, None)


def listar_pacientes(status: str = "Internado", enfermaria: str = "Todas") -> list[dict]:
    if usando_modo_sem_login():
        lista = st.session_state.get("pacientes_locais", [])
        filtrada = [p for p in lista if p.get("status") == status]
        if enfermaria != "Todas":
            filtrada = [p for p in filtrada if p.get("enfermaria") == enfermaria]
        return sorted(filtrada, key=lambda x: x.get("leito", ""))

    client = get_supabase_client()
    user = usuario_logado()
    if not client or not user:
        return []
    q = (
        client.table("pacientes")
        .select("*")
        .eq("user_id", user["id"])
        .eq("status", status)
        .order("leito")
    )
    if enfermaria != "Todas":
        q = q.eq("enfermaria", enfermaria)
    return q.execute().data or []


def salvar_paciente(dados: dict, paciente_id: str | None = None) -> dict:
    registro = {
        "leito": (dados.get("leito") or "").strip().upper(),
        "identificacao": (dados.get("identificacao") or "").strip(),
        "prontuario": (dados.get("prontuario") or "").strip(),
        "enfermaria": (dados.get("enfermaria") or "Clínica Médica").strip(),
        "data_admissao": (
            dados["data_admissao"].isoformat()
            if isinstance(dados.get("data_admissao"), date)
            else dados.get("data_admissao")
        ),
        "status": dados.get("status") or "Internado",
        "ultima_evolucao": (dados.get("ultima_evolucao") or "").strip(),
        "prescricao_vigente": (dados.get("prescricao_vigente") or "").strip(),
        "exames_recentes": (dados.get("exames_recentes") or "").strip(),
        "pendencias": (dados.get("pendencias") or "").strip(),
        "updated_at": datetime.now(timezone.utc).isoformat(),
    }

    if usando_modo_sem_login():
        lista = st.session_state.setdefault("pacientes_locais", [])
        if paciente_id:
            for item in lista:
                if item["id"] == paciente_id:
                    item.update(registro)
                    return item
        registro["id"] = str(uuid.uuid4())
        lista.append(registro)
        return registro

    client = get_supabase_client()
    user = usuario_logado()
    if not client or not user:
        raise RuntimeError("Faça login ou clique em 'Usar agora sem criar conta'.")

    registro["user_id"] = user["id"]
    if paciente_id:
        res = (
            client.table("pacientes")
            .update(registro)
            .eq("id", paciente_id)
            .eq("user_id", user["id"])
            .execute()
        )
    else:
        res = client.table("pacientes").insert(registro).execute()
    return (res.data or [registro])[0]


def atualizar_campos_paciente(paciente_id: str, campos: dict):
    campos_limpos = {k: v for k, v in campos.items() if v is not None}
    campos_limpos["updated_at"] = datetime.now(timezone.utc).isoformat()

    if usando_modo_sem_login():
        for item in st.session_state.get("pacientes_locais", []):
            if item["id"] == paciente_id:
                item.update(campos_limpos)
        return

    client = get_supabase_client()
    user = usuario_logado()
    if not client or not user:
        return
    client.table("pacientes").update(campos_limpos).eq("id", paciente_id).eq("user_id", user["id"]).execute()


def atualizar_evolucao_paciente(paciente_id: str, nova_evolucao: str):
    atualizar_campos_paciente(paciente_id, {"ultima_evolucao": nova_evolucao.strip()})


def alterar_status_paciente(paciente_id: str, novo_status: str):
    atualizar_campos_paciente(paciente_id, {"status": novo_status})


def excluir_paciente(paciente_id: str):
    if usando_modo_sem_login():
        lista = st.session_state.get("pacientes_locais", [])
        st.session_state["pacientes_locais"] = [p for p in lista if p["id"] != paciente_id]
        return

    client = get_supabase_client()
    user = usuario_logado()
    if not client or not user:
        return
    client.table("pacientes").delete().eq("id", paciente_id).eq("user_id", user["id"]).execute()


def montar_contexto_completo_paciente(pac: dict, rascunho_meio_termo: str = "") -> str:
    blocos = []
    cab = f"SETOR/ENFERMARIA: {pac.get('enfermaria', '')} | LEITO: {pac.get('leito', '')}"
    if pac.get("prontuario"):
        cab += f" | PRONTUARIO: {pac['prontuario']}"
    if pac.get("identificacao"):
        cab += f" | ID/INICIAIS: {pac['identificacao']}"
    if pac.get("data_admissao"):
        try:
            dt = date.fromisoformat(str(pac["data_admissao"])[:10])
            cab += f" | ADMISSAO EM {dt.strftime('%d/%m/%Y')}"
        except ValueError:
            pass
    blocos.append(cab)

    if pac.get("ultima_evolucao"):
        blocos.append(f"--- ULTIMA EVOLUCAO SALVA ---\n{pac['ultima_evolucao']}")
    if rascunho_meio_termo.strip():
        blocos.append(f"--- EVOLUCAO INTERMEDIARIA / ATUALIZACOES DO DIA (MEIO-TERMO) ---\n{rascunho_meio_termo.strip()}")
    if pac.get("prescricao_vigente"):
        blocos.append(f"--- PRESCRICAO VIGENTE ---\n{pac['prescricao_vigente']}")
    if pac.get("exames_recentes"):
        blocos.append(f"--- EXAMES RECENTES ---\n{pac['exames_recentes']}")
    if pac.get("pendencias"):
        blocos.append(f"--- PENDENCIAS ANTERIORES ---\n{pac['pendencias']}")
    return "\n\n".join(blocos)
