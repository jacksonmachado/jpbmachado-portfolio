from __future__ import annotations

import json
import re
import shutil
import subprocess
from datetime import date, datetime, timedelta
from pathlib import Path

import altair as alt
import pandas as pd
import streamlit as st

import Cobranca as core


core.initialize()
saved_logo = core.get_setting("logo_path")
saved_logo_path = Path(saved_logo) if saved_logo else None
page_icon = str(saved_logo_path) if saved_logo_path and saved_logo_path.is_file() else "💼"
st.set_page_config(page_title="Gestão de cobranças", page_icon=page_icon, layout="wide")
core.export_backup()

company_name = core.get_setting("company_name")
logo_setting = core.get_setting("logo_path")
logo_path = Path(logo_setting) if logo_setting else None
brand_color = core.get_setting("brand_color")
if not re.fullmatch(r"#[0-9A-Fa-f]{6}", str(brand_color)):
    brand_color = "#2563EB"
ui_theme = core.get_setting("ui_theme")
ui_font_size = core.get_setting("ui_font_size")
theme_rules = {
    "Claro": "",
    "Escuro": ".stApp { background:#111827; color:#F9FAFB; } [data-testid='stSidebar'] { background:#1F2937; } [data-testid='stMarkdownContainer'], label, [data-testid='stMetricLabel'], [data-testid='stMetricValue'] { color:#F9FAFB; }",
    "Alto contraste": ".stApp { background:#000; color:#FFF; } [data-testid='stSidebar'] { background:#000; border-right:2px solid #FFF; } [data-testid='stMarkdownContainer'], label, [data-testid='stMetricLabel'], [data-testid='stMetricValue'] { color:#FFF; } .stButton > button { color:#000; background:#FFEB3B; border:2px solid #FFF; font-weight:700; }",
}
font_sizes = {"Padrão": "16px", "Grande": "18px", "Muito grande": "20px"}
font_size = font_sizes.get(ui_font_size, font_sizes["Padrão"])
primary_button_style = "" if ui_theme == "Alto contraste" else f".stButton > button[kind='primary'] {{ background-color: {brand_color}; border-color: {brand_color}; }}"
field_style = f"""
div[data-baseweb="input"] > div,
div[data-baseweb="textarea"] > div,
div[data-baseweb="select"] > div,
div[data-testid="stNumberInput"] input,
div[data-testid="stDateInput"] input,
div[data-testid="stFileUploader"] section {{
    border: 1px solid #6B7280 !important;
    border-radius: 6px !important;
}}
div[data-baseweb="input"]:focus-within > div,
div[data-baseweb="textarea"]:focus-within > div,
div[data-baseweb="select"]:focus-within > div,
div[data-testid="stNumberInput"]:focus-within input,
div[data-testid="stDateInput"]:focus-within input {{
    border: 2px solid {brand_color} !important;
    box-shadow: 0 0 0 2px {brand_color}33 !important;
}}
"""
st.markdown(
    f"<style>:root {{ --primary-color: {brand_color}; }} html {{ font-size:{font_size}; }} {theme_rules.get(ui_theme, '')} {primary_button_style} {field_style}</style>",
    unsafe_allow_html=True,
)


def notify(message: str) -> None:
    """Guarda a mensagem para mostrar no topo depois de recarregar a tela."""
    st.session_state["status_message"] = message


MONEY_COLUMNS = {"Principal", "Multa", "Juros", "Desconto", "Total acordado", "Entrada"}
DATE_PREFIXES = ("Vencimento", "Data d", "Suspensa até", "Importado em", "Primeira identificação", "Última identificação")


def date_label(value: object) -> str:
    try:
        return date.fromisoformat(str(value)[:10]).strftime("%d/%m/%Y")
    except ValueError:
        return str(value)


def show_table(frame: pd.DataFrame, **options: object) -> None:
    """Mostra a tabela com valores (R$ 1.234,56) e datas (31/12/2026) no formato brasileiro."""
    formats = {}
    for column in map(str, frame.columns):
        if column in MONEY_COLUMNS or column.startswith(("Valor", "Saldo")) or "(R$)" in column:
            formats[column] = core.currency_label
        elif column.startswith(DATE_PREFIXES):
            formats[column] = date_label
    st.dataframe(frame.reset_index(drop=True).style.format(formats, na_rep="") if formats else frame, **options)


def money_axis() -> alt.Axis:
    """Eixo com ponto nos milhares (10.000)."""
    return alt.Axis(title=None, labelExpr="replace(format(datum.value, ',.0f'), /,/g, '.')")


def show_bars(frame: pd.DataFrame, label: str, value: str, height: int = 320) -> None:
    """Barras na mesma ordem das linhas da tabela."""
    data = pd.DataFrame({"rotulo": frame[label].astype(str), "valor": frame[value].astype(float)})
    data["texto"] = data["valor"].map(core.currency_label)
    chart = alt.Chart(data).mark_bar(color=brand_color).encode(
        x=alt.X("rotulo:N", sort=None, title=None, axis=alt.Axis(labelAngle=-40, labelLimit=170)),
        y=alt.Y("valor:Q", axis=money_axis()),
        tooltip=[alt.Tooltip("rotulo:N", title=label), alt.Tooltip("texto:N", title=value)],
    ).properties(height=height)
    st.altair_chart(chart, use_container_width=True)


def show_lines(frame: pd.DataFrame, height: int = 320) -> None:
    """Uma linha para cada coluna, com o índice no eixo horizontal."""
    data = frame.rename_axis("periodo").reset_index().melt("periodo", var_name="serie", value_name="valor")
    data["periodo"] = data["periodo"].astype(str)
    data["texto"] = data["valor"].map(core.currency_label)
    chart = alt.Chart(data).mark_line(point=True).encode(
        x=alt.X("periodo:N", sort=None, title=None),
        y=alt.Y("valor:Q", axis=money_axis()),
        color=alt.Color("serie:N", title=None, legend=alt.Legend(orient="bottom")),
        tooltip=[alt.Tooltip("periodo:N", title="Período"), alt.Tooltip("serie:N", title="Tipo"), alt.Tooltip("texto:N", title="Valor")],
    ).properties(height=height)
    st.altair_chart(chart, use_container_width=True)


def render_document_email_controls(
    kind: str,
    customer: str,
    default_recipients: str,
    attachment_name: str,
    attachment_bytes: bytes,
    context: dict[str, str],
    key_prefix: str,
) -> None:
    label = "proposta" if kind == "proposta" else "termo de acordo"
    st.markdown(f"**Enviar {label} por e-mail**")
    recipients = st.text_input(
        "Destinatário(s) — separe vários por ;",
        value=default_recipients,
        key=f"{key_prefix}_recipients",
    )
    try:
        message = core.create_document_email(
            kind, customer, recipients, context, attachment_name, attachment_bytes,
        )
    except ValueError as error:
        st.warning(str(error))
        return
    st.text_input("Assunto do e-mail", value=message["Subject"], disabled=True, key=f"{key_prefix}_subject_preview")
    body = message.get_body(preferencelist=("plain",)).get_content()
    st.text_area("Prévia do e-mail", value=body, height=150, disabled=True, key=f"{key_prefix}_body_preview")
    email_cols = st.columns(3)
    if email_cols[0].button(f"Abrir no Outlook com PDF anexado", key=f"{key_prefix}_outlook"):
        try:
            core.open_outlook_draft(message)
            st.success("Rascunho aberto no Outlook com o PDF anexado. Revise destinatário e mensagem antes de enviar.")
        except (RuntimeError, OSError, subprocess.SubprocessError) as error:
            st.error(f"Não foi possível abrir no Outlook: {error}")
    if email_cols[1].button("Abrir no Thunderbird com PDF anexado", key=f"{key_prefix}_thunderbird"):
        try:
            core.open_thunderbird_draft(message)
            st.success("Rascunho aberto no Thunderbird com o PDF anexado. Revise destinatário e mensagem antes de enviar.")
        except (RuntimeError, OSError, subprocess.SubprocessError) as error:
            st.error(f"Não foi possível abrir no Thunderbird: {error}")
    safe_name = re.sub(r"[^A-Za-z0-9._-]+", "_", customer).strip("_") or "cliente"
    email_cols[2].download_button(
        "Baixar .eml com PDF anexado", data=message.as_bytes(),
        file_name=f"{kind}_{safe_name}.eml", mime="message/rfc822", key=f"{key_prefix}_eml",
    )

with st.sidebar:
    if logo_path and logo_path.is_file():
        st.image(str(logo_path), use_container_width=True)
    st.markdown(f"**{company_name}**")
    if st.button("⚙️ Configurações", use_container_width=True):
        st.session_state["show_settings"] = True
        st.rerun()

if st.session_state.get("show_settings", False):
    with st.sidebar:
        if st.button("← Voltar ao sistema", use_container_width=True):
            st.session_state["show_settings"] = False
            st.rerun()

    st.title("Configurações")
    st.caption("Personalize a identidade visual e os caminhos e prazos usados pela equipe.")
    config_message = st.session_state.pop("config_message", None)
    if config_message:
        st.success(config_message)
    current_company = core.get_setting("company_name")
    current_backup_dir = core.get_setting("backup_dir")
    current_intervals = list(core.get_setting("email_intervals"))
    while len(current_intervals) < 4:
        current_intervals.append([0, 2, 4, 5][len(current_intervals)])
    current_negotiation_threshold = int(core.get_setting("negotiation_threshold_days"))
    current_rates = core.charge_rates()
    current_color = core.get_setting("brand_color")
    current_signature_text = core.get_setting("email_signature_text")
    current_signature_image = core.get_setting("email_signature_image")
    current_theme = core.get_setting("ui_theme")
    current_font_size = core.get_setting("ui_font_size")
    with st.container(border=True):
        st.subheader("Identidade visual")
        company_input = st.text_input("Nome da empresa exibido no sistema", value=current_company, key="config_company_name")
        visual_cols = st.columns([2, 1])
        with visual_cols[0]:
            logo_upload = st.file_uploader("Selecionar logo (PNG, JPG ou WEBP)", type=["png", "jpg", "jpeg", "webp"], key="config_logo_upload")
            if logo_upload:
                st.image(logo_upload.getvalue(), caption="Prévia da nova logo", width=260)
            elif logo_path and logo_path.is_file():
                st.image(str(logo_path), caption="Logo atual", width=260)
            else:
                st.info("Nenhuma logo selecionada.")
        with visual_cols[1]:
            color_input = st.color_picker("Cor de destaque", value=current_color if re.fullmatch(r"#[0-9A-Fa-f]{6}", str(current_color)) else "#2563EB", key="config_brand_color")
    with st.container(border=True):
        st.subheader("Dados da empresa")
        st.caption("Os campos preenchidos serão acrescentados ao final dos novos e-mails de cobrança.")
        company_cols = st.columns(2)
        company_legal_name_input = company_cols[0].text_input("Nome empresarial / Razão social", value=core.get_setting("company_legal_name"), key="config_company_legal_name")
        company_cnpj_input = company_cols[1].text_input("CNPJ", value=core.get_setting("company_cnpj"), key="config_company_cnpj")
        company_phone_input = company_cols[0].text_input("Telefone", value=core.get_setting("company_phone"), key="config_company_phone")
        company_email_input = company_cols[1].text_input("E-mail de contato", value=core.get_setting("company_email"), key="config_company_email")
        company_address_input = st.text_area("Endereço", value=core.get_setting("company_address"), height=80, key="config_company_address")
    with st.container(border=True):
        st.subheader("Assinatura dos e-mails")
        signature_text_input = st.text_area(
            "Texto da assinatura",
            value=current_signature_text,
            height=130,
            help="Este texto e os dados da empresa serão acrescentados ao final dos novos e-mails de cobrança.",
            key="config_email_signature_text",
        )
        signature_upload = st.file_uploader("Imagem da assinatura (PNG ou JPG)", type=["png", "jpg", "jpeg"], key="config_email_signature_image")
        if signature_upload:
            st.image(signature_upload.getvalue(), caption="Prévia da imagem da assinatura", width=320)
        elif current_signature_image and Path(current_signature_image).is_file():
            st.image(current_signature_image, caption="Imagem atual da assinatura", width=320)
        else:
            st.caption("Sem imagem de assinatura. Os e-mails continuarão usando o texto configurado.")
    with st.container(border=True):
        st.subheader("Acessibilidade visual")
        access_cols = st.columns(2)
        theme_options = ["Claro", "Escuro", "Alto contraste"]
        font_options = ["Padrão", "Grande", "Muito grande"]
        theme_input = access_cols[0].selectbox("Tema", theme_options, index=theme_options.index(current_theme) if current_theme in theme_options else 0, key="config_ui_theme")
        font_size_input = access_cols[1].selectbox("Tamanho do texto", font_options, index=font_options.index(current_font_size) if current_font_size in font_options else 0, key="config_ui_font_size")
    with st.container(border=True):
        st.subheader("Operação")
        backup_input = st.text_input("Pasta dos backups Excel", value=current_backup_dir, help="Pode ser uma pasta local, OneDrive ou pasta de rede compartilhada.", key="config_backup_dir")
        st.markdown("**Cadência dos e-mails (dias após o vencimento)**")
        interval_cols = st.columns(4)
        interval_inputs = [
            interval_cols[0].number_input("1º e-mail", min_value=0, max_value=365, value=int(current_intervals[0]), key="config_interval_1"),
            interval_cols[1].number_input("2º e-mail", min_value=0, max_value=365, value=int(current_intervals[1]), key="config_interval_2"),
            interval_cols[2].number_input("3º e-mail", min_value=0, max_value=365, value=int(current_intervals[2]), key="config_interval_3"),
            interval_cols[3].number_input("4º e-mail", min_value=0, max_value=365, value=int(current_intervals[3]), key="config_interval_4"),
        ]
        negotiation_threshold_input = st.number_input(
            "Dias de atraso para entrar na fase de negociação",
            min_value=0,
            max_value=3650,
            value=current_negotiation_threshold,
            step=1,
            help="O cliente ficará elegível quando tiver ao menos um boleto com mais dias de atraso do que o limite configurado.",
            key="config_negotiation_threshold_days",
        )
        st.markdown("**Multa e juros por atraso**")
        rate_cols = st.columns(2)
        fine_input = rate_cols[0].number_input("Multa (%)", min_value=0.0, max_value=100.0, value=current_rates["fine_percent"], step=0.1, format="%.2f", key="config_fine_percent")
        interest_input = rate_cols[1].number_input("Juros ao dia (%)", min_value=0.0, max_value=100.0, value=current_rates["interest_percent"], step=0.01, format="%.3f", key="config_interest_daily_percent")
        st.caption("Use as taxas impressas no boleto. A mudança vale para novas propostas e acordos; os acordos já registrados mantêm as taxas com que foram feitos.")
        st.info("O alerta para início do processo de negativação continua sendo calculado automaticamente a partir de 5 dias do vencimento.")
    save_col, remove_col = st.columns(2)
    if save_col.button("Salvar configurações", type="primary"):
        try:
            backup_path = Path(backup_input).expanduser()
            if not backup_path.is_absolute():
                backup_path = (core.BASE_DIR / backup_path).resolve()
            backup_path.mkdir(parents=True, exist_ok=True)
            if logo_upload:
                extension = Path(logo_upload.name).suffix.lower()
                if extension == ".jpeg":
                    extension = ".jpg"
                branding_dir = core.DATA_DIR / "branding"
                branding_dir.mkdir(parents=True, exist_ok=True)
                stored_logo = branding_dir / f"logo{extension}"
                stored_logo.write_bytes(logo_upload.getvalue())
                core.set_setting("logo_path", str(stored_logo))
            if signature_upload:
                extension = Path(signature_upload.name).suffix.lower()
                if extension == ".jpeg":
                    extension = ".jpg"
                branding_dir = core.DATA_DIR / "branding"
                branding_dir.mkdir(parents=True, exist_ok=True)
                stored_signature = branding_dir / f"signature{extension}"
                stored_signature.write_bytes(signature_upload.getvalue())
                core.set_setting("email_signature_image", str(stored_signature))
            core.set_setting("company_name", company_input.strip() or "Sua empresa")
            core.set_setting("brand_color", color_input)
            core.set_setting("company_cnpj", company_cnpj_input.strip())
            core.set_setting("company_legal_name", company_legal_name_input.strip())
            core.set_setting("company_phone", company_phone_input.strip())
            core.set_setting("company_address", company_address_input.strip())
            core.set_setting("company_email", company_email_input.strip())
            core.set_setting("email_signature_text", signature_text_input.strip())
            core.set_setting("ui_theme", theme_input)
            core.set_setting("ui_font_size", font_size_input)
            core.set_setting("backup_dir", str(backup_path))
            core.set_setting("email_intervals", interval_inputs)
            core.set_setting("negotiation_threshold_days", int(negotiation_threshold_input))
            core.set_setting("fine_percent", float(fine_input))
            core.set_setting("interest_daily_percent", float(interest_input))
            core.export_backup()
            st.session_state["config_message"] = "Configurações salvas."
            st.rerun()
        except OSError as error:
            st.error(f"Não foi possível salvar as configurações ou acessar a pasta de backup: {error}")
    remove_logo_clicked = remove_col.button("Remover logo")
    remove_signature_clicked = remove_col.button("Remover imagem da assinatura")
    if remove_logo_clicked:
        try:
            if logo_path and logo_path.exists():
                branding_dir = (core.DATA_DIR / "branding").resolve()
                if logo_path.resolve().parent == branding_dir:
                    logo_path.unlink()
            core.set_setting("logo_path", "")
            st.session_state["config_message"] = "Logo removida."
            st.rerun()
        except OSError as error:
            st.error(f"Não foi possível remover a logo: {error}")
    if remove_signature_clicked:
        try:
            signature_path = Path(current_signature_image) if current_signature_image else None
            if signature_path and signature_path.exists():
                branding_dir = (core.DATA_DIR / "branding").resolve()
                if signature_path.resolve().parent == branding_dir:
                    signature_path.unlink()
            core.set_setting("email_signature_image", "")
            st.session_state["config_message"] = "Imagem da assinatura removida."
            st.rerun()
        except OSError as error:
            st.error(f"Não foi possível remover a imagem da assinatura: {error}")
    st.stop()

if logo_path and logo_path.is_file():
    title_cols = st.columns([1, 5])
    with title_cols[0]:
        st.image(str(logo_path), width=120)
    with title_cols[1]:
        st.title(company_name)
        st.caption("Importe relatórios do ERP, acompanhe os atrasos e registre contatos e negociações.")
else:
    st.title(company_name)
    st.caption("Importe relatórios do ERP, acompanhe os atrasos e registre contatos e negociações.")

status_message = st.session_state.pop("status_message", None)
if status_message:
    st.success(status_message)

tab_dashboard, tab_indicators, tab_reports, tab_import, tab_emails, tab_consolidated, tab_negotiation, tab_tracking, tab_history, tab_templates = st.tabs(
    ["Painel", "Indicadores", "Relatórios", "Importar relatório ERP", "Cobranças por e-mail", "E-mail consolidado", "Negociação", "Acordos e parcelas", "Histórico e backup", "Modelos e etapas"]
)


def period_filter(prefix: str) -> tuple[str, int | None, int | None]:
    period_options = ["Todos", "Mensal", "Anual"]
    filter_cols = st.columns([1, 1, 1])
    with filter_cols[0]:
        selected = st.selectbox("Período", period_options, key=f"{prefix}_period")
    if selected == "Todos":
        return selected, None, None
    year_options = list(range(date.today().year + 2, max(date.today().year - 20, 1999), -1))
    with filter_cols[1]:
        year = st.selectbox("Ano", year_options, index=year_options.index(date.today().year), key=f"{prefix}_year")
    month = None
    if selected == "Mensal":
        month_names = ["Janeiro", "Fevereiro", "Março", "Abril", "Maio", "Junho", "Julho", "Agosto", "Setembro", "Outubro", "Novembro", "Dezembro"]
        with filter_cols[2]:
            month = st.selectbox("Mês", range(1, 13), index=date.today().month - 1, format_func=lambda value: month_names[value - 1], key=f"{prefix}_month")
    return selected, year, month

with tab_dashboard:
    frame = core.invoices_frame()
    open_frame = frame[frame["status"] == "Aberto"] if not frame.empty else frame
    all_agreements = core.negotiations_frame()
    active_agreements = all_agreements[all_agreements["agreement_status"] == "Ativo"]
    st.subheader("Tarefas de hoje")
    today_iso = date.today().isoformat()
    negotiation_threshold = int(core.get_setting("negotiation_threshold_days"))
    overdue_open = open_frame[open_frame["dias_atraso"] > 0].copy() if not open_frame.empty else open_frame.copy()
    deferred_active = (
        open_frame[open_frame["collection_deferred_until"].fillna("").astype(str) >= today_iso].copy()
        if not open_frame.empty else open_frame.copy()
    )
    if not overdue_open.empty:
        sent_today = overdue_open[overdue_open["last_contact"].fillna("").astype(str).str[:10] == today_iso].copy()
        email_candidates = overdue_open[
            (overdue_open["email_count"] < 4)
            & (overdue_open["last_contact"].fillna("").astype(str).str[:10] != today_iso)
            & (overdue_open["collection_deferred_until"].fillna("").astype(str) < today_iso)
        ]
        email_due_numbers = [invoice for invoice in email_candidates["invoice_number"] if core.contact_due(invoice)]
        email_due = email_candidates[email_candidates["invoice_number"].isin(email_due_numbers)].copy()
    else:
        sent_today = overdue_open.copy()
        email_due = overdue_open.copy()
    negotiation_candidates = core.negotiation_candidates()
    negotiation_summary = (
        negotiation_candidates.groupby("customer", as_index=False)
        .agg(Boletos_vencidos=("invoice_number", "count"), Maior_atraso=("dias_atraso", "max"), Valor_total=("amount", "sum"))
        if not negotiation_candidates.empty else pd.DataFrame(columns=["customer", "Boletos_vencidos", "Maior_atraso", "Valor_total"])
    )
    negativity_alerts = open_frame[open_frame["dias_atraso"] >= 5].copy() if not open_frame.empty else open_frame.copy()
    task_metrics = st.columns(4)
    task_metrics[0].metric("E-mails para enviar", len(email_due))
    task_metrics[1].metric("E-mails enviados hoje", len(sent_today))
    task_metrics[2].metric("Clientes para negociação", len(negotiation_summary))
    task_metrics[3].metric("Alertas de negativação", len(negativity_alerts))
    task_cols = st.columns(2)
    with task_cols[0]:
        st.markdown("**Cobranças aguardando envio**")
        if email_due.empty:
            st.caption("Nenhum e-mail está previsto para envio hoje.")
        else:
            email_due_view = email_due.rename(columns={
                "customer": "Cliente", "invoice_number": "Duplicata", "due_date": "Vencimento",
                "amount": "Valor", "dias_atraso": "Dias de atraso", "email_count": "E-mails enviados",
            })
            show_table(email_due_view[["Cliente", "Duplicata", "Vencimento", "Valor", "Dias de atraso", "E-mails enviados"]], use_container_width=True, hide_index=True)
        st.markdown("**Clientes elegíveis para negociação**")
        if negotiation_summary.empty:
            st.caption(f"Nenhum cliente tem boleto com mais de {negotiation_threshold} dias de atraso.")
        else:
            negotiation_view = negotiation_summary.rename(columns={
                "customer": "Cliente", "Boletos_vencidos": "Boletos vencidos",
                "Maior_atraso": "Maior atraso (dias)", "Valor_total": "Valor total",
            })
            show_table(negotiation_view, use_container_width=True, hide_index=True)
    with task_cols[1]:
        st.markdown("**E-mails registrados hoje**")
        if sent_today.empty:
            st.caption("Nenhum envio registrado hoje.")
        else:
            sent_view = sent_today.rename(columns={
                "customer": "Cliente", "invoice_number": "Duplicata", "email_count": "E-mails enviados",
            })
            show_table(sent_view[["Cliente", "Duplicata", "E-mails enviados"]], use_container_width=True, hide_index=True)
        st.markdown("**Boletos com alerta de negativação**")
        if negativity_alerts.empty:
            st.caption("Nenhum boleto atingiu cinco dias de atraso.")
        else:
            alerts_view = negativity_alerts.rename(columns={
                "customer": "Cliente", "invoice_number": "Duplicata", "dias_atraso": "Dias de atraso",
                "due_date": "Vencimento", "amount": "Valor",
            })
            show_table(alerts_view[["Cliente", "Duplicata", "Vencimento", "Valor", "Dias de atraso"]], use_container_width=True, hide_index=True)
        st.markdown("**Cobranças prorrogadas**")
        if deferred_active.empty:
            st.caption("Nenhuma cobrança está prorrogada neste momento.")
        else:
            deferred_view = deferred_active.rename(columns={
                "customer": "Cliente", "source_invoice_number": "Duplicata", "due_date": "Vencimento original",
                "amount": "Valor", "collection_deferred_until": "Suspensa até (inclusive)",
            })
            show_table(
                deferred_view[["Cliente", "Duplicata", "Vencimento original", "Valor", "Suspensa até (inclusive)"]],
                use_container_width=True, hide_index=True,
            )
    st.divider()
    c1, c2, c3, c4 = st.columns(4)
    c1.metric("Duplicatas em aberto", len(open_frame))
    c2.metric("Valor em aberto", core.currency_label(open_frame["amount"].sum()) if not open_frame.empty else "R$ 0,00")
    c3.metric("Com alerta de negativação", int((open_frame["dias_atraso"] >= 5).sum()) if not open_frame.empty else 0)
    c4.metric("Em acordo", int(active_agreements["customer_name"].nunique()) if not active_agreements.empty else 0)
    if frame.empty:
        st.info("Importe o primeiro relatório do ERP para começar.")
    else:
        visible = frame.rename(columns={"invoice_number": "Duplicata", "customer": "Cliente", "customer_code": "Código da empresa", "emp_code": "EMP", "amount": "Valor", "due_date": "Vencimento", "status": "Situação", "dias_atraso": "Dias de atraso", "email_count": "E-mails enviados", "email": "E-mail", "negativacao": "Alerta"})
        visible["Duplicata"] = frame["source_invoice_number"].fillna(frame["invoice_number"])
        show_table(visible[["Cliente", "Código da empresa", "EMP", "Duplicata", "Valor", "Vencimento", "Situação", "Dias de atraso", "E-mails enviados", "E-mail", "Alerta"]], use_container_width=True, hide_index=True)


with tab_indicators:
    st.subheader("Indicadores de cobrança e recuperação")
    indicator_period, indicator_year, indicator_month = period_filter("indicators")
    indicator_filter_label = "Todos os períodos" if indicator_period == "Todos" else f"{indicator_month:02d}/{indicator_year}" if indicator_period == "Mensal" else str(indicator_year)
    st.caption(f"Período aplicado: {indicator_filter_label}")
    indicators = core.financial_indicators(period=indicator_period, year=indicator_year, month=indicator_month)

    metric_cols = [*st.columns(3), *st.columns(3)]
    metric_cols[0].metric("Boletos vencidos em aberto", core.currency_label(indicators["overdue_open"]))
    metric_cols[1].metric("Boletos vencidos pagos", core.currency_label(indicators["overdue_paid"]))
    metric_cols[2].metric("Valor total negociado", core.currency_label(indicators["agreement_total"]))
    metric_cols[3].metric("Parcelas de acordo pagas", core.currency_label(indicators["agreement_paid"]))
    metric_cols[4].metric("Parcelas de acordo vencidas", core.currency_label(indicators["agreement_overdue"]))
    metric_cols[5].metric("Saldo de acordos quebrados", core.currency_label(indicators["broken_balance"]))
    st.caption("A filtragem usa a data de vencimento para boletos em aberto e parcelas vencidas, a data da baixa para pagamentos, a data de criação para acordos e a data da quebra para o saldo de acordos quebrados.")

    st.divider()
    aging = core.aging_summary(period=indicator_period, year=indicator_year, month=indicator_month)
    top_customers = core.top_overdue_customers(period=indicator_period, year=indicator_year, month=indicator_month)
    left, right = st.columns(2)
    with left:
        st.markdown("**Atraso por faixa**")
        show_bars(aging.reset_index(), "Faixa de atraso", "Valor (R$)")
        show_table(aging.reset_index(), use_container_width=True, hide_index=True)
    with right:
        st.markdown("**Clientes com maior valor vencido**")
        if top_customers.empty:
            st.info("Não há boletos vencidos em aberto.")
        else:
            show_bars(top_customers, "Cliente", "Valor vencido (R$)")
            show_table(top_customers, use_container_width=True, hide_index=True)

    st.divider()
    recovery_heading = "Recuperação mensal - todos os dados" if indicator_period == "Todos" else "Recuperação diária - mês selecionado" if indicator_period == "Mensal" else "Recuperação mensal - ano selecionado"
    st.markdown(f"**{recovery_heading}**")
    recovery = core.recovery_by_period(indicator_period, indicator_year, indicator_month)
    show_lines(recovery)
    st.caption("Boletos pagos são contabilizados na data da baixa: quando desapareceram do relatório completo conciliado ou quando a baixa manual foi registrada. Parcelas de acordo usam a data em que foram marcadas como pagas.")

    st.divider()
    st.markdown("**Situação dos acordos**")
    agreement_summary = core.agreement_status_summary(period=indicator_period, year=indicator_year, month=indicator_month)
    if agreement_summary.empty:
        st.info("Ainda não há acordos registrados.")
    else:
        status_left, status_right = st.columns(2)
        with status_left:
            show_bars(agreement_summary, "Situação", "Valor negociado (R$)", height=300)
        with status_right:
            show_table(
                agreement_summary,
                use_container_width=True,
                hide_index=True,
            )


with tab_reports:
    st.subheader("Relatórios de cobrança")
    st.caption("Selecione o tipo de relatório e os filtros. A tabela exibida pode ser baixada como PDF para impressão.")
    filter_cols = st.columns([2, 2])
    with filter_cols[0]:
        report_type = st.selectbox("Tipo de relatório", core.REPORT_TYPES, key="reports_type")
    with filter_cols[1]:
        customer_options = ["Todos os clientes", *core.report_customer_options()]
        report_customer = st.selectbox("Cliente", customer_options, key="reports_customer")
    report_period, report_year, report_month = period_filter("reports")
    report_period_label = "Todos os períodos" if report_period == "Todos" else f"{report_month:02d}/{report_year}" if report_period == "Mensal" else str(report_year)

    try:
        report_data = core.build_report_data(
            report_type, report_period, report_year, report_month,
            None if report_customer == "Todos os clientes" else report_customer,
        )
        count_col, total_col = st.columns(2)
        count_col.metric("Registros", len(report_data))
        total_column = {
            "Boletos em aberto": "Valor",
            "Boletos pagos": "Valor",
            "Negociações": "Total acordado",
            "Parcelas de acordos": "Valor da parcela",
            "Saldos de acordos quebrados": "Saldo remanescente",
            "Atrasos por cliente": "Valor vencido (R$)",
        "Títulos à vista (não importados)": "Valor",
        }.get(report_type)
        if total_column and total_column in report_data:
            total_col.metric("Total do relatório", core.currency_label(report_data[total_column].sum()))
        show_table(report_data, use_container_width=True, hide_index=True)
        report_period_description = f"Período: {report_period_label} | Cliente: {report_customer}"
        pdf_bytes = core.report_pdf_bytes(report_type, report_data, report_period_description)
        safe_name = re.sub(r"[^a-zA-Z0-9_-]+", "_", report_type.lower()).strip("_")
        st.download_button(
            "Baixar relatório em PDF para imprimir",
            data=pdf_bytes,
            file_name=f"relatorio_{safe_name}_{date.today().isoformat()}.pdf",
            mime="application/pdf",
            type="primary",
            key="reports_download_pdf",
        )
        if report_type == "Parcelas de acordos":
            st.caption("O filtro de período considera o vencimento da parcela; a coluna de pagamento mostra a data de quitação, quando registrada.")
        elif report_type == "Títulos à vista (não importados)":
            st.caption("Este relatório lista títulos separados por terem data de cadastro igual à data de vencimento. O período considera a última importação em que apareceram.")
        elif report_type == "Boletos em aberto" or report_type == "Atrasos por cliente":
            st.caption("O filtro de período considera o vencimento do boleto.")
        elif report_type == "Saldos de acordos quebrados":
            st.caption("Cada linha é um acordo não cumprido: o que foi pago, as parcelas que ficaram pendentes e o saldo a cobrar. O período considera a data da quebra.")
        elif report_type == "Negociações":
            st.caption("O filtro de período considera a data de criação do acordo.")
        else:
            st.caption("O filtro de período considera a data do evento registrado no histórico.")
    except (ValueError, RuntimeError, OSError) as error:
        st.error(f"Não foi possível montar o relatório: {error}")

with tab_import:
    st.subheader("Importar relatório ERP — Títulos a Receber")
    st.caption("Fluxo em duas etapas: converta o relatório de impressão do ERP em uma planilha estruturada, confira os dados e depois importe essa planilha.")
    prepare_tab, import_tab = st.tabs(["1. Preparar relatório do ERP", "2. Importar planilha estruturada"])
    with prepare_tab:
        st.markdown("**Etapa 1 — gerar uma planilha limpa para conferência**")
        erp_upload = st.file_uploader("Relatório padrão do ERP (.xls)", type=["xls"], key="erp_source_statement")
        if erp_upload:
            try:
                prepared = core.read_erp_report(erp_upload)
                st.success(f"Extração concluída: {len(prepared)} títulos encontrados.")
                show_table(prepared.head(20), use_container_width=True, hide_index=True)
                st.caption("A planilha terá uma linha por título e incluirá Cliente, Código da empresa, EMP, Duplicata, Data de cadastro, Vencimento e Valor da duplicata. Esta etapa não grava nem altera dados no sistema.")
                prepared_bytes = core.erp_report_xlsx_bytes(prepared)
                st.download_button("Baixar planilha estruturada (.xlsx)", data=prepared_bytes, file_name=f"titulos_estruturados_{date.today().isoformat()}.xlsx", mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", type="primary", key="download_prepared_erp")
            except Exception as error:
                st.error(f"Não foi possível preparar o relatório do ERP: {error}")

    with import_tab:
        st.markdown("**Etapa 2 — importar a planilha estruturada**")
        st.caption("A conciliação diária adiciona e atualiza os títulos do arquivo e, depois da sua conferência, marca como pagos os que saíram do relatório.")
        upload = st.file_uploader("Planilha estruturada (.xlsx)", type=["xlsx"], key="statement")
        if upload:
            try:
                raw = core.read_prepared_erp(upload)
                importable, cash_titles = core.split_cash_titles(raw)
                if not cash_titles.empty:
                    st.warning(f"{len(cash_titles)} título(s) com data de cadastro igual ao vencimento foram identificados como pagamentos à vista. Eles não serão importados para a carteira de cobrança.")
                    show_table(cash_titles, use_container_width=True, hide_index=True)
                mapping = {
                    "customer": "Cliente",
                    "customer_code": "Código da empresa",
                    "emp_code": "EMP",
                    "invoice": "Duplicata",
                    "due": "Vencimento",
                    "amount": "Valor da duplicata",
                }
                st.write("Prévia dos títulos extraídos")
                show_table(importable.head(10), use_container_width=True, hide_index=True)
                st.info("Campos lidos: código da empresa e nome do cliente, EMP, duplicata, DT.CAD., DT.VENC. e VR.DUPLIC. O valor usado é o original da duplicata, sem acréscimos.")
                import_mode = st.radio(
                    "Operação",
                    ["Conciliação diária", "Importar sem dar baixa"],
                    horizontal=True,
                    key="erp_import_mode",
                )
                reconcile = import_mode == "Conciliação diária"
                if reconcile:
                    st.info("Use o relatório completo, com os vencidos de todos os clientes. Títulos em aberto que não aparecerem nele serão marcados como pagos. Boletos avulsos não são afetados.")
                else:
                    st.caption("Para um arquivo incompleto, como o de um cliente só. Nenhum título ausente é marcado como pago.")
                file_hash = __import__("hashlib").sha256(upload.getvalue() + b"\0cash-date-rule-v1").hexdigest()
                reconciliation = core.preview_statement(importable, mapping, file_hash=file_hash, reconcile_missing=reconcile, ignored_frame=cash_titles)
                if reconciliation["duplicate"]:
                    st.warning("Este arquivo já foi importado hoje. Os registros não serão repetidos, mas a conciliação ainda pode ser feita com ele.")
                st.subheader("Conferência")
                paid_value = sum(item["Valor"] for item in reconciliation["paid"])
                preview_metrics = st.columns(6)
                preview_metrics[0].metric("Títulos no arquivo", len(raw))
                preview_metrics[1].metric("À vista (não importados)", len(cash_titles))
                preview_metrics[2].metric("Novos", len(reconciliation["added"]))
                preview_metrics[3].metric("Atualizados", len(reconciliation["updated"]))
                preview_metrics[4].metric("Reabertos", len(reconciliation["reopened"]))
                preview_metrics[5].metric("Ausentes a baixar", f"{len(reconciliation['paid'])} · {core.currency_label(paid_value)}" if reconcile else "Não aplicável")

                if reconciliation["awaiting_erp"]:
                    st.warning("**Acordo quitado: falta dar baixa no ERP.** Estes boletos ainda aparecem no relatório, mas já foram pagos por acordo e não voltarão para a cobrança.")
                    show_table(pd.DataFrame(reconciliation["awaiting_erp"]), use_container_width=True, hide_index=True)

                if reconcile and reconciliation["paid"]:
                    st.markdown("**Títulos ausentes que serão marcados como pagos**")
                    show_table(pd.DataFrame(reconciliation["paid"]), use_container_width=True, hide_index=True)
                elif reconcile:
                    st.info("Nenhum título aberto ficará ausente nesta conciliação.")

                with st.expander("Ver novos, atualizados e reabertos"):
                    for category, title in (("added", "Novos títulos"), ("updated", "Dados atualizados"), ("reopened", "Títulos reabertos")):
                        st.markdown(f"**{title} ({len(reconciliation[category])})**")
                        if reconciliation[category]:
                            show_table(pd.DataFrame(reconciliation[category]), use_container_width=True, hide_index=True)
                        else:
                            st.caption("Nenhum.")

                button_label = "Confirmar conciliação diária" if reconcile else "Importar sem dar baixa"
                can_import = not reconciliation["duplicate"] or reconcile
                if st.button(button_label, type="primary", key="confirm_statement_import", disabled=not can_import):
                    cash_result = core.record_cash_titles(cash_titles)
                    result = core.import_statement(importable, mapping, upload.name, file_hash=file_hash, reconcile_missing=False)
                    if reconcile:
                        reconciled = core.reconcile_statement(importable, mapping, upload.name)
                        message = f"Conciliação diária concluída: {reconciled['checked']} títulos conferidos; {result['added']} novos; {reconciled['paid']} ausentes marcados como pagos; {cash_result['excluded']} título(s) à vista separados."
                    else:
                        message = f"Importação concluída sem dar baixa: {result['added']} novos, {result['updated']} atualizados, {result['reopened']} reabertos e {cash_result['excluded']} título(s) à vista separados."
                    path = core.export_backup()
                    notify(f"{message} Backup atualizado: {path}")
                    st.rerun()
            except Exception as error:
                st.error(f"Não foi possível ler o relatório do ERP: {error}")

    with st.expander("Cadastrar boletos avulsos (sem conciliar o relatório completo)"):
        st.caption("Use para boletos recebidos por depósito ou que não constem no relatório do ERP. O cadastro avulso não marca outros boletos como pagos.")
        manual_tab, manual_file_tab = st.tabs(["Inserir manualmente", "Importar arquivo avulso"])
        with manual_tab:
            with st.form("manual_invoice_form", clear_on_submit=True):
                manual_cols = st.columns(2)
                manual_customer = manual_cols[0].text_input("Cliente", key="manual_invoice_customer")
                manual_number = manual_cols[1].text_input("Duplicata / boleto", key="manual_invoice_number")
                manual_due = manual_cols[0].date_input("Vencimento", value=date.today(), key="manual_invoice_due")
                manual_amount = manual_cols[1].number_input("Valor (R$)", min_value=0.01, step=10.0, format="%.2f", key="manual_invoice_amount")
                manual_email = st.text_input("E-mail(s) do cliente (opcional; separe por ;)", key="manual_invoice_email")
                manual_submit = st.form_submit_button("Cadastrar boleto em aberto", type="primary")
            if manual_submit:
                try:
                    one = pd.DataFrame([{"Cliente": manual_customer, "Duplicata": manual_number, "Vencimento": manual_due, "Valor": manual_amount}])
                    result = core.add_manual_invoices(one, {"customer": "Cliente", "invoice": "Duplicata", "due": "Vencimento", "amount": "Valor"}, "Cadastro manual")
                    if manual_email.strip():
                        core.update_customer_email(manual_customer.strip(), manual_email)
                    core.export_backup()
                    notify("Boleto cadastrado e incluído na carteira. Ele aparecerá na lista de e-mails quando estiver vencido.")
                    st.rerun()
                except (ValueError, TypeError) as error:
                    st.error(str(error))
        with manual_file_tab:
            manual_upload = st.file_uploader("Arquivo avulso Excel ou CSV", type=["xlsx", "xls", "csv"], key="manual_invoice_upload")
            if manual_upload:
                try:
                    manual_frame = core.read_statement(manual_upload)
                    manual_columns = list(manual_frame.columns)
                    guesses = {}
                    terms_by_key = {"customer": ["cliente", "empresa", "razão", "razao"], "invoice": ["duplicata", "boleto", "título", "titulo", "documento"], "due": ["vencimento", "venc", "data"], "amount": ["valor", "saldo", "total"]}
                    for field, terms in terms_by_key.items():
                        guesses[field] = next((column for column in manual_columns if any(term in str(column).lower() for term in terms)), manual_columns[0])
                    manual_map = {}
                    map_cols = st.columns(4)
                    for idx, (label, field) in enumerate((("Cliente", "customer"), ("Duplicata", "invoice"), ("Vencimento", "due"), ("Valor", "amount"))):
                        manual_map[field] = map_cols[idx].selectbox(label, manual_columns, index=manual_columns.index(guesses[field]), key=f"manual_file_map_{field}")
                    st.dataframe(manual_frame.head(8), use_container_width=True, hide_index=True)
                    if st.button("Cadastrar boletos do arquivo", type="primary", key="add_manual_file"):
                        result = core.add_manual_invoices(manual_frame, manual_map, manual_upload.name)
                        core.export_backup()
                        notify(f"Cadastro concluído: {result['added']} novos, {result['reopened']} reabertos, {result['unchanged']} já existentes.")
                        st.rerun()
                except (ValueError, TypeError) as error:
                    st.error(f"Não foi possível cadastrar o arquivo avulso: {error}")

    with st.expander("Dar baixa manual em boleto pago"):
        st.caption("A baixa manual prevalece sobre relatórios que ainda mostrem o boleto. Para reabrir um boleto baixado por engano, cadastre novamente os mesmos dados em Cadastro avulso.")
        current_open = core.invoices_frame()
        current_open = current_open[current_open["status"] == "Aberto"] if not current_open.empty else current_open
        if current_open.empty:
            st.caption("Não há boletos em aberto para baixa manual.")
        else:
            manual_pay_labels = {
                f"{row.source_invoice_number} · EMP {row.emp_code or '—'} · {row.customer_code or '—'} {row.customer} · venc. {date.fromisoformat(row.due_date).strftime('%d/%m/%Y')} · {core.currency_label(row.amount)}": row.invoice_number
                for row in current_open.itertuples()
            }
            pay_label = st.selectbox("Boleto pago", list(manual_pay_labels), key="manual_paid_invoice")
            pay_reason = st.text_input("Motivo da baixa", value="Pagamento por depósito confirmado", key="manual_paid_reason")
            if st.button("Marcar como pago manualmente", key="manual_paid_button"):
                try:
                    core.mark_invoice_paid_manually(manual_pay_labels[pay_label], pay_reason)
                    core.export_backup()
                    notify("Boleto marcado como pago e registrado no histórico.")
                    st.rerun()
                except ValueError as error:
                    st.error(str(error))

with tab_emails:
    st.subheader("Gerar e registrar e-mails de cobrança")
    frame = core.invoices_frame()
    open_frame = frame[frame["status"] == "Aberto"] if not frame.empty else frame
    if open_frame.empty:
        st.info("Não há duplicatas em aberto.")
    else:
        overdue = open_frame[open_frame["dias_atraso"] > 0].copy()
        available_due_months = sorted({str(value)[:7] for value in overdue["due_date"]}, reverse=True)
        month_labels = {month: f"{month[5:7]}/{month[:4]}" for month in available_due_months}
        month_options = ["Todos os meses", *[month_labels[month] for month in available_due_months]]
        selected_due_month = st.selectbox("Filtrar por mês de vencimento", month_options, key="email_due_month_filter")
        if selected_due_month != "Todos os meses":
            selected_month_key = next(month for month, label in month_labels.items() if label == selected_due_month)
            overdue = overdue[overdue["due_date"].astype(str).str.startswith(selected_month_key)]
        today_iso = date.today().isoformat()
        deferred_in_month = overdue[
            overdue["collection_deferred_until"].fillna("").astype(str) >= today_iso
        ].copy()
        sent_today = overdue[overdue["last_contact"].fillna("").astype(str).str[:10] == today_iso].copy()
        overdue = overdue[overdue["last_contact"].fillna("").astype(str).str[:10] != today_iso]
        overdue = overdue[overdue["collection_deferred_until"].fillna("").astype(str) < today_iso]
        st.subheader("Aguardando envio")
        st.caption("Duplicatas com e-mail registrado hoje aparecem na lista separada abaixo e não podem receber outro e-mail no mesmo dia.")
        if not deferred_in_month.empty:
            st.info(f"{len(deferred_in_month)} cobrança(s) prorrogada(s) ficam suspensas até o dia informado e não aparecem na fila de envio.")
        if overdue.empty:
            st.info("Não há duplicatas vencidas aguardando envio hoje.")
        else:
            labels = {
                f"{row.source_invoice_number} · EMP {row.emp_code or '—'} · {row.customer_code or '—'} {row.customer} · venc. {date.fromisoformat(row.due_date).strftime('%d/%m/%Y')} · atraso {row.dias_atraso} dia(s) · e-mails {row.email_count}/4": row.invoice_number
                for row in overdue.itertuples()
            }
            label = st.selectbox("Duplicata", list(labels))
            invoice_number = labels[label]
            selected = overdue[overdue["invoice_number"] == invoice_number].iloc[0]
            if not selected["email"]:
                st.warning("Cadastre o e-mail do cliente abaixo antes de criar a mensagem.")
            email = st.text_input("E-mail(s) do cliente (separe vários por ;)", value=selected["email"], key=f"email_{selected['customer']}")
            if st.button("Salvar e-mail do cliente"):
                try:
                    core.update_customer_email(selected["customer"], email)
                    notify("E-mail atualizado.")
                    core.export_backup()
                    st.rerun()
                except ValueError as error:
                    st.error(str(error))
            with st.expander("Prorrogar cobrança temporariamente"):
                st.caption("A data de vencimento original será mantida. A cobrança fica suspensa até a data informada e volta à fila no dia seguinte, se a duplicata continuar em aberto.")
                tomorrow = date.today() + timedelta(days=1)
                deferred_until = st.date_input(
                    "Não cobrar até (inclusive)", value=tomorrow, min_value=tomorrow,
                    key=f"defer_collection_date_{invoice_number}",
                )
                if st.button("Prorrogar cobrança", key=f"defer_collection_{invoice_number}"):
                    try:
                        core.defer_collection(invoice_number, deferred_until)
                        core.export_backup()
                        notify(f"Cobrança suspensa até {deferred_until.strftime('%d/%m/%Y')}. O vencimento original não foi alterado.")
                        st.rerun()
                    except ValueError as error:
                        st.error(str(error))
            stage = int(selected["email_count"]) + 1
            if stage <= 4:
                eligible = core.contact_due(invoice_number)
                templates = core.get_setting("templates")
                template_options = {str(template_id): f"Modelo {template_id} — {template['name']}" for template_id, template in templates.items()}
                selected_template_label = st.selectbox(
                    f"Modelo para o {stage}º e-mail (total já enviado: {int(selected['email_count'])})",
                    list(template_options.values()),
                    key=f"email_template_choice_{invoice_number}_{stage}",
                )
                selected_template_id = next(int(template_id) for template_id, label_text in template_options.items() if label_text == selected_template_label)
                cadence_note = "Cadência atingida." if eligible else "A cadência configurada ainda não foi atingida; ela é apenas um aviso e não bloqueia o registro de um e-mail que já foi enviado."
                st.caption(f"Próximo envio da sequência: {stage}º de 4. {cadence_note}")
                try:
                    message = core.create_email(invoice_number, stage, template_id=selected_template_id)
                    st.text_input("Para", value=message["To"], disabled=True)
                    st.text_input("Assunto", value=message["Subject"], disabled=True)
                    plain_body = message.get_body(preferencelist=("plain",)).get_content()
                    st.text_area("Prévia da mensagem", value=plain_body, height=210, disabled=True)
                    signature_image = core.get_setting("email_signature_image")
                    if signature_image and Path(signature_image).is_file():
                        st.image(signature_image, caption="Imagem incluída na assinatura do e-mail", width=320)
                    mail_cols = st.columns(3)
                    if mail_cols[0].button("Abrir no Outlook", help="Abre um novo rascunho no Outlook clássico instalado neste computador."):
                        try:
                            core.open_outlook_draft(message)
                            st.success("Rascunho aberto no Outlook. Revise e envie pelo próprio Outlook.")
                        except (RuntimeError, OSError, subprocess.SubprocessError) as error:
                            st.error(f"Não foi possível abrir no Outlook: {error}")
                    if mail_cols[1].button("Abrir no Thunderbird"):
                        try:
                            core.open_thunderbird_draft(message)
                            st.success("Rascunho aberto no Thunderbird. Revise e envie pelo próprio Thunderbird.")
                        except (RuntimeError, OSError, subprocess.SubprocessError) as error:
                            st.error(f"Não foi possível abrir no Thunderbird: {error}")
                    safe_invoice_name = re.sub(r"[^A-Za-z0-9._-]+", "_", str(invoice_number)).strip("_") or "duplicata"
                    mail_cols[2].download_button("Baixar rascunho .eml", data=message.as_bytes(), file_name=f"cobranca_{safe_invoice_name}_email_{stage}_modelo_{selected_template_id}.eml", mime="message/rfc822")
                    st.caption("Os botões abrem um rascunho com os destinatários, assunto e texto preenchidos; o envio ainda é confirmado no programa de e-mail.")
                    if st.button("Registrar como enviado", type="primary"):
                        core.record_contact(
                            invoice_number,
                            stage,
                            template_id=selected_template_id,
                        )
                        notify("Contato registrado no histórico.")
                        core.export_backup()
                        st.rerun()
                except ValueError as error:
                    st.error(str(error))
            else:
                st.info("Os quatro e-mails da sequência já foram registrados. Consulte a próxima etapa na aba Modelos e etapas.")
        st.divider()
        st.subheader("E-mail enviado hoje")
        if sent_today.empty:
            st.caption("Nenhum e-mail foi registrado como enviado hoje.")
        else:
            sent_today_view = sent_today.rename(columns={
                "invoice_number": "Duplicata", "customer": "Cliente", "customer_code": "Código da empresa", "emp_code": "EMP", "due_date": "Vencimento",
                "amount": "Valor", "dias_atraso": "Dias de atraso", "email_count": "E-mails enviados",
            })
            sent_today_view["Duplicata"] = sent_today["source_invoice_number"].fillna(sent_today["invoice_number"])
            show_table(
                sent_today_view[["Cliente", "Código da empresa", "EMP", "Duplicata", "Vencimento", "Valor", "Dias de atraso", "E-mails enviados"]],
                use_container_width=True,
                hide_index=True,
            )
            sent_labels = {
                f"{row.invoice_number} · {row.customer} · venc. {date.fromisoformat(row.due_date).strftime('%d/%m/%Y')} · {int(row.email_count)}º e-mail": row.invoice_number
                for row in sent_today.itertuples()
            }
            selected_sent_label = st.selectbox(
                "Selecione um envio para marcar como não enviado",
                list(sent_labels),
                key="sent_today_undo_select",
            )
            failed_invoice = sent_labels[selected_sent_label]
            failure_reason = st.text_input(
                "Motivo", value="Falha no servidor de e-mail",
                key=f"sent_today_failure_reason_{failed_invoice}",
            )
            if st.button("Marcar como não enviado e devolver à fila", key="mark_email_unsent"):
                try:
                    core.mark_contact_unsent(failed_invoice, failure_reason)
                    core.export_backup()
                    notify("Envio marcado como não realizado; a duplicata voltou à fila conforme a cadência configurada.")
                    st.rerun()
                except ValueError as error:
                    st.error(str(error))

with tab_consolidated:
    st.subheader("Cobrança consolidada por cliente")
    frame = core.invoices_frame()
    open_frame = (
        frame[
            (frame["status"] == "Aberto")
            & (frame["collection_deferred_until"].fillna("").astype(str) < date.today().isoformat())
        ].copy()
        if not frame.empty else frame
    )
    if open_frame.empty:
        st.info("Não há duplicatas elegíveis para cobrança consolidada agora. Títulos prorrogados ficam fora até o dia seguinte à data informada.")
    else:
        customer_counts = open_frame.groupby("customer")["invoice_number"].count()
        eligible_customers = sorted(customer_counts[customer_counts > 1].index.tolist())
        if not eligible_customers:
            st.info("Nenhum cliente possui mais de uma duplicata em aberto.")
        else:
            selected_customer = st.selectbox("Cliente", eligible_customers, key="consolidated_customer")
            customer_open = open_frame[open_frame["customer"] == selected_customer].copy()
            st.caption(f"{len(customer_open)} duplicatas em aberto · total de {core.currency_label(customer_open['amount'].sum())}")
            table = customer_open.rename(columns={
                "source_invoice_number": "Duplicata", "customer_code": "Código da empresa", "emp_code": "EMP",
                "due_date": "Vencimento", "amount": "Valor", "dias_atraso": "Dias de atraso",
            })
            show_table(
                table[["Duplicata", "Código da empresa", "EMP", "Vencimento", "Valor", "Dias de atraso"]],
                use_container_width=True, hide_index=True,
            )
            recipients = st.text_input(
                "E-mail(s) do cliente — separe vários por ;",
                value=core.customer_email(selected_customer),
                key=f"consolidated_recipients_{selected_customer}",
            )
            if st.button("Salvar e-mail do cliente", key="consolidated_save_email"):
                try:
                    core.update_customer_email(selected_customer, recipients)
                    core.export_backup()
                    notify("E-mail(s) atualizado(s).")
                    st.rerun()
                except ValueError as error:
                    st.error(str(error))
            try:
                message = core.create_consolidated_email(selected_customer, recipients_override=recipients)
                st.text_input("Para", value=message["To"], disabled=True, key="consolidated_to_preview")
                st.text_input("Assunto", value=message["Subject"], disabled=True, key="consolidated_subject_preview")
                body = message.get_body(preferencelist=("plain",)).get_content()
                st.text_area("Prévia do e-mail", value=body, height=260, disabled=True, key="consolidated_body_preview")
                signature_image = core.get_setting("email_signature_image")
                if signature_image and Path(signature_image).is_file():
                    st.image(signature_image, caption="Imagem incluída na assinatura do e-mail", width=320)
                email_cols = st.columns(3)
                if email_cols[0].button("Abrir no Outlook", key="consolidated_outlook"):
                    try:
                        core.open_outlook_draft(message)
                        st.success("Rascunho aberto no Outlook. Revise e envie pelo próprio Outlook.")
                    except (RuntimeError, OSError, subprocess.SubprocessError) as error:
                        st.error(f"Não foi possível abrir no Outlook: {error}")
                if email_cols[1].button("Abrir no Thunderbird", key="consolidated_thunderbird"):
                    try:
                        core.open_thunderbird_draft(message)
                        st.success("Rascunho aberto no Thunderbird. Revise e envie pelo próprio Thunderbird.")
                    except (RuntimeError, OSError, subprocess.SubprocessError) as error:
                        st.error(f"Não foi possível abrir no Thunderbird: {error}")
                safe_name = re.sub(r"[^A-Za-z0-9._-]+", "_", selected_customer).strip("_") or "cliente"
                email_cols[2].download_button(
                    "Baixar rascunho .eml", data=message.as_bytes(),
                    file_name=f"cobranca_consolidada_{safe_name}.eml", mime="message/rfc822",
                    key="consolidated_download_eml",
                )
                today_contact = customer_open["last_contact"].fillna("").astype(str).str[:10].eq(date.today().isoformat()).any()
                if today_contact:
                    st.info("Ao menos uma duplicata deste cliente já teve contato registrado hoje. Não registre outro envio consolidado hoje.")
                elif st.button("Registrar como enviado para todas as duplicatas", type="primary", key="consolidated_record_sent"):
                    try:
                        core.update_customer_email(selected_customer, recipients)
                        count = core.record_consolidated_contact(selected_customer)
                        core.export_backup()
                        notify(f"E-mail registrado em {count} duplicatas; a contagem de e-mails foi atualizada.")
                        st.rerun()
                    except ValueError as error:
                        st.error(str(error))
            except ValueError as error:
                st.warning(str(error))

with tab_negotiation:
    st.subheader("Negociar dívida por cliente")
    negotiation_threshold = int(core.get_setting("negotiation_threshold_days"))
    candidates = core.negotiation_candidates()
    if candidates.empty:
        st.info(f"Nenhum cliente elegível. A negociação fica disponível quando há pelo menos um boleto em aberto com mais de {negotiation_threshold} dias de atraso.")
    else:
        oldest_delay_by_customer = candidates.groupby("customer")["dias_atraso"].max().to_dict()
        customer = st.selectbox(
            "Cliente",
            sorted(oldest_delay_by_customer),
            format_func=lambda name: f"{name} — {int(oldest_delay_by_customer[name])} dias de atraso",
        )
        customer_invoices = core.overdue_invoices_for_customer(customer)
        invoice_view = customer_invoices.rename(columns={
            "invoice_number": "Duplicata", "due_date": "Vencimento", "amount": "Valor original", "dias_atraso": "Dias de atraso",
        })
        st.markdown("**Todos os boletos vencidos em aberto deste cliente**")
        show_table(invoice_view[["Duplicata", "Vencimento", "Valor original", "Dias de atraso"]], use_container_width=True, hide_index=True)
        summary_placeholder = st.empty()
        col1, col2 = st.columns(2)
        discount = col1.number_input("Desconto sobre multa e juros (%)", min_value=0.0, max_value=100.0, value=0.0, step=0.5, key="client_negotiation_discount")
        result = core.calculate_client_negotiation(customer_invoices, date.today(), discount, **core.charge_rates())
        entry_amount = st.number_input(
            "Valor da entrada (R$)", min_value=0.0, max_value=1_000_000_000.0,
            value=0.0, step=100.0, format="%.2f", key="client_negotiation_entry",
        )
        entry_due_date = None
        if entry_amount > 0:
            entry_due_date = st.date_input(
                "Vencimento da entrada", value=date.today() + timedelta(days=7),
                key="client_negotiation_entry_due_date",
            )
        installment_balance = round(result["total"] - entry_amount, 2)
        number = int(col2.number_input(
            "Número de parcelas para o saldo", min_value=0,
            max_value=60 if installment_balance > 0 else 0,
            value=1 if installment_balance > 0 else 0, step=1,
            key="client_negotiation_count" if installment_balance > 0 else "client_negotiation_count_full_entry",
            disabled=installment_balance == 0,
        ))
        with summary_placeholder.container():
            st.markdown("**Resumo atualizado da dívida**")
            summary_cols = st.columns(6)
            summary_cols[0].metric("Principal", core.currency_label(result['principal']))
            summary_cols[1].metric(f"Multa ({core.percent_label(result['fine_percent'])})", core.currency_label(result['fine']))
            summary_cols[2].metric(f"Juros ({core.percent_label(result['interest_percent'])} ao dia)", core.currency_label(result['interest']))
            summary_cols[3].metric("Desconto", core.currency_label(result['discount']))
            summary_cols[4].metric("Total negociado", core.currency_label(result['total']))
            summary_cols[5].metric("Saldo após entrada", core.currency_label(installment_balance))
            st.caption("Cada boleto é atualizado conforme seus dias de atraso. A multa e os juros são calculados por boleto; o desconto incide somente sobre a soma da multa e dos juros. O principal não recebe desconto. Boleto que vence no sábado ou domingo não tem encargos até a segunda-feira.")
        if entry_amount > result["total"]:
            st.error("A entrada não pode ser maior que o total negociado.")
        elif installment_balance > 0 and number == 0:
            st.warning("Informe ao menos uma parcela para o saldo após a entrada.")
        st.markdown("**Informe o vencimento de cada parcela do saldo**")
        due_dates = []
        for start in range(0, number, 3):
            date_cols = st.columns(min(3, number - start))
            for offset in range(min(3, number - start)):
                installment_number = start + offset + 1
                due_dates.append(date_cols[offset].date_input(
                    f"Parcela {installment_number}",
                    value=date.today() + timedelta(days=30 * installment_number),
                    key=f"client_{customer}_installment_due_{installment_number}",
                ))
        st.markdown("**Contato responsável pela negociação**")
        contact_cols = st.columns(3)
        contact_name = contact_cols[0].text_input("Nome", key=f"negotiation_contact_name_{customer}")
        contact_phone = contact_cols[1].text_input("Telefone", key=f"negotiation_contact_phone_{customer}")
        contact_email = contact_cols[2].text_input("E-mail", key=f"negotiation_contact_email_{customer}")
        notes = st.text_area("Observações do acordo")
        can_save_agreement = entry_amount <= result["total"] and (installment_balance == 0 or number > 0)
        proposal_signature = (
            customer, float(discount), float(entry_amount), entry_due_date.isoformat() if entry_due_date else "",
            tuple(due.isoformat() for due in due_dates), contact_name, contact_phone, contact_email, notes,
            float(result["total"]),
        )
        if st.button("Gerar proposta de pagamento (PDF)", disabled=not can_save_agreement, key=f"generate_payment_proposal_{customer}"):
            try:
                proposal_pdf = core.generate_payment_proposal_pdf(
                    customer, result, entry_amount, entry_due_date, due_dates,
                    contact_name=contact_name, contact_phone=contact_phone,
                    contact_email=contact_email, notes=notes,
                )
                st.session_state["payment_proposal_pdf"] = {"customer": customer, "signature": proposal_signature, "bytes": proposal_pdf}
            except (RuntimeError, OSError, ValueError) as error:
                st.error(f"Não foi possível gerar a proposta: {error}")
        proposal_notice = st.session_state.get("payment_proposal_pdf")
        if proposal_notice and proposal_notice["customer"] == customer and proposal_notice.get("signature") == proposal_signature:
            st.download_button(
                "Baixar proposta para enviar ao cliente (PDF)",
                data=proposal_notice["bytes"],
                file_name=f"proposta_pagamento_{re.sub(r'[^a-zA-Z0-9_-]+', '_', customer).strip('_')}.pdf",
                mime="application/pdf", key=f"download_payment_proposal_{customer}",
            )
            st.caption("A proposta não altera os boletos. O acordo só será criado após a aceitação e o registro definitivo.")
            schedule_parts = []
            if entry_amount > 0 and entry_due_date:
                schedule_parts.append(f"Entrada {core.currency_label(entry_amount)} em {entry_due_date:%d/%m/%Y}")
            if number:
                cents = round(installment_balance * 100)
                base, remainder = divmod(cents, number)
                for idx, due_date in enumerate(due_dates, start=1):
                    schedule_parts.append(f"Parcela {idx}: {core.currency_label((base + (idx <= remainder)) / 100)} em {due_date:%d/%m/%Y}")
            source_numbers = customer_invoices.get("source_invoice_number", customer_invoices["invoice_number"])
            proposal_context = {
                "valor": core.currency_label(result["total"]),
                "entrada": core.currency_label(entry_amount) + (f" com vencimento em {entry_due_date:%d/%m/%Y}" if entry_due_date else " (sem entrada)"),
                "parcelas": "; ".join(schedule_parts) if schedule_parts else "Pagamento integral na entrada",
                "duplicatas": ", ".join(map(str, source_numbers.tolist())),
            }
            saved_client_email = str(customer_invoices["email"].iloc[0]) if not customer_invoices.empty and "email" in customer_invoices.columns else ""
            render_document_email_controls(
                "proposta", customer, contact_email.strip() or saved_client_email,
                f"proposta_pagamento_{re.sub(r'[^A-Za-z0-9_-]+', '_', customer).strip('_')}.pdf",
                proposal_notice["bytes"], proposal_context,
                f"proposal_email_{re.sub(r'[^A-Za-z0-9_-]+', '_', customer).strip('_')}",
            )
        elif proposal_notice and proposal_notice["customer"] == customer:
            st.caption("As condições foram alteradas. Gere uma nova proposta para baixar os valores atualizados.")
        if st.button("Registrar acordo com o cliente", type="primary", disabled=not can_save_agreement):
            try:
                negotiation_id, saved = core.save_client_negotiation(
                    customer, discount, due_dates, notes,
                    entry_amount=entry_amount, entry_due_date=entry_due_date,
                    contact_name=contact_name, contact_phone=contact_phone, contact_email=contact_email,
                )
                st.session_state.pop("payment_proposal_pdf", None)
                try:
                    pdf_path = core.generate_agreement_pdf(negotiation_id)
                    st.session_state["new_agreement_pdf"] = {"id": negotiation_id, "customer": customer, "path": str(pdf_path), "error": ""}
                except (RuntimeError, OSError, ValueError) as pdf_error:
                    st.session_state["new_agreement_pdf"] = {"id": negotiation_id, "customer": customer, "path": "", "error": str(pdf_error)}
                core.export_backup()
                st.rerun()
            except ValueError as error:
                st.error(str(error))

    pdf_notice = st.session_state.get("new_agreement_pdf")
    if pdf_notice:
        if pdf_notice["path"] and Path(pdf_notice["path"]).is_file():
            st.success(f"Acordo #{pdf_notice['id']} registrado para {pdf_notice['customer']} e termo PDF gerado.")
            st.download_button(
                "Baixar termo do acordo (PDF)", Path(pdf_notice["path"]).read_bytes(),
                file_name=Path(pdf_notice["path"]).name, mime="application/pdf",
                key=f"new_agreement_pdf_download_{pdf_notice['id']}",
            )
        else:
            st.warning(f"Acordo #{pdf_notice['id']} foi registrado, mas o PDF não foi gerado: {pdf_notice['error']} Gere-o na aba Acordos e parcelas.")

with tab_tracking:
    st.subheader("Acompanhamento de acordos")
    agreements = core.negotiations_frame()
    if agreements.empty:
        st.info("Os acordos registrados aparecerão aqui para acompanhamento das parcelas.")
    else:
        agreement_labels = {
            f"Acordo #{row.id} · {row.customer_name} · {row.agreement_status} · {core.currency_label(row.total)}": int(row.id)
            for row in agreements.itertuples()
        }
        selected_agreement = st.selectbox("Acordo", list(agreement_labels), key="tracking_agreement_select")
        agreement_id = agreement_labels[selected_agreement]
        agreement = agreements[agreements["id"] == agreement_id].iloc[0]
        st.caption(f"Cliente: {agreement['customer_name']} · Situação: {agreement['agreement_status']} · Total acordado: {core.currency_label(agreement['total'])}")
        contact_info = [
            f"Responsável: {agreement['contact_name']}" if agreement.get("contact_name") else "",
            f"Telefone: {agreement['contact_phone']}" if agreement.get("contact_phone") else "",
            f"E-mail: {agreement['contact_email']}" if agreement.get("contact_email") else "",
        ]
        if any(contact_info):
            st.info("Contato da negociação · " + " · ".join(part for part in contact_info if part))
        pdf_path = core.agreement_pdf_path(agreement_id)
        pdf_col1, pdf_col2 = st.columns([1, 2])
        if pdf_path.is_file():
            pdf_col1.download_button(
                "Baixar termo do acordo (PDF)", pdf_path.read_bytes(),
                file_name=pdf_path.name, mime="application/pdf", key=f"agreement_pdf_{agreement_id}",
            )
        elif pdf_col1.button("Gerar termo do acordo (PDF)", key=f"generate_agreement_pdf_{agreement_id}"):
            try:
                generated = core.generate_agreement_pdf(agreement_id)
                core.export_backup()
                notify(f"Termo PDF gerado: {generated.name}")
                st.rerun()
            except (RuntimeError, OSError, ValueError) as error:
                st.error(f"Não foi possível gerar o PDF: {error}")
        pdf_col2.caption("O termo reúne os boletos negociados, memória de cálculo, entrada, parcelas e observações do acordo.")
        linked_invoices = core.negotiation_invoices_frame(agreement_id)
        st.markdown("**Boletos incluídos no acordo**")
        if not linked_invoices.empty:
            linked_view = linked_invoices.rename(columns={
                "invoice_number": "Duplicata", "due_date": "Vencimento original", "principal": "Valor original", "days_overdue": "Dias de atraso", "fine": "Multa", "interest": "Juros",
            })
            show_table(linked_view[["Duplicata", "Vencimento original", "Valor original", "Dias de atraso", "Multa", "Juros"]], use_container_width=True, hide_index=True)
        installments = core.installments_frame(agreement_id)
        if installments.empty:
            st.info("Este acordo não possui parcelas registradas.")
        else:
            if agreement["agreement_status"] == "Quebrado":
                st.markdown("**Parcelas na data da quebra**")
            else:
                st.markdown("**Edite o vencimento individual e marque cada parcela como Paga ou Pendente.**")
            editor_version = st.session_state.get("installment_editor_version", 0)
            editable = installments.rename(columns={
                "installment_number": "Número", "kind": "Tipo", "amount": "Valor", "due_date": "Vencimento", "status": "Situação",
            })[["id", "Tipo", "Número", "Valor", "Vencimento", "Situação"]].copy()
            editable["Vencimento"] = pd.to_datetime(editable["Vencimento"]).dt.date
            edited = st.data_editor(
                editable.style.format({"Valor": core.currency_label}),
                key=f"agreement_installments_{agreement_id}_{editor_version}",
                use_container_width=True,
                hide_index=True,
                disabled=True if agreement["agreement_status"] in ("Cancelado", "Quebrado") else ["id", "Tipo", "Número", "Valor"],
                column_config={
                    "id": None,
                    "Tipo": st.column_config.TextColumn("Tipo"),
                    "Número": st.column_config.NumberColumn("Parcela", format="%d"),
                    "Valor": st.column_config.NumberColumn("Valor"),
                    "Vencimento": st.column_config.DateColumn("Vencimento", format="DD/MM/YYYY"),
                    "Situação": st.column_config.SelectboxColumn("Situação", options=["Pendente", "Paga"], required=True),
                },
            )
            if st.button("Salvar acompanhamento das parcelas", type="primary", key=f"save_installments_{agreement_id}", disabled=agreement["agreement_status"] in ("Cancelado", "Quebrado")):
                try:
                    updates = [
                        {"id": int(row["id"]), "due_date": row["Vencimento"], "status": row["Situação"]}
                        for row in edited.to_dict("records")
                    ]
                    status = core.update_agreement_installments(agreement_id, updates)
                    core.export_backup()
                    st.session_state["installment_editor_version"] = editor_version + 1
                    notify(f"Parcelas salvas. Situação do acordo: {status}.")
                    st.rerun()
                except (ValueError, TypeError) as error:
                    st.error(str(error))
            st.caption("Parcelas pendentes com vencimento anterior a hoje estão em atraso; ao marcar todas como pagas, o acordo e os boletos vinculados são concluídos.")
            if agreement["agreement_status"] == "Cancelado":
                st.info("Acordo cancelado. Os boletos vinculados estão novamente em aberto e disponíveis na carteira de cobranças.")
        if pdf_path.is_file() and agreement["agreement_status"] != "Cancelado":
            agreement_payments = []
            for payment in installments.to_dict("records"):
                payment_label = "Entrada" if payment.get("kind") == "Entrada" else f"Parcela {int(payment.get('installment_number', 0))}"
                payment_due = date.fromisoformat(str(payment["due_date"])[:10]).strftime("%d/%m/%Y")
                agreement_payments.append(f"{payment_label}: {core.currency_label(payment['amount'])} em {payment_due}")
            agreement_context = {
                "valor": core.currency_label(agreement["total"]),
                "entrada": core.currency_label(agreement.get("entry_amount", 0) or 0),
                "parcelas": "; ".join(agreement_payments) if agreement_payments else "Pagamento integral",
                "duplicatas": ", ".join(linked_invoices["invoice_number"].astype(str).tolist()) if not linked_invoices.empty else "",
            }
            agreement_recipient = str(agreement.get("contact_email") or "").strip() or core.customer_email(str(agreement["customer_name"]))
            render_document_email_controls(
                "termo", str(agreement["customer_name"]), agreement_recipient,
                pdf_path.name, pdf_path.read_bytes(), agreement_context,
                f"agreement_email_{agreement_id}",
            )
        if agreement["agreement_status"] == "Ativo":
            with st.expander("O cliente parou de pagar este acordo"):
                st.write(
                    "Os boletos continuam baixados no banco e não voltam para a cobrança. O valor das parcelas pendentes fica guardado como saldo remanescente, "
                    "com os detalhes do acordo, para uma nova cobrança."
                )
                pending_total = float(installments.loc[installments["status"] == "Pendente", "amount"].sum()) if not installments.empty else 0.0
                st.metric("Saldo que ficará registrado", core.currency_label(pending_total))
                break_reason = st.text_input("Motivo", key=f"break_reason_{agreement_id}", placeholder="Ex.: não pagou a 2ª parcela e não responde")
                confirm_break = st.checkbox("Confirmo que o acordo foi quebrado", key=f"confirm_break_{agreement_id}")
                if st.button("Registrar quebra do acordo", key=f"break_agreement_{agreement_id}", disabled=not confirm_break):
                    try:
                        balance = core.break_agreement(agreement_id, break_reason)
                        core.export_backup()
                        notify(f"Quebra registrada. Saldo remanescente: {core.currency_label(balance)}.")
                        st.rerun()
                    except ValueError as error:
                        st.error(str(error))
        if agreement["agreement_status"] == "Quebrado":
            broken_date = date.fromisoformat(str(agreement["broken_at"])).strftime("%d/%m/%Y")
            st.warning(
                f"Acordo quebrado em {broken_date}. Saldo remanescente: {core.currency_label(agreement['remaining_amount'])}. "
                f"Motivo: {agreement['broken_reason']}"
            )
            st.caption("Se foi engano ou se o cliente voltou a pagar, reative o acordo para continuar o acompanhamento das parcelas.")
            if st.button("Reativar acordo", key=f"reactivate_agreement_{agreement_id}"):
                try:
                    core.reactivate_broken_agreement(agreement_id)
                    core.export_backup()
                    notify("Acordo reativado. As parcelas voltaram ao acompanhamento.")
                    st.rerun()
                except ValueError as error:
                    st.error(str(error))

with tab_history:
    reset_result = st.session_state.pop("reset_test_data_result", None)
    if reset_result:
        deleted = reset_result["deleted"]
        st.success(
            f"Dados de teste removidos ({deleted['invoices']} duplicatas, {deleted['customers']} clientes, "
            f"{deleted['negotiations']} negociações e {deleted['history']} eventos de histórico). "
            f"Backup anterior ao reset: {reset_result['backup_path']}"
        )
    st.subheader("Histórico de atividades")
    history = core.history_frame()
    if history.empty:
        st.info("As importações, contatos e negociações aparecerão aqui.")
    else:
        show_table(history, use_container_width=True, hide_index=True)
    st.subheader("Negociações")
    negotiations = core.negotiations_frame()
    show_table(negotiations, use_container_width=True, hide_index=True) if not negotiations.empty else st.caption("Nenhum acordo registrado.")
    if st.button("Gerar backup Excel agora"):
        path = core.export_backup()
        st.success(f"Backup salvo em {path}")
    st.caption(f"Pasta atual: {core.get_setting('backup_dir')}")

    st.divider()
    st.subheader("Resetar dados de teste")
    st.warning("Esta ação apaga duplicatas, clientes e e-mails cadastrados, importações, contatos, histórico, negociações e parcelas. As configurações e os modelos de e-mail serão mantidos. Um backup Excel será salvo antes do reset.")
    confirmation_epoch = st.session_state.get("reset_test_data_confirmation_epoch", 0)
    confirmation = st.text_input(
        'Para confirmar, digite exatamente "RESETAR TESTES"',
        key=f"reset_test_data_confirmation_{confirmation_epoch}",
    )
    if st.button("Resetar dados", type="secondary", disabled=confirmation != "RESETAR TESTES", key="reset_test_data_button"):
        try:
            backup_name = f"backup_cobrancas_pre_reset_{datetime.now().strftime('%Y%m%d_%H%M%S_%f')}.xlsx"
            daily_backup_path = core.export_backup()
            backup_path = daily_backup_path.with_name(backup_name)
            shutil.copy2(daily_backup_path, backup_path)
            deleted = core.reset_operational_data()
            st.session_state["reset_test_data_result"] = {"deleted": deleted, "backup_path": str(backup_path)}
            st.session_state["reset_test_data_confirmation_epoch"] = confirmation_epoch + 1
        except Exception as error:
            st.error(f"O reset não foi concluído. Os dados foram preservados. Detalhe: {error}")
        else:
            st.rerun()

with tab_templates:
    st.subheader("Editar modelos de e-mail")
    templates = core.get_setting("templates")
    st.caption("Modelos de cobrança: campos disponíveis {empresa}, {cliente}, {duplicata}, {valor}, {vencimento}, {cnpj}, {telefone}, {endereco} e {email_empresa}.")
    for stage in ("1", "2", "3", "4", "5"):
        template = templates[stage]
        with st.expander(template["name"], expanded=(stage == "1")):
            template["name"] = st.text_input("Nome do modelo", value=template["name"], key=f"template_name_{stage}")
            template["subject"] = st.text_input("Assunto", value=template["subject"], key=f"template_subject_{stage}")
            template["body"] = st.text_area("Corpo", value=template["body"], height=230, key=f"template_body_{stage}")
    consolidated_template = templates["consolidado"]
    with st.expander(consolidated_template["name"]):
        consolidated_template["name"] = st.text_input(
            "Nome do modelo", value=consolidated_template["name"], key="template_name_consolidado",
        )
        consolidated_template["subject"] = st.text_input(
            "Assunto", value=consolidated_template["subject"], key="template_subject_consolidado",
        )
        consolidated_template["body"] = st.text_area(
            "Corpo", value=consolidated_template["body"], height=230, key="template_body_consolidado",
        )
    st.caption("Campos do e-mail consolidado: {empresa}, {cliente}, {quantidade}, {parcelas}, {valor_total} e {email_empresa}.")
    st.markdown("**Modelos para envio de PDFs de negociação**")
    st.caption("Campos disponíveis: {empresa}, {cliente}, {valor}, {entrada}, {parcelas}, {duplicatas} e {data}.")
    for document_kind in ("proposta", "termo"):
        template = templates[document_kind]
        with st.expander(template["name"]):
            template["name"] = st.text_input("Nome do modelo", value=template["name"], key=f"template_name_{document_kind}")
            template["subject"] = st.text_input("Assunto", value=template["subject"], key=f"template_subject_{document_kind}")
            template["body"] = st.text_area("Corpo", value=template["body"], height=200, key=f"template_body_{document_kind}")
    if st.button("Salvar modelos", type="primary"):
        core.set_setting("templates", templates)
        st.success("Modelos salvos.")

    st.subheader("Etapas após os e-mails")
    steps = core.get_setting("followup_steps")
    step_frame = pd.DataFrame(steps, columns=["days", "action"])
    edited = st.data_editor(step_frame, num_rows="dynamic", use_container_width=True, column_config={"days": st.column_config.NumberColumn("Dias de atraso", min_value=0, step=1), "action": st.column_config.TextColumn("Próxima ação")})
    if st.button("Salvar etapas de contato"):
        core.set_setting("followup_steps", edited.fillna("").to_dict("records"))
        st.success("Etapas salvas.")
    frame = core.invoices_frame()
    if not frame.empty:
        still_open = frame[frame["status"] == "Aberto"]
        if not still_open.empty:
            st.markdown("**Ações sugeridas após os e-mails**")
            for row in still_open.itertuples():
                if row.email_count >= 4:
                    applicable = [step for step in steps if row.dias_atraso >= int(step["days"])]
                    action = max(applicable, key=lambda step: int(step["days"]))["action"] if applicable else "Aguardar próxima etapa configurada"
                    st.write(f"{row.invoice_number} · {row.customer}: {action}")

