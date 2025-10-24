# -*- coding: utf-8 -*-
"""
Bot de envio de e-mails pelo Outlook (Desktop) a partir de planilha Excel,
agrupando por UNIDADE + CLIENTE REMETENTE e anexando PDFs nomeados pelos
números de NFD e OC.
Requisitos:
- Windows + Outlook Desktop
- Python 3.9+ (ou superior)
- pip install pandas openpyxl pywin32
"""

from __future__ import annotations
import os
import sys
import traceback
from pathlib import Path
from typing import Optional, List, Dict

import pandas as pd
import win32com.client as win32
import pythoncom

# =========================
# =        CONFIG          =
# =========================
CONFIG: Dict = {
    "EXCEL_PATH": r"C:\Users\SeuUsuario\Desktop\SeuArquivo.xlsx",
    "SHEET_NAME": None,
    "ATTACHMENTS_DIR": r"C:\Users\SeuUsuario\Desktop\Suapasta",
    "CC_LIST": [
        "ficticio@teste.com.br",
        "ficticio@teste.com.br",
        "ficticio@teste.com.br",
    ],
    "SENDER_ACCOUNT": None,
    "EMAIL_SUBJECT_TMPL_GROUP": (
        "COLETA ELECTROLUX  {REVERSA_LIST} NFDs: {NFD_LIST} OCs: {OC_LIST} - {CLIENTE}"
    ),
    "EMAIL_BODY_TMPL_GROUP": (
        "<p>Boa tarde,</p>"

        "<p>Segue coleta abaixo (em anexo CTe de coleta já emitido, NFD e OC) "
        "gentileza imprimir documentação para equipe levar, cliente deve assinar a OC.</p>"

        "<p><b style='font-size:14px;'>"
        "{REVERSA_LIST} "
        "NFD <span style='background-color:yellow;'>{NFD_LIST}</span> "
        "OC <span style='color:#003366; font-weight:bold;'>{OC_LIST}</span>"
        "</b></p>"

        "<p><b>Ordem de coleta no SSW:</b> {COLETA_SSW}</p>"

        "<p>Coletar em até 3 dias.</p>"

        "<p><b>SEGUE CONTATO:</b> <span style='color:#003366;'>{CONTATO}</span></p>"

        "<p><span style='background-color:yellow; font-weight:bold;'>"
        "MUITA ATENÇÃO NA BAIXA DA COLETA:</span></p>"

        "<p>Atualizar a ordem de coleta na opção 03 e lançar a ocorrência 82 "
        "(CTRC de reversa coletado) no CTe de coleta na opção 101, a data do sistema "
        "deve ser alterada para o dia que a coleta foi realizada.</p>"

        "<p><i>ATUALIZAR SEMPRE O SSW: "
        "<b><span style='color:#003366;'>OPÇÃO 003</span></b></i></p>"

        "<p>Att,</p>"
    ),
    "SIGNATURE_HTML_PATH": r"C:\Users\SeuUsuario\AppData\Roaming\Microsoft\Signatures\index.htm",
    "ONLY_DISPLAY": True,
    "COLUMNS": {
        "PRAÇA": "PRAÇA",
        "NFD": "NFD",
        "OC": "OC",
        "CLIENTE": "CLIENTE",
        "COLETA SSW": "COLETA SSW",
        "CONTATO": "CONTATO",
    },
    "REPORT_PATH": None,
}


# =========================
# =   Funções auxiliares  =
# =========================
def _normalize_code(value) -> Optional[str]:
    """Normaliza NFD/OC vindos do Excel (para remover .0 e espaços)."""
    if pd.isna(value):
        return None
    s = str(value).strip()
    if s.endswith(".0"):
        s = s[:-2]
    s = s.replace(" ", "")
    return s or None


def find_pdf_by_code(folder: Path, code: str):
    """
    Procura um PDF com nome igual ao código (ex.: 1234.pdf).
    Também aceita se começar com o código (ex.: 1234-nota.pdf).
    """
    if not code:
        return None
    code = str(code)
    target = folder / f"{code}.pdf"
    if target.exists():
        return target
    for p in folder.glob(f"{code}*.pdf"):
        return p
    return None


def open_outlook():
    pythoncom.CoInitialize()
    return win32.Dispatch("Outlook.Application")


def pick_account(mail, sender_account: Optional[str]):
    if not sender_account:
        return
    session = mail.Session
    for acct in session.Accounts:
        if getattr(acct, "SmtpAddress", "").lower() == sender_account.lower():
            mail._oleobj_.Invoke(*(64209, 0, 8, 0, acct))
            return


def unique_join(emails: List[str]) -> str:
    seen = []
    for e in emails:
        e = str(e or "").strip()
        if e and e not in seen:
            seen.append(e)
    return "; ".join(seen)


def render_doc_list_html(rows_data: List[dict]) -> str:
    """
    Gera a lista HTML com:
    • CTE REVERSA X | NFD Y | OC Z
    Usando os dados linha a linha do agrupamento.
    (__define-ocg__)
    """
    lis = []
    for item in rows_data:
        # força string segura para todos os campos
        reversa = str(item.get("reversa", "") or "").strip()
        nfd = str(item.get("nfd", "") or "").strip()
        oc = str(item.get("oc", "") or "").strip()

        if not (reversa or nfd or oc):
            continue

        texto = f"• CTE REVERSA {reversa} | NFD {nfd} | OC {oc}"
        lis.append(texto)

    # garante que tudo na lista é string
    lis = [str(x) for x in lis]
    return "<br>".join(lis)


def build_group_rows(df: pd.DataFrame, cfg: Dict):
    """
    Agrupa PRAÇA + CLIENTE e retorna uma lista de dicionários com:
    - cte_reversa
    - nfd
    - oc
    - ssw (opcional)
    - contato (opcional)
    """
    col = cfg["COLUMNS"]
    grouped = df.groupby([col["PRAÇA"], col["CLIENTE"]], dropna=False)

    for (praça, cliente), gdf in grouped:
        rows_data = []
        for _, r in gdf.iterrows():
            reversa = str(r.get("CTE REVERSA", "")).strip()
            nfd = _normalize_code(r.get(col["NFD"]))
            oc = _normalize_code(r.get(col["OC"]))
            # COLETA SSW pode não existir na planilha - usar get com fallback
            ssw_col = col.get("COLETA SSW", "")
            ssw = _normalize_code(r.get(ssw_col)) if ssw_col and ssw_col in r.index else None
            contato_col = col.get("CONTATO", "")
            # força contato para string (evita ints/NaN)
            contato_raw = r.get(contato_col) if contato_col in r.index else ""
            contato = str(contato_raw or "").strip()

            rows_data.append({
                "reversa": str(reversa).strip() if reversa is not None else "",
                "nfd": nfd or "",
                "oc": oc or "",
                "ssw": ssw or "",
                "contato": contato or "",
            })
        yield str(praça or "").strip(), str(cliente or "").strip(), rows_data


def send_group_email(outlook, praça: str, cliente: str, rows_data: List[dict],
                     cfg: Dict, attach_dir: Path) -> Dict:
    """
    Envia e-mail para cada grupo (PRAÇA + CLIENTE).
    """
    to_field = praça

    # Monta lista de códigos para anexos (NFD + OC) garantindo strings
    all_codes = []
    for item in rows_data:
        nfd = str(item.get("nfd") or "").strip()
        oc = str(item.get("oc") or "").strip()
        reversa = str(item.get("reversa", "")).strip()

        for filename in os.listdir(attach_dir):
            fname_upper = filename.upper()

        if nfd:
            all_codes.append(nfd)
        if oc:
            all_codes.append(oc)
        if reversa:
            all_codes.append(reversa)    

    missing = []
    pdf_paths = []
    for code in all_codes:
        p = find_pdf_by_code(attach_dir, code)
        if not p:
            missing.append(code)
        else:
            pdf_paths.append(p)

    if missing:
        return {
            "status": "ERRO",
            "motivo": "ANEXO(S) NÃO ENCONTRADO(S): " + ", ".join(sorted(set(missing))),
            "praça": praça,
            "cliente": cliente,
        }

    # Monta assunto (garante str em joins)
    subject = cfg["EMAIL_SUBJECT_TMPL_GROUP"].format(
        PRAÇA=praça,
        REVERSA_LIST=", ".join([str(item.get("reversa", "")) for r in rows_data if item.get("reversa")]),
        CLIENTE=cliente,
        NFD_LIST=", ".join([str(item.get("nfd") or "").strip() for item in rows_data if item.get("nfd")]),
        OC_LIST=", ".join([str(item.get("oc") or "").strip() for item in rows_data if item.get("oc")]),
    )

    nfd_list = ", ".join([item["nfd"] for item in rows_data if item["nfd"]])
    oc_list = ", ".join([item["oc"] for item in rows_data if item["oc"]])
    reversa_list = ", ".join([item["reversa"] for item in rows_data if item["reversa"]])
    ssw_list = ", ".join([f"{s[:3]} {s[3:]}" if len(s) > 3 else s for s in (str(item.get("ssw", "")).strip() for item in rows_data) if s])
    contato_list = ", ".join([item["contato"] for item in rows_data if item["contato"]])

    # Monta corpo com CTE REVERSA (garante str em todos os joins)
    body_html = cfg["EMAIL_BODY_TMPL_GROUP"].format(
        PRAÇA=praça,
        REVERSA_LIST=reversa_list,
        DOC_LIST_HTML=render_doc_list_html(rows_data),
        NFD_LIST=nfd_list,
        OC_LIST=oc_list,
        COLETA_SSW=ssw_list,
        CONTATO=contato_list,
    )

    sig_path = cfg.get("SIGNATURE_HTML_PATH")
    if sig_path and Path(sig_path).exists():
        body_html += Path(sig_path).read_text(encoding="utf-8", errors="ignore")

    mail = outlook.CreateItem(0)
    mail.Subject = subject
    mail.To = to_field
    mail.CC = unique_join(cfg.get("CC_LIST", []))
    mail.HTMLBody = body_html

    pick_account(mail, cfg.get("SENDER_ACCOUNT"))

    for p in pdf_paths:
        mail.Attachments.Add(str(p))

    if cfg.get("ONLY_DISPLAY", True):
        mail.Display()
        sent_status = "ABERTO (rascunho)"
    else:
        mail.Send()
        sent_status = "ENVIADO"

    return {
        "status": sent_status,
        "motivo": "",
        "praça": praça,
        "cliente": cliente,
    }


def main(cfg: Dict = CONFIG):
    excel_path = Path(cfg["EXCEL_PATH"])
    if not excel_path.exists():
        print(f"[ERRO] Planilha não encontrada: {excel_path}")
        sys.exit(1)

    attach_dir = Path(cfg["ATTACHMENTS_DIR"])
    if not attach_dir.exists():
        print(f"[ERRO] Pasta de anexos não encontrada: {attach_dir}")
        sys.exit(1)

    df = pd.read_excel(excel_path, sheet_name=cfg["SHEET_NAME"] or 0, dtype=str)
    df.columns = [str(c).strip() for c in df.columns]

    col = cfg["COLUMNS"]
    required = [col["PRAÇA"], col["NFD"], col["OC"], col["CLIENTE"]]
    not_found = [c for c in required if c not in df.columns]
    if not_found:
        print(f"[ERRO] Colunas ausentes: {', '.join(not_found)}")
        sys.exit(1)

    outlook = open_outlook()
    print("[INFO] Outlook aberto. Processando grupos...")

    report_rows = []
    for praça, cliente, rows_data in build_group_rows(df, cfg):
        try:
            result = send_group_email(outlook, praça, cliente, rows_data, cfg, attach_dir)
        except Exception as e:
            result = {
                "status": "ERRO",
                "motivo": f"{type(e).__name__}: {e}",
                "praça": praça,
                "cliente": cliente,
            }
            traceback.print_exc()

        report_rows.append({
            "praça": result.get("praça", praça),
            "cliente": result.get("cliente", cliente),
            "status": result["status"],
            "motivo": result.get("motivo", ""),
        })

    report_df = pd.DataFrame(report_rows)
    report_path = cfg["REPORT_PATH"] or str(excel_path.with_name(excel_path.stem + "_report.csv"))
    report_df.to_csv(report_path, index=False, encoding="utf-8-sig")

    print(f"[OK] Finalizado. Relatório salvo em: {report_path}")
    try:
        print(report_df)
    except Exception:
        pass


if __name__ == "__main__":
    main()
