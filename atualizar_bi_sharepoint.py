# -*- coding: utf-8 -*-
"""
Automação SharePoint -> BI Treinamentos (Melhoria Contínua Clínicas)
Baixa automaticamente a planilha online 'Acompanhamento Qualitotal.xlsx' direto do SharePoint
(usando Microsoft Edge autenticado via Playwright) e atualiza o index.html do BI.

Pré-requisitos (rodar uma vez no terminal):
    pip install pandas openpyxl playwright
    python -m playwright install msedge
"""

import os
import re
import sys
import json
import subprocess
import unicodedata
from datetime import datetime
from urllib.parse import urlparse, parse_qs
import pandas as pd

# ==============================================================================
# CONFIGURAÇÕES (JÁ CONFIGURADO COM O SEU LINK DO SHAREPOINT)
# ==============================================================================
SHAREPOINT_URL = (
    "https://hapvida-my.sharepoint.com/:x:/r/personal/lucas_castro_hapvida_com_br/"
    "_layouts/15/Doc.aspx?sourcedoc=%7B46884643-15C3-49CA-9146-7C19F7F80804%7D"
    "&file=Acompanhamento%20Qualitotal.xlsx&action=default&mobileredirect=true"
    "&share=cQpDRohGwxXKSZFGfBn3-AgEEgUDE02-op3Q96qIzooNCaoSDg"
)

# (Opcional) Se você sincroniza essa pasta no OneDrive do Windows, coloque o caminho abaixo:
CAMINHO_ONEDRIVE_LOCAL = ""

# Arquivos do BI na pasta do projeto:
HTML_ENTRADA = "BI_Treinamentos_Melhoria_Continua_v45.html"  # Se não existir, usa index.html
HTML_SAIDA   = "index.html"

# (Opcional) Mude para True se quiser fazer git add/commit/push automático após atualizar:
AUTO_GIT_PUSH = False

# Pasta onde o login corporativo do Edge ficará salvo para não pedir senha toda vez:
BASE_DIR = os.path.dirname(os.path.abspath(__file__))
PERFIL_EDGE_DIR = os.path.join(BASE_DIR, "perfil_edge_sharepoint")
ARQUIVO_TEMP_XLSX = os.path.join(BASE_DIR, "_temp_Acompanhamento_Qualitotal.xlsx")

# Mapeamento das abas da planilha online -> índice do curso no BI
CURSOS_ONLINE_MAP = [
    # (courseIdx, nome_exibicao, aba_pre, aba_pos, sem_teste)
    (0,  "Metas Internacionais",                          "Pre-teste metas ",                "Pós-teste metas",                 False),
    (1,  "Acolhimento Paciente em Risco",                 "Pre-teste Acolhimento",           "Pós-teste Acolhimento",           False),
    (2,  "Direitos e Deveres",                            "Pre-Teste Direitos e deveres",    "Pós-teste Direitos e Deveres",    False),
    (3,  "Acolhimento Inicial",                           "Pré-teste Acolhimento Inicial",   "Pós-teste Acolhimento inical",    False),
    (4,  "Primeiros Socorros",                            "Pré-teste Primeiros Socorros",    "Pós-teste Primeiros Socorros",    False),
    (5,  "Gerenciamento de Resíduos",                     "Pré-teste Gerenciamento de Resí", "Pós-teste Gerenciamento de Resí", False),
    (6,  "Eventos Adversos",                              "Pré teste Eventos Adversos",      "Pós teste Eventos Adversos",      False),
    (17, "Portal de Agendas Médicas",                     "Portal de Agendas",               None,                              True),
    (18, "Boas Práticas de Aferição da Pressão Arterial", "Pré-teste Boas Praticas aferica", "Pós-teste Boas Praticas aferica", False),
]


def norm(s):
    s = str(s or "").replace("\u00a0", " ")
    s = unicodedata.normalize("NFD", s).encode("ascii", "ignore").decode("ascii").upper()
    s = re.sub(r"[^A-Z0-9\s]", " ", s)
    return " ".join(s.split())


def norm_digits(s):
    return re.sub(r"\D", "", str(s or "")).lstrip("0")


def find_col(columns, candidates):
    norm_cols = {norm(c): c for c in columns}
    for cand in candidates:
        nc = norm(cand)
        if nc in norm_cols:
            return norm_cols[nc]
    for cand in candidates:
        nc = norm(cand)
        for k, orig in norm_cols.items():
            if nc in k:
                return orig
    return None


def montar_url_download_sharepoint(url):
    """
    Converte link Doc.aspx?sourcedoc={GUID} do SharePoint/OneDrive Corporativo
    em endpoint direto _layouts/15/download.aspx?UniqueId=GUID.
    """
    url = url.strip()
    parsed = urlparse(url)
    qs = parse_qs(parsed.query)
    sourcedoc = qs.get("sourcedoc", [""])[0].strip("{}")

    if sourcedoc and "_layouts/15/" in parsed.path:
        clean_path = re.sub(r"^/:[a-z]:/[a-z]", "", parsed.path)
        base_site = clean_path.split("/_layouts/15/")[0]
        return f"{parsed.scheme}://{parsed.netloc}{base_site}/_layouts/15/download.aspx?UniqueId={sourcedoc}"

    if "download=1" in url:
        return url
    sep = "&" if "?" in url else "?"
    return f"{url}{sep}download=1"


def baixar_planilha_sharepoint(url, destino_xlsx):
    """
    Usa Playwright com Microsoft Edge (perfil persistente) para baixar o .xlsx do SharePoint.
    Na primeira execução, se pedir login Microsoft/MFA, basta autenticar na janela;
    nas próximas execuções, a sessão já fica salva.
    """
    from playwright.sync_api import sync_playwright

    download_url = montar_url_download_sharepoint(url)
    print("Abrindo Microsoft Edge para baixar 'Acompanhamento Qualitotal.xlsx' do SharePoint...")
    print("(Na primeira vez, faça login na sua conta corporativa se solicitado.)")

    if os.path.exists(destino_xlsx):
        os.remove(destino_xlsx)

    with sync_playwright() as p:
        context = p.chromium.launch_persistent_context(
            user_data_dir=PERFIL_EDGE_DIR,
            channel="msedge",
            headless=False,
            accept_downloads=True,
        )
        page = context.pages[0] if context.pages else context.new_page()

        try:
            with page.expect_download(timeout=180_000) as dl_info:
                try:
                    page.goto(download_url, wait_until="commit", timeout=180_000)
                except Exception:
                    pass
            download = dl_info.value
            download.save_as(destino_xlsx)
            print(f"Download concluído com sucesso: {destino_xlsx}")
        finally:
            context.close()

    if not os.path.exists(destino_xlsx) or os.path.getsize(destino_xlsx) < 1000:
        raise RuntimeError("Não foi possível baixar o arquivo .xlsx do SharePoint. Verifique o login.")
    return destino_xlsx


def atualizar_bi(excel_path, html_in_path, html_out_path):
    print(f"\nLendo planilha:  {excel_path}")
    print(f"HTML base do BI: {html_in_path}")

    with open(html_in_path, "r", encoding="utf-8") as f:
        html = f.read()

    p1 = html.find("let rawEmployees = [") + len("let rawEmployees = ")
    p2 = html.find("];", p1) + 1
    raw_emps = json.loads(html[p1:p2])

    pc1_marker = "const EMBEDDED_CERT_DATES = "
    pc1 = html.find(pc1_marker)
    pc1_val = pc1 + len(pc1_marker)
    pc2 = html.find("};", pc1_val) + 1
    cert_dates = json.loads(html[pc1_val:pc2])

    pp1_marker = "const EMBEDDED_PENDING_FREQS = "
    pp1 = html.find(pp1_marker)
    has_pending = pp1 != -1
    if has_pending:
        pp1_val = pp1 + len(pp1_marker)
        pp2 = html.find("];", pp1_val) + 1
        pending_freqs = json.loads(html[pp1_val:pp2])
    else:
        pending_freqs = []

    for e in raw_emps:
        while len(e[9]) < 19:
            e[9].append([None, None])

    emp_by_norm = {}
    for idx, e in enumerate(raw_emps):
        emp_by_norm.setdefault(norm(e[0]), []).append(idx)

    xls = pd.ExcelFile(excel_path)
    sheet_map = {norm(s): s for s in xls.sheet_names}

    emp_by_cpf = {}
    emp_by_mat = {}
    if "HC" in sheet_map:
        df_hc = pd.read_excel(excel_path, sheet_name=sheet_map["HC"])
        col_nome_hc = find_col(df_hc.columns, ["NOME COMPLETO COLABORADOR", "NOME COMPLETO", "NOME"])
        col_cpf_hc = find_col(df_hc.columns, ["CPF"])
        col_mat_hc = find_col(df_hc.columns, ["MATRICULA"])
        if col_nome_hc:
            for _, row in df_hc.iterrows():
                n = norm(row.get(col_nome_hc))
                if n in emp_by_norm:
                    idxs = emp_by_norm[n]
                    if col_cpf_hc:
                        cpf = norm_digits(row.get(col_cpf_hc))
                        if len(cpf) >= 8:
                            emp_by_cpf.setdefault(cpf, []).extend(idxs)
                    if col_mat_hc:
                        mat = norm_digits(row.get(col_mat_hc))
                        if len(mat) >= 4:
                            emp_by_mat.setdefault(mat, []).extend(idxs)
    for k in emp_by_cpf:
        emp_by_cpf[k] = sorted(set(emp_by_cpf[k]))
    for k in emp_by_mat:
        emp_by_mat[k] = sorted(set(emp_by_mat[k]))

    def locate_emp(name_raw, cpf_raw="", mat_raw=""):
        n = norm(name_raw)
        if n and n in emp_by_norm:
            return emp_by_norm[n]
        cpf = norm_digits(cpf_raw)
        if len(cpf) >= 8 and cpf in emp_by_cpf:
            return emp_by_cpf[cpf]
        mat = norm_digits(mat_raw)
        if len(mat) >= 4 and mat in emp_by_mat and n:
            cands = emp_by_mat[mat]
            same = [c for c in cands if norm(raw_emps[c][0]).split()[0][:3] == n.split()[0][:3]]
            if same:
                return same
        return None

    pending_keys = set((r[0], r[1]) for r in pending_freqs)
    total_novos_lancamentos = 0
    total_novos_pendentes = 0

    print("\n--- Processando abas da planilha online ---")
    for c_idx, c_name, sh_pre, sh_pos, no_test in CURSOS_ONLINE_MAP:
        pre_data = {}
        pos_data = {}
        unm_data = {}

        for kind, sh_name in [("PRE", sh_pre), ("POS", sh_pos)]:
            if not sh_name:
                continue
            real_sheet = sheet_map.get(norm(sh_name))
            if not real_sheet:
                continue

            df = pd.read_excel(excel_path, sheet_name=real_sheet)
            col_nome = find_col(df.columns, ["NOME COMPLETO", "NOME AJUSTADO", "NOME"])
            col_cpf = find_col(df.columns, ["CPF NUMEROS", "CPF"])
            col_mat = find_col(df.columns, ["MATRICULA"])
            col_pts = find_col(df.columns, ["TOTAL DE PONTOS", "PONTOS"])
            col_dt = find_col(df.columns, ["HORA DE CONCLUSAO", "DATA", "DIA"])

            if not col_nome:
                continue

            target = pre_data if kind == "PRE" else pos_data
            for _, row in df.iterrows():
                n_raw = row.get(col_nome)
                if pd.isna(n_raw) or not str(n_raw).strip():
                    continue
                cpf_raw = row.get(col_cpf) if col_cpf else ""
                mat_raw = row.get(col_mat) if col_mat else ""

                if no_test:
                    pts = 1
                else:
                    pts_val = pd.to_numeric(row.get(col_pts), errors="coerce") if col_pts else None
                    pts = round(float(pts_val), 2) if (pts_val is not None and pd.notna(pts_val)) else None
                    if pts is not None and pts == int(pts):
                        pts = int(pts)

                dt = pd.to_datetime(row.get(col_dt), errors="coerce") if col_dt else pd.NaT
                dt_iso = dt.strftime("%Y-%m-%d") if (pd.notna(dt) and dt.year >= 2024) else datetime.now().strftime("%Y-%m-%d")

                idxs = locate_emp(n_raw, cpf_raw, mat_raw)
                if idxs:
                    for idx in idxs:
                        prev = target.get(idx)
                        if prev is None or (pts is not None and (prev[0] is None or pts > prev[0])):
                            target[idx] = (pts, dt_iso)
                else:
                    nn = norm(n_raw)
                    rec = unm_data.setdefault(nn, {"pre": None, "pos": None, "dt": dt_iso})
                    if kind == "PRE":
                        if pts is not None and (rec["pre"] is None or pts > rec["pre"]):
                            rec["pre"] = pts
                    else:
                        if pts is not None and (rec["pos"] is None or pts > rec["pos"]):
                            rec["pos"] = pts
                        rec["dt"] = dt_iso

        matched_idxs = sorted(set(pre_data.keys()) | set(pos_data.keys()))
        updated_this_course = 0
        for idx in matched_idxs:
            old_pre, old_pos = raw_emps[idx][9][c_idx]
            new_pre = pre_data[idx][0] if idx in pre_data else old_pre
            new_pos = pos_data[idx][0] if idx in pos_data else (1 if no_test else old_pos)
            if old_pre is None and old_pos is None and (new_pre is not None or new_pos is not None):
                updated_this_course += 1
            raw_emps[idx][9][c_idx] = [new_pre, new_pos]
            dt_iso = pos_data[idx][1] if idx in pos_data else pre_data[idx][1]
            cert_dates[f"{norm(raw_emps[idx][0])}|{c_idx}"] = dt_iso

        added_pend_course = 0
        for nn, rec in unm_data.items():
            if (nn, c_idx) not in pending_keys:
                if no_test:
                    pending_freqs.append([nn, c_idx, rec["dt"], "", ""])
                else:
                    pending_freqs.append([nn, c_idx, rec["dt"], "", "", rec["pre"], rec["pos"]])
                pending_keys.add((nn, c_idx))
                added_pend_course += 1

        total_novos_lancamentos += updated_this_course
        total_novos_pendentes += added_pend_course
        print(f"  [{c_idx:02d}] {c_name:44s} | Localizados: {len(matched_idxs):4d} | Novos: {updated_this_course:3d} | Pendentes +: {added_pend_course:3d}")

    new_raw_str = json.dumps(raw_emps, ensure_ascii=False, separators=(",", ":"))
    html = html[:p1] + new_raw_str + html[p2:]

    pc1 = html.find(pc1_marker)
    pc1_val = pc1 + len(pc1_marker)
    pc2 = html.find("};", pc1_val) + 1
    new_cert_str = json.dumps(cert_dates, ensure_ascii=False, separators=(",", ":"))
    html = html[:pc1_val] + new_cert_str + html[pc2:]

    if has_pending:
        pp1 = html.find(pp1_marker)
        pp1_val = pp1 + len(pp1_marker)
        pp2 = html.find("];", pp1_val) + 1
        new_pend_str = json.dumps(pending_freqs, ensure_ascii=False, separators=(",", ":"))
        html = html[:pp1_val] + new_pend_str + html[pp2:]

    with open(html_out_path, "w", encoding="utf-8") as f:
        f.write(html)

    print("\n============================================================")
    print("ATUALIZACAO VIA SHAREPOINT CONCLUIDA COM SUCESSO!")
    print(f"  Novos treinados adicionados: {total_novos_lancamentos}")
    print(f"  Novos pendentes guardados:   {total_novos_pendentes} (total na base: {len(pending_freqs)})")
    print(f"  Arquivo gerado:              {html_out_path}")
    print("============================================================")


def executar_git_push(arquivo):
    print("\nPublicando atualização no GitHub...")
    msg = f"Atualização automática BI Treinamentos ({datetime.now().strftime('%d/%m/%Y %H:%M')})"
    subprocess.run(["git", "add", arquivo], check=True)
    subprocess.run(["git", "commit", "-m", msg], check=False)
    subprocess.run(["git", "push"], check=True)
    print("Publicado com sucesso!")


if __name__ == "__main__":
    html_in = HTML_ENTRADA if os.path.exists(HTML_ENTRADA) else "index.html"
    if not os.path.exists(html_in):
        print(f"ERRO: Arquivo HTML base não encontrado ({HTML_ENTRADA} ou index.html).")
        sys.exit(1)

    if CAMINHO_ONEDRIVE_LOCAL and os.path.exists(CAMINHO_ONEDRIVE_LOCAL):
        excel_usar = CAMINHO_ONEDRIVE_LOCAL
    else:
        url = sys.argv[1] if len(sys.argv) > 1 else SHAREPOINT_URL
        excel_usar = baixar_planilha_sharepoint(url, ARQUIVO_TEMP_XLSX)

    atualizar_bi(excel_usar, html_in, HTML_SAIDA)

    if AUTO_GIT_PUSH:
        executar_git_push(HTML_SAIDA)
