import os
import re
import struct
import subprocess
import unicodedata
import zipfile
import xml.etree.ElementTree as ET
from datetime import datetime, timedelta, timezone
from zoneinfo import ZoneInfo

import openpyxl
import xlrd
from reportlab.lib import colors
from reportlab.lib.pagesizes import A4, landscape
from reportlab.pdfgen import canvas
from reportlab.platypus import Table, TableStyle


PASTA_ALVO = "Pós-Vendas"
ARQUIVO_SAIDA = os.path.join(PASTA_ALVO, "Tabela Estoque Peças de Revisão.pdf")


def normalize_ref(val):
    if val is None:
        return ""
    s = str(val).strip()
    if s.endswith(".0"):
        s = s[:-2]
    return s.upper().strip()


def natural_sort_key(text):
    norm = unicodedata.normalize("NFD", str(text))
    norm = "".join(c for c in norm if unicodedata.category(c) != "Mn").lower()
    parts = re.split(r"(\d+)", norm)
    return [int(p) if p.isdigit() else p for p in parts]


def format_qty(val):
    if val == int(val):
        return str(int(val))
    return str(val)


def format_brl(val):
    return f"R$ {val:,.2f}".replace(",", "X").replace(".", ",").replace("X", ".")


def truncate_text(pdf_canvas, text, font_name, font_size, max_width):
    text = str(text or "")
    if pdf_canvas.stringWidth(text, font_name, font_size) <= max_width:
        return text
    ellipsis = "..."
    ell_w = pdf_canvas.stringWidth(ellipsis, font_name, font_size)
    if max_width <= ell_w:
        return ellipsis
    while text and pdf_canvas.stringWidth(text, font_name, font_size) + ell_w > max_width:
        text = text[:-1]
    return text + ellipsis


def get_stock_file_datetime(filepath):
    tz_sp = ZoneInfo("America/Sao_Paulo")
    ext = os.path.splitext(filepath)[1].lower()

    # 1. Para .xlsx: lê docProps/core.xml carimbado pelo enviar_github.ps1
    if ext == ".xlsx":
        try:
            with zipfile.ZipFile(filepath, "r") as z:
                if "docProps/core.xml" in z.namelist():
                    root = ET.fromstring(z.read("docProps/core.xml"))
                    ns = {"dcterms": "http://purl.org/dc/terms/"}
                    for tag in ("dcterms:created", "dcterms:modified"):
                        el = root.find(tag, ns)
                        if el is not None and el.text:
                            txt = el.text.strip()
                            dt = datetime.fromisoformat(txt.replace("Z", "+00:00"))
                            if dt.tzinfo is None:
                                dt = dt.replace(tzinfo=timezone.utc)
                            return dt.astimezone(tz_sp)
        except Exception:
            pass

    # 2. Para .xls: lê metadado interno OLE2 SummaryInformation (CreateTime / LastSavedTime)
    elif ext == ".xls":
        try:
            with open(filepath, "rb") as f:
                data = f.read()
            fmtid = bytes.fromhex("E0859FF2F94F6810AB9108002B27B3D9")
            pos = data.find(fmtid)
            if pos != -1:
                sec_offset = struct.unpack_from("<I", data, pos + 16)[0]
                sec_start = pos - 28 + sec_offset
                if 0 <= sec_start <= len(data) - 8:
                    _, num_props = struct.unpack_from("<II", data, sec_start)
                    props = {}
                    for i in range(min(num_props, 50)):
                        p_off = sec_start + 8 + i * 8
                        if p_off + 8 > len(data):
                            break
                        pid, offset = struct.unpack_from("<II", data, p_off)
                        val_pos = sec_start + offset
                        if val_pos + 12 <= len(data):
                            ptype = struct.unpack_from("<I", data, val_pos)[0]
                            if ptype == 64:  # VT_FILETIME
                                props[pid] = struct.unpack_from("<Q", data, val_pos + 4)[0]
                    for pid in (12, 13):
                        if pid in props and props[pid] > 0:
                            us = (props[pid] - 116444736000000000) // 10
                            dt_utc = datetime(1970, 1, 1, tzinfo=timezone.utc) + timedelta(microseconds=us)
                            if 2000 <= dt_utc.year <= 2100:
                                return dt_utc.astimezone(tz_sp)
        except Exception:
            pass

    # 3. Fallback: data/hora do último commit do arquivo no Git
    try:
        out = subprocess.check_output(
            ["git", "log", "-1", "--format=%cI", "--", filepath],
            stderr=subprocess.DEVNULL,
            text=True,
        ).strip()
        if out:
            return datetime.fromisoformat(out).astimezone(tz_sp)
    except Exception:
        pass

    return datetime.now(tz_sp)


def read_excel_rows(filepath, target_sheet_hints=None):
    ext = os.path.splitext(filepath)[1].lower()
    if ext == ".xlsx":
        wb = openpyxl.load_workbook(filepath, data_only=True)
        sheet_name = wb.sheetnames[0]
        if target_sheet_hints:
            for name in wb.sheetnames:
                if any(hint in name for hint in target_sheet_hints):
                    sheet_name = name
                    break
        ws = wb[sheet_name]
        return [[cell if cell is not None else "" for cell in row] for row in ws.iter_rows(values_only=True)]
    else:
        wb = xlrd.open_workbook(filepath)
        sheet_name = wb.sheet_names()[0]
        if target_sheet_hints:
            for name in wb.sheet_names():
                if any(hint in name for hint in target_sheet_hints):
                    sheet_name = name
                    break
        ws = wb.sheet_by_name(sheet_name)
        return [[ws.cell_value(r, c) for c in range(ws.ncols)] for r in range(ws.nrows)]


def find_input_files():
    if not os.path.isdir(PASTA_ALVO):
        raise FileNotFoundError(f"Pasta '{PASTA_ALVO}' não encontrada.")

    rev_file = None
    stock_candidates = []

    for fname in os.listdir(PASTA_ALVO):
        if fname.lower().startswith("x"):
            continue
        low = fname.lower()
        full = os.path.join(PASTA_ALVO, fname)
        if not os.path.isfile(full):
            continue

        if ("revis" in low) and low.endswith((".xlsx", ".xls")):
            rev_file = full
        elif ("estoque_pecas" in low or "estoque pecas" in low) and low.endswith((".xlsx", ".xls")):
            stock_candidates.append(full)

    if not rev_file:
        raise FileNotFoundError("Planilha 'Peças de Revisão.xlsx' não encontrada em Pós-Vendas/.")
    if not stock_candidates:
        raise FileNotFoundError("Planilha 'estoque_pecas.xlsx' ou '.xls' não encontrada em Pós-Vendas/.")

    stock_candidates.sort(key=lambda p: (os.path.getmtime(p), p.endswith(".xlsx")), reverse=True)
    return rev_file, stock_candidates[0]


def parse_services(filepath):
    rows = read_excel_rows(filepath)
    if not rows:
        return []

    headers = [str(h).strip() for h in rows[0]]
    srv_col, qtd_col, ref_col, desc_col = 0, 1, 2, 3

    for idx, h in enumerate(headers):
        h_up = h.upper()
        if re.search(r"SERVI[ÇC]O", h_up):
            srv_col = idx
        elif re.search(r"QTD|QTDE", h_up):
            qtd_col = idx
        elif "REF" in h_up:
            ref_col = idx
        elif "DESC" in h_up:
            desc_col = idx

    items = []
    for r in rows[1:]:
        if len(r) <= max(srv_col, ref_col):
            continue
        srv = str(r[srv_col] or "").strip()
        ref = str(r[ref_col] or "").strip()
        if not srv or not ref:
            continue

        try:
            qtd = float(r[qtd_col]) if len(r) > qtd_col and r[qtd_col] != "" else 1.0
        except (ValueError, TypeError):
            qtd = 1.0

        desc = str(r[desc_col] or "").strip() if len(r) > desc_col else ""
        items.append({
            "service": srv,
            "qtdReq": qtd,
            "refOriginal": ref,
            "refNorm": normalize_ref(ref),
            "description": desc,
        })
    return items


def parse_stock(filepath):
    rows = read_excel_rows(filepath, target_sheet_hints=["RPR053", "ListaPreco"])
    ref_col, qtd_col, val_col = 1, 10, 14

    for r in rows[:25]:
        for idx, cell in enumerate(r):
            c_str = str(cell).upper()
            if "REFERÊNCIA" in c_str or "REFERENCIA" in c_str or c_str == "REF":
                ref_col = idx
            elif "ESTOQUE" in c_str or "SALDO" in c_str or "QTD" in c_str:
                qtd_col = idx
            elif "PREÇO" in c_str or "PRECO" in c_str or "VALOR" in c_str:
                val_col = idx

    stock_map = {}
    for r in rows:
        if len(r) <= ref_col:
            continue
        raw_ref = str(r[ref_col] or "").strip()
        if (
            not raw_ref
            or "REFERÊNCIA" in raw_ref.upper()
            or "REFERENCIA" in raw_ref.upper()
            or "Empresa:" in raw_ref
            or "Estoque:" in raw_ref
            or "Class ABC:" in raw_ref
        ):
            continue

        ref_norm = normalize_ref(raw_ref)
        if not ref_norm:
            continue

        try:
            qtd = float(r[qtd_col]) if len(r) > qtd_col and r[qtd_col] != "" else 0.0
        except (ValueError, TypeError):
            qtd = 0.0

        try:
            val = float(r[val_col]) if len(r) > val_col and r[val_col] != "" else 0.0
        except (ValueError, TypeError):
            val = 0.0

        if ref_norm not in stock_map:
            stock_map[ref_norm] = {"qtdDisp": 0.0, "valorUnit": 0.0}
        stock_map[ref_norm]["qtdDisp"] += qtd
        stock_map[ref_norm]["valorUnit"] = max(stock_map[ref_norm]["valorUnit"], val)

    return stock_map


def draw_header_footer(c, page_width, page_height, page_num, total_pages, footer_left_text):
    # Cabeçalho
    c.setStrokeColor(colors.HexColor("#1F497D"))
    c.setLineWidth(1)
    c.line(10, page_height - 25, page_width - 10, page_height - 25)

    c.setFont("Helvetica-Bold", 9.5)
    c.setFillColor(colors.HexColor("#1F497D"))
    c.drawString(10, page_height - 18, "Citroën Le Mans - Tabela Estoque Peças de Revisão")

    # Rodapé
    c.setStrokeColor(colors.HexColor("#CCCCCC"))
    c.setLineWidth(0.5)
    c.line(10, 22, page_width - 10, 22)

    c.setFont("Helvetica", 7.5)
    c.setFillColor(colors.HexColor("#555555"))
    c.drawString(10, 10, footer_left_text)
    c.drawRightString(page_width - 10, 10, f"Página {page_num} de {total_pages}")


def generate_pdf(consolidated_data, stock_filepath):
    page_width, page_height = landscape(A4)  # 841.89 x 595.28 pt
    stock_dt = get_stock_file_datetime(stock_filepath)
    stock_filename = os.path.basename(stock_filepath)
    footer_left_text = f"Posição do estoque ({stock_filename}): {stock_dt.strftime('%d/%m/%Y às %H:%M')}"

    unique_services = sorted(list({item["service"] for item in consolidated_data}), key=natural_sort_key)

    col_widths = [185, 45, 95, 327, 45, 75, 50]  # soma = 822 pt
    row_height = 14.5
    header_height = 17.0
    table_gap = 12.0

    pages_content = []
    current_page_blocks = []
    current_top_y = 32.0

    for srv_idx, srv_name in enumerate(unique_services):
        group_items = [i for i in consolidated_data if i["service"] == srv_name]
        est_height = header_height + len(group_items) * row_height + table_gap

        if current_top_y + est_height > page_height - 28 and current_top_y > 35:
            pages_content.append(current_page_blocks)
            current_page_blocks = []
            current_top_y = 32.0

        remaining = list(group_items)
        while remaining:
            avail_h = (page_height - 28) - current_top_y - header_height
            max_rows = max(1, int(avail_h // row_height))
            chunk = remaining[:max_rows]
            remaining = remaining[max_rows:]

            current_page_blocks.append((srv_idx, srv_name, chunk))
            current_top_y += header_height + len(chunk) * row_height + table_gap

            if remaining:
                pages_content.append(current_page_blocks)
                current_page_blocks = []
                current_top_y = 32.0

    if current_page_blocks:
        pages_content.append(current_page_blocks)

    total_pages = 1 + len(pages_content)

    c = canvas.Canvas(ARQUIVO_SAIDA, pagesize=landscape(A4))
    c.setTitle("Citroën Le Mans - Tabela Estoque Peças de Revisão")

    # ==========================================
    # PÁGINA 1: ÍNDICE INTERATIVO DE SERVIÇOS
    # ==========================================
    c.bookmarkPage("pagina_menu")
    draw_header_footer(c, page_width, page_height, 1, total_pages, footer_left_text)

    c.setFont("Helvetica-Bold", 13)
    c.setFillColor(colors.HexColor("#1F497D"))
    c.drawString(10, page_height - 42, "CITROËN LE MANS — ÍNDICE INTERATIVO DE SERVIÇOS")

    c.setFont("Helvetica", 8)
    c.setFillColor(colors.HexColor("#555555"))
    c.drawString(
        10,
        page_height - 54,
        "Clique em qualquer serviço abaixo para ir diretamente para a sua tabela de peças em estoque. Para retornar a este menu, utilize o botão ⬆ MENU nas tabelas.",
    )

    total_services = len(unique_services)
    cols_count = 3
    num_rows = (total_services + cols_count - 1) // cols_count
    idx_col_w = 274.0
    idx_row_h = 18.0
    start_top_y = 64.0

    for r_idx in range(num_rows):
        for c_idx in range(cols_count):
            item_idx = c_idx * num_rows + r_idx
            if item_idx >= total_services:
                continue

            srv_name = unique_services[item_idx]
            label = truncate_text(c, f"{item_idx + 1}. {srv_name}", "Helvetica-Bold", 7.5, idx_col_w - 8)

            x = 10 + c_idx * idx_col_w
            y_top = start_top_y + r_idx * idx_row_h
            y_bottom = page_height - y_top - idx_row_h

            c.setFillColor(colors.HexColor("#F0F4F9"))
            c.setStrokeColor(colors.HexColor("#1F497D"))
            c.setLineWidth(0.5)
            c.rect(x, y_bottom, idx_col_w, idx_row_h, fill=1, stroke=1)

            c.setFont("Helvetica-Bold", 7.5)
            c.setFillColor(colors.HexColor("#1F497D"))
            c.drawString(x + 4, y_bottom + 6, label)

            c.linkRect("", f"srv_{item_idx}", (x, y_bottom, x + idx_col_w, y_bottom + idx_row_h), relative=0, thickness=0)

    c.showPage()

    # ==========================================
    # PÁGINAS 2+: TABELAS POR SERVIÇO
    # ==========================================
    bookmarked_services = set()

    for page_idx, blocks in enumerate(pages_content, start=2):
        draw_header_footer(c, page_width, page_height, page_idx, total_pages, footer_left_text)
        cur_top_y = 32.0

        for srv_idx, srv_name, chunk in blocks:
            if srv_idx not in bookmarked_services:
                c.bookmarkPage(f"srv_{srv_idx}")
                bookmarked_services.add(srv_idx)

            head_srv = truncate_text(c, srv_name, "Helvetica-Bold", 7.2, col_widths[0] - 6)
            table_data = [[head_srv, "QTD REQ", "REFERÊNCIA", "DESCRIÇÃO PEÇA", "QTD DISP", "VALOR UNIT.", "⬆ MENU"]]

            zero_rows = []
            for r_i, item in enumerate(chunk, start=1):
                c_srv = truncate_text(c, item["service"], "Helvetica", 6.8, col_widths[0] - 6)
                c_req = format_qty(item["qtdReq"])
                c_ref = truncate_text(c, item["refOriginal"], "Helvetica", 6.8, col_widths[2] - 6)
                c_desc = truncate_text(c, item["description"], "Helvetica", 6.8, col_widths[3] - 6)
                c_disp = format_qty(item["qtdDisp"])
                c_val = format_brl(item["valorUnit"])

                if item["qtdDisp"] == 0:
                    zero_rows.append(r_i)

                table_data.append([c_srv, c_req, c_ref, c_desc, c_disp, c_val, "⬆ MENU"])

            row_heights = [header_height] + [row_height] * len(chunk)
            tbl = Table(table_data, colWidths=col_widths, rowHeights=row_heights)

            style_cmds = [
                ("FONTNAME", (0, 0), (-1, 0), "Helvetica-Bold"),
                ("FONTSIZE", (0, 0), (-1, 0), 7.2),
                ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#1F497D")),
                ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
                ("ALIGN", (0, 0), (-1, 0), "CENTER"),
                ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
                ("FONTNAME", (0, 1), (-1, -1), "Helvetica"),
                ("FONTSIZE", (0, 1), (-1, -1), 6.8),
                ("TEXTCOLOR", (0, 1), (-1, -1), colors.HexColor("#1E293B")),
                ("ALIGN", (0, 1), (0, -1), "LEFT"),
                ("ALIGN", (1, 1), (1, -1), "CENTER"),
                ("ALIGN", (2, 1), (2, -1), "LEFT"),
                ("ALIGN", (3, 1), (3, -1), "LEFT"),
                ("ALIGN", (4, 1), (4, -1), "CENTER"),
                ("ALIGN", (5, 1), (5, -1), "RIGHT"),
                ("ALIGN", (6, 1), (6, -1), "CENTER"),
                ("BACKGROUND", (6, 1), (6, -1), colors.HexColor("#183862")),
                ("TEXTCOLOR", (6, 1), (6, -1), colors.white),
                ("FONTNAME", (6, 1), (6, -1), "Helvetica-Bold"),
                ("GRID", (0, 0), (-1, -1), 0.3, colors.HexColor("#CBD5E1")),
                ("LEFTPADDING", (0, 0), (-1, -1), 3),
                ("RIGHTPADDING", (0, 0), (-1, -1), 3),
                ("TOPPADDING", (0, 0), (-1, -1), 1),
                ("BOTTOMPADDING", (0, 0), (-1, -1), 1),
            ]

            for r_i in range(1, len(table_data)):
                if r_i % 2 == 0:
                    style_cmds.append(("BACKGROUND", (0, r_i), (5, r_i), colors.HexColor("#F8FAFC")))

            for r_i in zero_rows:
                style_cmds.append(("TEXTCOLOR", (4, r_i), (4, r_i), colors.HexColor("#FF0000")))
                style_cmds.append(("FONTNAME", (4, r_i), (4, r_i), "Helvetica-Bold"))

            tbl.setStyle(TableStyle(style_cmds))

            total_tbl_h = sum(row_heights)
            y_bottom = page_height - cur_top_y - total_tbl_h
            tbl.wrapOn(c, sum(col_widths), total_tbl_h)
            tbl.drawOn(c, 10, y_bottom)

            menu_x1 = 10 + sum(col_widths[:6])
            menu_x2 = menu_x1 + col_widths[6]
            for r_i in range(1, len(table_data)):
                row_y_top = page_height - cur_top_y - header_height - (r_i - 1) * row_height
                row_y_bot = row_y_top - row_height
                c.linkRect("", "pagina_menu", (menu_x1, row_y_bot, menu_x2, row_y_top), relative=0, thickness=0)

            cur_top_y += total_tbl_h + table_gap

        c.showPage()

    c.save()
    print(f"PDF gerado com sucesso: {ARQUIVO_SAIDA} ({total_pages} páginas) | {footer_left_text}")


def main():
    rev_file, stock_file = find_input_files()
    print(f"Lendo revisão: {rev_file}")
    print(f"Lendo estoque: {stock_file}")

    services = parse_services(rev_file)
    stock = parse_stock(stock_file)

    if not services:
        raise ValueError("Nenhum item válido encontrado na planilha de revisão.")

    consolidated = []
    for item in services:
        st = stock.get(item["refNorm"], {"qtdDisp": 0.0, "valorUnit": 0.0})
        consolidated.append({
            "service": item["service"],
            "qtdReq": item["qtdReq"],
            "refOriginal": item["refOriginal"],
            "description": item["description"],
            "qtdDisp": st["qtdDisp"],
            "valorUnit": st["valorUnit"],
        })

    generate_pdf(consolidated, stock_file)


if __name__ == "__main__":
    main()
