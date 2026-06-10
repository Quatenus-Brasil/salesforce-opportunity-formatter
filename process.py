import sys
import csv
import os
from decimal import Decimal, InvalidOperation
from datetime import datetime, timedelta
from openpyxl import load_workbook, Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side

DATA_DIR = os.environ.get("DATA_DIR", "/app/data")
INPUT_DIR = os.environ.get("INPUT_DIR", "/app/input")
OUTPUT_DIR = os.environ.get("OUTPUT_DIR", "/app/output")


def normalize_header(value):
    if value is None:
        return ""
    return " ".join(str(value).strip().lower().split())


def find_column_index(headers, *candidates):
    normalized_headers = [normalize_header(header) for header in headers]
    for candidate in candidates:
        normalized_candidate = normalize_header(candidate)
        for index, header in enumerate(normalized_headers):
            if normalized_candidate == header or normalized_candidate in header:
                return index
    return None


def parse_amount(value):
    if value is None:
        return Decimal("0")

    if isinstance(value, (int, float)):
        return Decimal(str(value))

    text = str(value).strip()
    if not text:
        return Decimal("0")

    text = text.replace("R$", "").replace(" ", "")
    if "," in text and "." in text:
        text = text.replace(".", "").replace(",", ".")
    elif "," in text:
        text = text.replace(",", ".")

    try:
        return Decimal(text)
    except InvalidOperation:
        print(f"  [AVISO] Valor Líquido inválido ignorado: '{value}'")
        return Decimal("0")


def resolve_owner_id(prop_cs_ref, users_by_id, users_by_name, cliente):
    if prop_cs_ref in users_by_id:
        return prop_cs_ref

    if prop_cs_ref in users_by_name:
        return users_by_name[prop_cs_ref]

    lowered_ref = prop_cs_ref.strip().lower()
    for name, user_id in users_by_name.items():
        if name.strip().lower() == lowered_ref:
            return user_id

    print(f"  [AVISO] Proprietário CS '{prop_cs_ref}' não encontrado em usuarios.csv (cliente: '{cliente}')")
    return prop_cs_ref


def format_amount_for_salesforce(value):
    return f"{value.quantize(Decimal('0.01')):.2f}"

def detect_encoding(path):
    for enc in ("utf-8-sig", "utf-8", "latin-1", "cp1252", "iso-8859-1"):
        try:
            with open(path, encoding=enc) as f:
                f.read()
            return enc
        except (UnicodeDecodeError, LookupError):
            continue
    return "latin-1"

def detect_delimiter(path, encoding):
    with open(path, encoding=encoding) as f:
        sample = f.read(4096)
    sniffer = csv.Sniffer()
    try:
        dialect = sniffer.sniff(sample, delimiters=",;\t|")
        return dialect.delimiter
    except csv.Error:
        return "," if sample.count(",") >= sample.count(";") else ";"

def open_csv(path):
    enc = detect_encoding(path)
    delim = detect_delimiter(path, enc)
    print(f"  Encoding: {enc} | Separador: '{delim}'")
    f = open(path, newline="", encoding=enc)
    return csv.DictReader(f, delimiter=delim)

def find_input_excel():
    for f in os.listdir(INPUT_DIR):
        if f.endswith(".xlsx") or f.endswith(".xls"):
            return os.path.join(INPUT_DIR, f)
    print("[ERRO] Nenhum arquivo Excel encontrado na pasta /app/input")
    sys.exit(1)

def load_accounts_csv():
    path = os.path.join(DATA_DIR, "contas.csv")
    if not os.path.exists(path):
        print(f"[ERRO] Arquivo não encontrado: {path}")
        sys.exit(1)
    accounts = {}
    reader = open_csv(path)
    print(f"  Colunas em contas.csv: {reader.fieldnames}")
    for row in reader:
        vals = list(row.values())
        if len(vals) < 3:
            continue
        nome, id_conta, prop_cs = vals[0].strip(), vals[1].strip(), vals[2].strip()
        accounts[nome] = {"nome": nome, "id_conta": id_conta, "prop_cs_id": prop_cs}
    return accounts

def load_users_csv():
    path = os.path.join(DATA_DIR, "usuarios.csv")
    if not os.path.exists(path):
        print(f"[ERRO] Arquivo não encontrado: {path}")
        sys.exit(1)
    users = {}
    reader = open_csv(path)
    print(f"  Colunas em usuarios.csv: {reader.fieldnames}")
    for row in reader:
        vals = list(row.values())
        if vals:
            users[vals[0].strip()] = row
    return users

def style_header(cell):
    cell.font = Font(name="Arial", bold=True, color="FFFFFF", size=11)
    cell.fill = PatternFill("solid", start_color="1F4E79")
    cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    thin = Side(style="thin", color="FFFFFF")
    cell.border = Border(left=thin, right=thin, top=thin, bottom=thin)

def style_row(cell, row_idx):
    color = "EBF3FB" if row_idx % 2 == 0 else "FFFFFF"
    cell.fill = PatternFill("solid", start_color=color)
    cell.alignment = Alignment(vertical="center", wrap_text=True)
    thin = Side(style="thin", color="D0D0D0")
    cell.border = Border(left=thin, right=thin, top=thin, bottom=thin)
    cell.font = Font(name="Arial", size=10)

def main():
    excel_path = find_input_excel()
    print(f"[1/4] Lendo Excel de entrada: {excel_path}")
    wb_in = load_workbook(excel_path)
    ws_in = wb_in.active

    headers = [cell.value for cell in ws_in[1]]
    print(f"  Colunas encontradas: {headers}")

    cliente_col = find_column_index(headers, "Cliente")
    contrato_col = find_column_index(headers, "Contrato")
    valor_col = find_column_index(headers, "Valor Líquido", "Valor Liquido")

    missing_columns = []
    if cliente_col is None:
        missing_columns.append("Cliente")
    if contrato_col is None:
        missing_columns.append("Contrato")
    if valor_col is None:
        missing_columns.append("Valor Líquido")

    if missing_columns:
        print(f"[ERRO] Coluna(s) obrigatória(s) não encontrada(s) no Excel: {', '.join(missing_columns)}")
        sys.exit(1)

    clientes = {}
    for row in ws_in.iter_rows(min_row=2, values_only=True):
        cliente_value = row[cliente_col]
        if not cliente_value:
            continue

        cliente = str(cliente_value).strip()
        if not cliente:
            continue

        contrato_value = row[contrato_col]
        contrato = str(contrato_value).strip() if contrato_value else ""
        valor = parse_amount(row[valor_col])

        if cliente not in clientes:
            clientes[cliente] = {
                "contratos": [],
                "contratos_seen": set(),
                "amount": Decimal("0"),
            }

        if contrato and contrato not in clientes[cliente]["contratos_seen"]:
            clientes[cliente]["contratos"].append(contrato)
            clientes[cliente]["contratos_seen"].add(contrato)

        clientes[cliente]["amount"] += valor

    print(f"  {len(clientes)} cliente(s) único(s) encontrado(s)")

    print("\n[2/4] Carregando CSV de contas...")
    accounts = load_accounts_csv()

    print("\n[3/4] Carregando CSV de usuários...")
    users = load_users_csv()
    users_by_id = {}
    users_by_name = {}
    for row in users.values():
        vals = list(row.values())
        if len(vals) >= 2:
            user_name = vals[0].strip()
            user_id = vals[1].strip()
            users_by_id[user_id] = row
            users_by_name[user_name] = user_id

    print("\n[4/4] Gerando Excel de saída...")

    data_fechamento = (datetime.now() + timedelta(days=30)).strftime("%Y-%m-%d")
    fase = "Oportunidade Criada"
    tipo = "Renovação"

    wb_out = Workbook()
    ws_out = wb_out.active
    ws_out.title = "Oportunidades"

    col_headers = [
        "Name", "AccountId", "OwnerId",
        "CloseDate", "StageName", "Description", "Amount", "Type"
    ]
    col_widths = [40, 20, 30, 20, 25, 55, 18, 18]
    ws_out.row_dimensions[1].height = 30

    for col_idx, (h, w) in enumerate(zip(col_headers, col_widths), start=1):
        cell = ws_out.cell(row=1, column=col_idx, value=h)
        style_header(cell)
        ws_out.column_dimensions[cell.column_letter].width = w

    not_found = []
    row_out = 2
    for cliente, dados_cliente in clientes.items():
        account = accounts.get(cliente)
        if not account:
            not_found.append(cliente)
            continue

        id_conta = account["id_conta"]
        prop_cs_ref = account["prop_cs_id"]
        prop_cs_id = resolve_owner_id(prop_cs_ref, users_by_id, users_by_name, cliente)

        contratos = dados_cliente["contratos"]
        descricao = "Oportunidade de renovação para os contratos: "
        descricao += ", ".join(contratos) if contratos else "Sem contrato informado"
        amount = format_amount_for_salesforce(dados_cliente["amount"])

        ws_out.row_dimensions[row_out].height = 20
        row_values = [
            cliente,
            id_conta,
            prop_cs_id,
            data_fechamento,
            fase,
            descricao,
            amount,
            tipo,
        ]
        for col_idx, val in enumerate(row_values, start=1):
            cell = ws_out.cell(row=row_out, column=col_idx, value=val)
            style_row(cell, row_out)

        row_out += 1

    ws_out.freeze_panes = "A2"
    ws_out.auto_filter.ref = "A1:H1"

    output_path = os.path.join(OUTPUT_DIR, "oportunidades_salesforce.xlsx")
    wb_out.save(output_path)

    total = row_out - 2
    print(f"\n✅ Concluído! {total} oportunidade(s) gerada(s).")
    if not_found:
        print(f"⚠️  {len(not_found)} cliente(s) não encontrado(s) em contas.csv")
        for c in not_found:
            print(f"     - {c}")
    print(f"📄 Arquivo salvo em: output/oportunidades_salesforce.xlsx")

if __name__ == "__main__":
    main()
