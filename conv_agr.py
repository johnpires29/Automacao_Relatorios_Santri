import zipfile
import xml.etree.ElementTree as ET
import openpyxl
import os

# ============================================================
# CONFIGURAÇÃO DE CAMINHOS
# ============================================================
PASTA = r"C:\Users\capital\Desktop\JOHN\1. INDICADORES\3. RELATÓRIOS DIÁRIOS"

arquivo_original = os.path.join(PASTA, "GERAL_AGREG_DIA.ods")
arquivo_final    = os.path.join(PASTA, "GERAL_AGREG_DIA_FINAL.xlsx")

# Namespaces do ODS
NS = {
    "table": "urn:oasis:names:tc:opendocument:xmlns:table:1.0",
    "office": "urn:oasis:names:tc:opendocument:xmlns:office:1.0",
    "text":  "urn:oasis:names:tc:opendocument:xmlns:text:1.0",
}

# ============================================================
# LEITURA DIRETA DO XML INTERNO DO ODS
# ============================================================
def ler_celula(cell):
    """Extrai o texto de uma célula com segurança."""
    try:
        partes = cell.findall(".//text:p", NS)
        if partes:
            return " ".join((p.text or "") for p in partes).strip()
    except Exception:
        pass
    return ""

def converter_ods_para_xlsx(arquivo_entrada, arquivo_saida):
    try:
        print(f"Lendo: {arquivo_entrada}")

        # ODS é um ZIP — lemos o content.xml diretamente
        with zipfile.ZipFile(arquivo_entrada, "r") as z:
            with z.open("content.xml") as f:
                tree = ET.parse(f)
                root = tree.getroot()

        wb = openpyxl.Workbook()
        wb.remove(wb.active)

        sheets = root.findall(".//table:table", NS)
        print(f"Abas encontradas: {[s.attrib.get('{urn:oasis:names:tc:opendocument:xmlns:table:1.0}name') for s in sheets]}")

        for sheet in sheets:
            nome_aba = sheet.attrib.get(
                "{urn:oasis:names:tc:opendocument:xmlns:table:1.0}name", "Sheet"
            )
            # Excel limita nome de aba a 31 caracteres
            nome_aba = nome_aba[:31]
            ws = wb.create_sheet(title=nome_aba)
            print(f"  → Processando aba: '{nome_aba}'")

            linhas = sheet.findall("table:table-row", NS)
            total  = 0

            for row in linhas:
                linha = []
                cells = row.findall("table:table-cell", NS)

                for cell in cells:
                    # Lida com células repetidas (ex: 10 células vazias)
                    repeat = int(cell.attrib.get(
                        "{urn:oasis:names:tc:opendocument:xmlns:table:1.0}number-columns-repeated", 1
                    ))
                    valor = ler_celula(cell)
                    linha.extend([valor] * repeat)

                # Remove colunas vazias do final
                while linha and linha[-1] == "":
                    linha.pop()

                if linha:  # ignora linhas totalmente vazias
                    ws.append(linha)
                    total += 1

            print(f"     ✔ {total} linhas gravadas")

        wb.save(arquivo_saida)
        print(f"\n✅ Sucesso! Arquivo salvo em:\n   {arquivo_saida}")

    except FileNotFoundError:
        print(f"\n❌ Arquivo não encontrado:\n   {arquivo_entrada}")

    except Exception as e:
        import traceback
        print(f"\n❌ Erro: {e}")
        print(traceback.format_exc())

# ============================================================
# EXECUÇÃO
# ============================================================
converter_ods_para_xlsx(arquivo_original, arquivo_final)