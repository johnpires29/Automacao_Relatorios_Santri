import os
import time
import zipfile
import xml.etree.ElementTree as ET
import openpyxl
import pyautogui
from pathlib import Path
from pywinauto import Application

# ============================================================
# 1. CONFIGURAÇÃO DE CAMINHOS
# ============================================================

# ERP
PATH_ERP = r"C:\Santri\adm.exe"

# Caminho base:
# script.py estará dentro:
# RELATORIOS_DIARIOS\1.Automacoes\

# parent  -> 1.Automacoes
# parent.parent -> RELATORIOS_DIARIOS

BASE_DIR = Path(__file__).resolve().parent.parent

# Arquivo de marcas
PATH_MARCAS = r"C:\Users\capital\Desktop\JOHN\2. LISTAS PARA RELATORIOS\MARCAS_SUV_SW.txt"

# ================= RELATÓRIOS =================

Relatorios = {
    "1": BASE_DIR / "PEDIDOS_DIA.ods",
    "2": BASE_DIR / "GERAL_DIA.ods",
    "3": BASE_DIR / "REL_PTS_DIA.ods",
    "4": BASE_DIR / "GERAL_AGREG_DIA.ods",
}

# ================= XML ODS =================

NS = {
    "table": "urn:oasis:names:tc:opendocument:xmlns:table:1.0",
    "office": "urn:oasis:names:tc:opendocument:xmlns:office:1.0",
    "text": "urn:oasis:names:tc:opendocument:xmlns:text:1.0",
}

# ============================================================
# 2. CONVERSÃO ODS → XLSX
# ============================================================
def ler_celula(cell):
    try:
        partes = cell.findall(".//text:p", NS)
        if partes:
            return " ".join((p.text or "") for p in partes).strip()
    except Exception:
        pass
    return ""

def ler_celula(cell):
    try:
        partes = cell.findall(".//text:p", NS)
        if partes:
            return " ".join((p.text or "") for p in partes).strip()
    except Exception:
        pass
    return ""

def converter_ods_para_xlsx(nome_base):

    arquivo_entrada = BASE_DIR / f"{nome_base}.ods"
    arquivo_saida = BASE_DIR / f"{nome_base}_FINAL.xlsx"

    try:
        if not arquivo_entrada.exists():
            print(f"⚠️ Arquivo {nome_base}.ods não encontrado.")
            return

        with zipfile.ZipFile(arquivo_entrada, "r") as z:
            with z.open("content.xml") as f:
                tree = ET.parse(f)
                root = tree.getroot()

        wb = openpyxl.Workbook()
        wb.remove(wb.active)

        sheets = root.findall(".//table:table", NS)

        for sheet in sheets:

            nome_aba = (
                sheet.attrib.get(
                    "{urn:oasis:names:tc:opendocument:xmlns:table:1.0}name",
                    "Sheet"
                )
            )[:31]

            ws = wb.create_sheet(title=nome_aba)

            for row in sheet.findall("table:table-row", NS):

                linha = []

                for cell in row.findall("table:table-cell", NS):

                    repeat = int(
                        cell.attrib.get(
                            "{urn:oasis:names:tc:opendocument:xmlns:table:1.0}number-columns-repeated",
                            1
                        )
                    )

                    valor = ler_celula(cell)

                    linha.extend([valor] * repeat)

                while linha and linha[-1] == "":
                    linha.pop()

                if linha:
                    ws.append(linha)

        wb.save(arquivo_saida)

        print(f"✅ Convertido: {nome_base}_FINAL.xlsx")

    except Exception as e:
        print(f"❌ Erro ao converter {nome_base}: {e}")

# ============================================================
# 3. AUTOMAÇÃO ERP
# ============================================================
def manipular_janela_windows(caminho):
    time.sleep(0.6)
    pyautogui.write(caminho)
    time.sleep(0.6)
    pyautogui.press('enter')
    time.sleep(0.6)

def executar_automacao():
    print("🚀 Iniciando Automação...")

    os.startfile(PATH_ERP)
    time.sleep(6)

    # LOGIN
    pyautogui.press('enter')
    time.sleep(0.3)
    pyautogui.write("3532")
    pyautogui.press('tab')
    pyautogui.write("kelly08")
    pyautogui.press('enter')
    time.sleep(6)
    
    
    # ========================================================
    # RELATÓRIO 1_Pedidos_dia
    # ========================================================
    print("📊 Relatório 1...")

    pyautogui.hotkey('alt', 'r')
    time.sleep(0.6)
    pyautogui.press('v')
    time.sleep(0.6)
    pyautogui.press('enter')
    time.sleep(0.6)
    pyautogui.press('e')
    time.sleep(0.6)

    # 🔥 DATA 
    print("📅 Preenchendo datas...")

    # DATA INICIAL
    pyautogui.click(x=1009, y=366)
    time.sleep(0.4)
    pyautogui.press('h')
    pyautogui.press('enter')
    time.sleep(1)

    # DATA FINAL
    pyautogui.click(x=1097, y=366)
    time.sleep(0.5)
    pyautogui.press('h')
    pyautogui.press('enter')
    time.sleep(0.5) 

    # DEPARTAMENTO
    pyautogui.click(x=971, y=533)
    pyautogui.write("vendas capital")
    pyautogui.press('enter')
    time.sleep(0.4)
    pyautogui.press('enter')
    time.sleep(0.4)
    
    # EMPRESA DO VENDEDOR
    pyautogui.click(x=970, y=602)
    pyautogui.write("capital")
    pyautogui.press('enter')
    time.sleep(0.3)
    pyautogui.press('enter')
    time.sleep(0.3)
    
    # VENDEDOR
    pyautogui.click(x=989, y=254)
    pyautogui.click(x=972, y=300)
    pyautogui.write('capital atacadista')
    pyautogui.press('enter')
    time.sleep(0.5)
    pyautogui.press('down')
    pyautogui.press('enter')
    time.sleep(0.5)
    pyautogui.click(x=952, y=280)
    time.sleep(0.5)


    manipular_janela_windows(PATH_MARCAS)

    pyautogui.hotkey('alt', 'p')
    time.sleep(5)
    pyautogui.hotkey('alt', 'l')
    time.sleep(0.5)
    pyautogui.press('down')
    pyautogui.press('enter')
    time.sleep(0.5)
    pyautogui.press('enter')
    
    
    print("Salvando Rel_1...")
    caminho_ods_1 = Relatorios["1"]
    manipular_janela_windows(caminho_ods_1)
    time.sleep(0.6)
    

    pyautogui.press('enter')
    time.sleep(2)
    pyautogui.press('enter')
    time.sleep(2)
    
    # ======================================
    # RELATÓRIO 2_Litros_dia
    # ========================================
    print("📊 Relatório 2...")

    pyautogui.hotkey('alt', 'r')
    time.sleep(0.5)
    pyautogui.press('v')
    time.sleep(0.5)
    pyautogui.press('enter')
    time.sleep(0.5)
    pyautogui.press('n')
    time.sleep(1.5)

    # DATA de recebimento
    print("📅 Preenchendo datas...")

 # DATA INICIAL
    pyautogui.click(x=1020, y=370)
    time.sleep(0.4)
    pyautogui.press('h')
    pyautogui.press('enter')
    time.sleep(1)

    # DATA FINAL
    pyautogui.click(x=1104, y=371)
    time.sleep(0.3)
    pyautogui.press('h')
    pyautogui.press('enter')
    time.sleep(0.3)
    
    # AGRUPADOR
    pyautogui.click(x=610, y=304)
    time.sleep(0.4)
    
     # Vendedor
    pyautogui.click(x=979, y=493)
    time.sleep(0.4)
    pyautogui.write('capital atacadista')
    pyautogui.press('enter')
    time.sleep(0.4)
    pyautogui.press('down')
    pyautogui.press('enter')
    pyautogui.sleep(0.4)
    pyautogui.click(x=960, y=475)   
    pyautogui.sleep(0.4)
    
    # Depart_venda
    pyautogui.click(x=979, y=810)
    pyautogui.write("vendas capital")
    pyautogui.press('enter', presses=2, interval=0.3)
    time.sleep(0.3)

    
     # ABA PRODUTOS
    pyautogui.click(x=776, y=327)
    time.sleep(0.3)
    
    # LISTA_PRODUTOS_SUV_SW
    manipular_janela_windows(PATH_MARCAS)
    
    pyautogui.click(x=876, y=827, button='right')
    pyautogui.press('down', presses=4, interval=0.3)
    pyautogui.press('enter')
    pyautogui.hotkey('ctrl', 'a')
    time.sleep(0.6)
    pyautogui.press('delete')
    pyautogui.write(PATH_MARCAS)
    time.sleep(0.6)
    pyautogui.press('enter')

    # PROCESSAR_EXPORTAR
    pyautogui.hotkey('alt', 'p')
    time.sleep(4)
    pyautogui.hotkey('alt', 'l')
    pyautogui.press('enter')
    time.sleep(0.4)
    pyautogui.press('delete')
    time.sleep(0.4)
    
    print("Salvando Rel_2...")
    caminho_ods_2 = Relatorios["2"]
    manipular_janela_windows(caminho_ods_2)
    time.sleep(0.6)
   
    time.sleep(0.5)
    pyautogui.press('enter')
    time.sleep(1)
    pyautogui.press('enter')
    time.sleep(1)
    
  # ===================================
    # RELATÓRIO 3_PTS_DIA
    # ===================================
    
    # PROCESSAR_EXPORTAR_3
    pyautogui.hotkey('alt', 'l')
    time.sleep(0.5)
    pyautogui.press('down')
    pyautogui.press('enter')
    time.sleep(0.3)
    pyautogui.press('delete')
    time.sleep(0.5)
    
    print("Salvando Rel_3...")
    caminho_ods_3 = Relatorios["3"]
    manipular_janela_windows(caminho_ods_3)
    time.sleep(0.6)
    
    time.sleep(0.4)
    pyautogui.press('enter')       
    time.sleep(1)   
    pyautogui.press('enter')
    

    # ===================================
    # RELATÓRIO 4_AGREG_DIA
    # ===================================
    
    pyautogui.click(x=613, y=224)
    time.sleep(0.2)
    pyautogui.click(x=983, y=808)
    
    # PROCESSAR_EXPORTAR_3
    pyautogui.hotkey('alt', 'p')
    time.sleep(3)
    pyautogui.hotkey('alt', 'l')
    pyautogui.press('enter')
    time.sleep(0.1)
    pyautogui.press('delete')
    
    print("Salvando Rel_4...")
    caminho_ods_4 = Relatorios["4"]
    manipular_janela_windows(caminho_ods_4)
    time.sleep(0.6)

    pyautogui.press('enter')
    time.sleep(1)
    pyautogui.press('enter')
    time.sleep(0.5)

    # ========================================================
    # CONVERSÃO
    # ========================================================
    print("🔄 Convertendo arquivos...")
    converter_ods_para_xlsx("PEDIDOS_DIA")
    converter_ods_para_xlsx("GERAL_DIA")
    converter_ods_para_xlsx("REL_PTS_DIA")
    converter_ods_para_xlsx("GERAL_AGREG_DIA") 
    
    print("Abrindo Planilha...")
    time.sleep(0.6)
    os.startfile(r"C:\Users\capital\Desktop\JOHN\1. INDICADORES\2. INDICADORES_MENSAL\5. MAIO_2026\5. INDICADORES_MAI_2026.xlsm")   

    print("✅ FINALIZADO COM SUCESSO!") 

    # ============================================================
    # EXECUÇÃO
    # ============================================================
if __name__ == "__main__":
    executar_automacao()
    
      