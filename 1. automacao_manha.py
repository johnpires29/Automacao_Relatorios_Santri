import os
import sys
import time
import zipfile
import xml.etree.ElementTree as ET
import openpyxl
import pyautogui
from pywinauto import Application

# ============================================================
# 1. CONFIGURAÇÃO DE CAMINHOS
# ============================================================
PATH_ERP = r"C:\Santri\adm.exe"
BASE_DIR = r"C:\Users\capital\Desktop\JOHN\1. INDICADORES\3. RELATORIOS_DIARIOS"
PATH_MARCAS = r"C:\Users\capital\Desktop\JOHN\2. LISTAS PARA RELATORIOS\MARCAS_SUV_SW.txt"

Relatorios = {

    "1": r"C:\Users\capital\Desktop\JOHN\1. INDICADORES\3. RELATORIOS_DIARIOS\GERAL_MES.ods",
    "2": r"C:\Users\capital\Desktop\JOHN\1. INDICADORES\3. RELATORIOS_DIARIOS\REL_PTS_MES.ods",
    "3": r"C:\Users\capital\Desktop\JOHN\1. INDICADORES\3. RELATORIOS_DIARIOS\GERAL_AGREG_MES.ods",
}


NS = {
    "table": "urn:oasis:names:tc:opendocument:xmlns:table:1.0",
    "office": "urn:oasis:names:tc:opendocument:xmlns:office:1.0",
    "text":  "urn:oasis:names:tc:opendocument:xmlns:text:1.0",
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

def converter_ods_para_xlsx(nome_base):
    arquivo_entrada = os.path.join(BASE_DIR, f"{nome_base}.ods")
    arquivo_saida = os.path.join(BASE_DIR, f"{nome_base}_FINAL.xlsx")
    
    try:
        if not os.path.exists(arquivo_entrada):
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
            nome_aba = (sheet.attrib.get("{urn:oasis:names:tc:opendocument:xmlns:table:1.0}name", "Sheet"))[:31]
            ws = wb.create_sheet(title=nome_aba)

            for row in sheet.findall("table:table-row", NS):
                linha = []
                for cell in row.findall("table:table-cell", NS):
                    repeat = int(cell.attrib.get("{urn:oasis:names:tc:opendocument:xmlns:table:1.0}number-columns-repeated", 1))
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
    time.sleep(0.9)
    pyautogui.write(caminho)
    time.sleep(0.9)
    pyautogui.press('enter')
    time.sleep(0.9)


def executar_automacao():
    print("🚀 Iniciando Automação...")

    os.startfile(PATH_ERP)
    time.sleep(4.5)

    # LOGIN # LOGIN E SENHA ALTERÁVEIS, VERIFICAR ANTES DE EXECUTAR.
    pyautogui.write("3532")
    pyautogui.press('tab')
    pyautogui.write("kelly003")
    pyautogui.press('enter')
    time.sleep(5)

    # ======================================
    # RELATÓRIO 2_Litros_MES
    # =======================================
    print("📊 Relatório 1_mes...")

    pyautogui.hotkey('alt', 'r')
    time.sleep(0.9)
    pyautogui.press('v')
    time.sleep(0.9)
    pyautogui.press('enter')
    time.sleep(0.9)
    pyautogui.press('n')
    time.sleep(2)

    # DATA de recebimento
    print("📅 Preenchendo datas...")

    # DATA INICIAL
    pyautogui.click(x=1020, y=370)
    time.sleep(0.5)
    pyautogui.press('i')
    pyautogui.press('enter')
    time.sleep(1)

    # DATA FINAL
    pyautogui.click(x=1104, y=371)
    time.sleep(0.5)
    pyautogui.press('o')
    pyautogui.press('enter')
    time.sleep(0.5)
    
    # AGRUPADOR
    pyautogui.click(x=610, y=304)
    time.sleep(0.5)
    
     # Vendedor
    pyautogui.click(x=979, y=493)
    time.sleep(0.5)
    pyautogui.write('capital atacadista')
    pyautogui.press('enter')
    time.sleep(0.3)
    pyautogui.press('down', presses=2)
    pyautogui.press('enter')
    pyautogui.sleep(0.5)
    pyautogui.click(x=960, y=475)   
    pyautogui.sleep(0.5)
    
    # Depart_venda
    pyautogui.click(x=979, y=810)
    pyautogui.write("vendas capital")
    pyautogui.press('enter', presses=2, interval=0.2)
    time.sleep(0.5)
    

    
     # ABA PRODUTOS
    pyautogui.click(x=776, y=327)
    time.sleep(0.5)
    
    # LISTA_PRODUTOS_SUV_SW
    manipular_janela_windows(PATH_MARCAS)
    
    pyautogui.click(x=876, y=827, button='right')
    pyautogui.press('down', presses=4, interval=0.2)
    pyautogui.press('enter')
    pyautogui.hotkey('ctrl', 'a')
    time.sleep(0.5)
    pyautogui.press('delete')
    pyautogui.write(PATH_MARCAS)
    time.sleep(0.5)
    pyautogui.press('enter')

    # PROCESSAR_EXPORTAR
    pyautogui.hotkey('alt', 'p')
    time.sleep(4)
    pyautogui.hotkey('alt', 'l')
    pyautogui.press('enter')
    time.sleep(0.5)
    pyautogui.hotkey('ctrl', 'a')
    pyautogui.press('delete')
    time.sleep(0.3)
    
    print("Salvando Rel_1...")
    caminho_ods_1 = Relatorios["1"]
    manipular_janela_windows(caminho_ods_1)
    time.sleep(0.6)

    pyautogui.press('enter')
    time.sleep(1)
    pyautogui.press('enter')
    

    # ===================================
    # RELATÓRIO 2_PTS_MES
    # ===================================
    
    # PROCESSAR_EXPORTAR_3
    pyautogui.hotkey('alt', 'l')
    pyautogui.press('down')
    pyautogui.press('enter')
    time.sleep(0.5)
    pyautogui.hotkey('ctrl', 'a')
    pyautogui.press('delete')
    time.sleep(0.3)
    
    print("Salvando Rel_2...")
    caminho_ods_2 = Relatorios["2"]
    manipular_janela_windows(caminho_ods_2)
    time.sleep(0.6)
    
    pyautogui.press('enter')        
    time.sleep(1)   
    pyautogui.press('enter')
    
    
    # ===================================
    # RELATÓRIO 3_AGREG_MES
    # ===================================
    
    pyautogui.click(x=613, y=224)
    time.sleep(0.5)
    pyautogui.click(x=983, y=808)
    time.sleep(0.2)
    
    # PROCESSAR_EXPORTAR_3
    pyautogui.hotkey('alt', 'p')
    time.sleep(4)
    pyautogui.hotkey('alt', 'l')
    pyautogui.press('enter')
    time.sleep(0.8)
    pyautogui.hotkey('ctrl', 'a')
    pyautogui.press('delete')
    time.sleep(0.3)
    
    print("Salvando Rel_3...")
    caminho_ods_3 = Relatorios["3"]
    manipular_janela_windows(caminho_ods_3)
    time.sleep(0.6)

    pyautogui.press('enter')
    time.sleep(1.5)
    pyautogui.press('enter')

    # ==================================================
    # CONVERSÃO
    # ====================================================
    print("🔄 Convertendo arquivos...")
    converter_ods_para_xlsx("GERAL_MES")
    time.sleep(0.7)  
    converter_ods_para_xlsx("REL_PTS_MES")
    time.sleep(0.7)
    converter_ods_para_xlsx("GERAL_AGREG_MES") 

    print("✅ FINALIZADO COM SUCESSO!")
    

    print("Abrindo Planilha...")
    time.sleep(0.6)
    os.startfile(r"C:\Users\capital\Desktop\JOHN\1. INDICADORES\2. INDICADORES_MENSAL\12. DEZEMBRO_2026\12. INDICADORES_DEZ_2026.xlsm")

    
    # ============================================================
    # EXECUÇÃO
    # ============================================================
if __name__ == "__main__":
    executar_automacao()  
    