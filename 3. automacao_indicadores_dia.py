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
    "1": r"C:\Users\capital\Desktop\JOHN\1. INDICADORES\3. RELATORIOS_DIARIOS\PEDIDOS_DIA.ods",
    "2": r"C:\Users\capital\Desktop\JOHN\1. INDICADORES\3. RELATORIOS_DIARIOS\GERAL_DIA.ods",
    "3": r"C:\Users\capital\Desktop\JOHN\1. INDICADORES\3. RELATORIOS_DIARIOS\REL_PTS_DIA.ods",
    "4": r"C:\Users\capital\Desktop\JOHN\1. INDICADORES\3. RELATORIOS_DIARIOS\GERAL_AGREG_DIA.ods",
    "5": r"C:\Users\capital\Desktop\JOHN\1. INDICADORES\3. RELATORIOS_DIARIOS\GERAL_MES.ods",
    "6": r"C:\Users\capital\Desktop\JOHN\1. INDICADORES\3. RELATORIOS_DIARIOS\REL_PTS_MES.ods",
    "7": r"C:\Users\capital\Desktop\JOHN\1. INDICADORES\3. RELATORIOS_DIARIOS\GERAL_AGREG_MES.ods",
}

NS = {
    "table": "urn:oasis:names:tc:opendocument:xmlns:table:1.0",
    "office": "urn:oasis:names:tc:opendocument:xmlns:office:1.0",
    "text":  "urn:oasis:names:tc:opendocument:xmlns:text:1.0",
}

# ===========================================================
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

# ======================================
# 3. AUTOMAÇÃO ERP
# ======================================
def manipular_janela_windows(caminho):
    time.sleep(0.6)
    pyautogui.write(caminho)
    time.sleep(0.6)
    pyautogui.press('enter')
    time.sleep(0.6)

def executar_automacao():
    print("🚀 Iniciando Automação...")

    os.startfile(PATH_ERP)
    time.sleep(5)

    # LOGIN E SENHA ALTERÁVEIS, VERIFICAR ANTES DE EXECUTAR.
    pyautogui.write("3532")
    pyautogui.press('tab')
    pyautogui.write("kelly003")
    pyautogui.press('enter')
    time.sleep(6)

    # ======================================
    # RELATÓRIO 1_Pedidos_dia
    # ======================================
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
    time.sleep(0.3)
    pyautogui.press('h')
    pyautogui.press('enter')
    time.sleep(1)

    # DATA FINAL
    pyautogui.click(x=1097, y=366)
    time.sleep(0.3)
    pyautogui.press('h')
    pyautogui.press('enter')
    time.sleep(0.3) 

    # DEPARTAMENTO
    pyautogui.click(x=971, y=533)
    pyautogui.write("vendas capital")
    pyautogui.press('enter')
    time.sleep(0.3)
    pyautogui.press('enter')
    time.sleep(0.3)
    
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
    time.sleep(0.2)
    pyautogui.press('down', presses=2)
    pyautogui.press('enter')
    time.sleep(0.3)
    pyautogui.click(x=952, y=280)
    time.sleep(0.3)


    manipular_janela_windows(PATH_MARCAS)

    pyautogui.hotkey('alt', 'p')
    time.sleep(5)
    pyautogui.hotkey('alt', 'l')
    time.sleep(0.3)
    pyautogui.press('down')
    pyautogui.press('enter')
    time.sleep(0.3)
    pyautogui.press('enter')
    
    print("Salvando Rel_1...")
    caminho_ods_1 = Relatorios["1"]
    manipular_janela_windows(caminho_ods_1)
    time.sleep(0.6)
    
    pyautogui.press('enter')
    time.sleep(2)
    pyautogui.press('enter')
            
            
    # ======================================
    # RELATÓRIO 2_Litros_dia
    # ======================================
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

    # DATA FINAL_2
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
    pyautogui.press('down', presses=2)
    pyautogui.press('enter')
    time.sleep(0.4)
    pyautogui.click(x=960, y=475)   
    time.sleep(0.4)
    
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
    time.sleep(0.4)
    pyautogui.press('delete')
    pyautogui.write(PATH_MARCAS)
    time.sleep(0.4)
    pyautogui.press('enter')

    # PROCESSAR_EXPORTAR
    pyautogui.hotkey('alt', 'p')
    time.sleep(1.8)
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
    
    
    # ===================================
    # RELATÓRIO 3_PTS_DIA
    # ===================================
    
    # PROCESSAR_EXPORTAR_3
    pyautogui.hotkey('alt', 'l')
    time.sleep(0.3)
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
    time.sleep(1.5)
    pyautogui.hotkey('alt', 'l')
    pyautogui.press('enter')
    time.sleep(0.2)
    pyautogui.press('delete')

    print("Salvando Rel_4...")
    caminho_ods_4 = Relatorios["4"]
    manipular_janela_windows(caminho_ods_4)
    time.sleep(0.6)

    pyautogui.press('enter')
    time.sleep(1)
    pyautogui.press('enter')
    time.sleep(0.5)
    
    
    # Alterando_Datas
    pyautogui.click(x=612, y=224)  #Aba_Filtro
    time.sleep(0.2)
    pyautogui.click(x=985, y=810)  #Desmarcando_Produtos
    time.sleep(0.2) 
    pyautogui.click(x=621, y=327)  #Aba_Vendas
    time.sleep(0.2) 
    
    
     # DATA_MÊS_iNICIAL
    pyautogui.click(x=1020, y=370)
    time.sleep(0.4)
    pyautogui.press('i')
    pyautogui.press('enter')
    time.sleep(1)

    # DATA_MÊS_iNICIAL
    pyautogui.click(x=1104, y=371)
    time.sleep(0.3)
    pyautogui.press('h')
    pyautogui.press('enter')
    time.sleep(0.3)
    
    # ======================================
    # RELATÓRIO 5_Litros_Mes
    # =======================================
    print("📊 Relatório 1_mes...")

    # PROCESSAR_EXPORTAR
    pyautogui.hotkey('alt', 'p')
    time.sleep(1.5)
    pyautogui.hotkey('alt', 'l')
    pyautogui.press('enter')
    time.sleep(0.2)
    pyautogui.press('delete')
    
    print("Salvando Rel_5...")
    caminho_ods_5 = Relatorios["5"]
    manipular_janela_windows(caminho_ods_5)
    time.sleep(0.6)

    pyautogui.press('enter')
    time.sleep(0.8)
    pyautogui.press('enter')
    
    # ===================================
    # RELATÓRIO 2_PTS_MES
    # ===================================
    
    # PROCESSAR_EXPORTAR_3
    pyautogui.hotkey('alt', 'l')
    pyautogui.press('down')
    pyautogui.press('enter')
    time.sleep(0.2)
    pyautogui.press('delete')
    
    print("Salvando Rel_6...")
    caminho_ods_6 = Relatorios["6"]
    manipular_janela_windows(caminho_ods_6)
    time.sleep(0.6)
    
    pyautogui.press('enter')        
    time.sleep(1)   
    pyautogui.press('enter')

    # ===================================
    # RELATÓRIO 3_AGREG_MES
    # ===================================
    
    pyautogui.click(x=610, y=220)
    time.sleep(0.3)
    pyautogui.click(x=778, y=326)
    time.sleep(0.3)
    pyautogui.click(x=986, y=812)
    time.sleep(0.2)
    
    # PROCESSAR_EXPORTAR_3
    pyautogui.hotkey('alt', 'p')
    time.sleep(1.5)
    pyautogui.hotkey('alt', 'l')
    pyautogui.press('enter')
    time.sleep(0.1)
    pyautogui.press('delete')
    
    print("Salvando Rel_7...")
    caminho_ods_7 = Relatorios["7"]
    manipular_janela_windows(caminho_ods_7)
    
    time.sleep(0.6)

    pyautogui.press('enter')
    time.sleep(1)
    pyautogui.press('enter')
   

    # ========================================================
    # CONVERSÃO
    # ========================================================
    print("🔄 Convertendo arquivos...")
    converter_ods_para_xlsx("PEDIDOS_DIA")
    converter_ods_para_xlsx("GERAL_DIA")
    converter_ods_para_xlsx("REL_PTS_DIA")
    converter_ods_para_xlsx("GERAL_AGREG_DIA")
    converter_ods_para_xlsx("GERAL_MES") 
    converter_ods_para_xlsx("REL_PTS_MES")  
    converter_ods_para_xlsx("GERAL_AGREG_MES")    
    
    print("Abrindo Planilha...")
    time.sleep(0.5)
    os.startfile(r"C:\Users\capital\Desktop\JOHN\1. INDICADORES\2. INDICADORES_MENSAL\12. DEZEMBRO_2026\12. INDICADORES_DEZ_2026.xlsm")

    print("✅ FINALIZADO COM SUCESSO!")

# ============================================================
# EXECUÇÃO
# ============================================================
if __name__ == "__main__":
    executar_automacao()