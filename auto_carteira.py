import os
import time
import zipfile
import xml.etree.ElementTree as ET
import openpyxl
import pyautogui  
import win32com.client as win32
import subprocess
import shutil
from pathlib import Path  


# ================= CONFIG =================

pyautogui.FAILSAFE = True
pyautogui.PAUSE = 0.2

PATH_ERP = r"C:\Santri\adm.exe"
BASE_DIR = r"C:\Users\capital\Desktop\JOHN\1. INDICADORES\3. RELATORIOS_DIARIOS\BASE CLIENTES"
PATH_MARCAS = r"C:\Users\capital\Desktop\JOHN\2. LISTAS PARA RELATORIOS\MARCAS_SUV_SW.txt"
PASTA_XLSX = r"C:\Users\capital\Desktop\JOHN\1. INDICADORES\3. RELATORIOS_DIARIOS\BASE CLIENTES\XLSX"

# ================= VENDEDORES =================

Vendedores = {
    "1": r"C:\Users\capital\Desktop\JOHN\1. INDICADORES\3. RELATORIOS_DIARIOS\BASE CLIENTES\1. DEBORAH_4612.ods",
    "2": r"C:\Users\capital\Desktop\JOHN\1. INDICADORES\3. RELATORIOS_DIARIOS\BASE CLIENTES\2. NEUBER_4054.ods",
    "3": r"C:\Users\capital\Desktop\JOHN\1. INDICADORES\3. RELATORIOS_DIARIOS\BASE CLIENTES\3. YAGO(CAPITAL ATACADISTA)_5014.ods",
    #"4": r"C:\Users\capital\Desktop\JOHN\1. INDICADORES\3. RELATORIOS_DIARIOS\BASE CLIENTES\4. EZEQUIEL(CAPITAL ATACADISTA)_4930.ods",
    "5": r"C:\Users\capital\Desktop\JOHN\1. INDICADORES\3. RELATORIOS_DIARIOS\BASE CLIENTES\5. JUSCELIA(VENDEDOR CAPITAL)_3381.ods",
    "6": r"C:\Users\capital\Desktop\JOHN\1. INDICADORES\3. RELATORIOS_DIARIOS\BASE CLIENTES\6. CLARIS_5160.ods",
    "7": r"C:\Users\capital\Desktop\JOHN\1. INDICADORES\3. RELATORIOS_DIARIOS\BASE CLIENTES\7. MALU_3357.ods",
    "8": r"C:\Users\capital\Desktop\JOHN\1. INDICADORES\3. RELATORIOS_DIARIOS\BASE CLIENTES\8. GUSTAVO (CAPITAL)_4943.ods",
    "9": r"C:\Users\capital\Desktop\JOHN\1. INDICADORES\3. RELATORIOS_DIARIOS\BASE CLIENTES\9. THALITA_3706.ods",
    "10": r"C:\Users\capital\Desktop\JOHN\1. INDICADORES\3. RELATORIOS_DIARIOS\BASE CLIENTES\10. PALOMA_4387.ods",
    "11": r"C:\Users\capital\Desktop\JOHN\1. INDICADORES\3. RELATORIOS_DIARIOS\BASE CLIENTES\11. CLARA(CAPITAL ATACADISTA)_5096.ods",
    "12": r"C:\Users\capital\Desktop\JOHN\1. INDICADORES\3. RELATORIOS_DIARIOS\BASE CLIENTES\12. CRISTINA(CAPITAL ATAADISTA)_5108.ods",
    #"13": r"C:\Users\capital\Desktop\JOHN\1. INDICADORES\3. RELATORIOS_DIARIOS\BASE CLIENTES\13. ?.ods",
    "14": r"C:\Users\capital\Desktop\JOHN\1. INDICADORES\3. RELATORIOS_DIARIOS\BASE CLIENTES\14. CAPITAL_715.ods",
}

# ================= FUNÇÕES =================

# Abre o ODS usando o Microsoft Excel e salva uma cópia em XLSX.

def converter_ods_para_xlsx(caminho_ods):

    caminho_ods = os.path.abspath(caminho_ods)

    if not os.path.exists(caminho_ods):
        print(f"❌ Arquivo não encontrado: {caminho_ods}")
        return False

    # Cria a pasta XLSX caso ela ainda não exista
    os.makedirs(PASTA_XLSX, exist_ok=True)

    # Mantém o mesmo nome do ODS, mas troca a extensão
    nome_xlsx = os.path.splitext(os.path.basename(caminho_ods))[0] + ".xlsx"

    # Define o novo local de saída
    caminho_xlsx = os.path.join(
        PASTA_XLSX,
        nome_xlsx
    )

    print(f"🔄 Convertendo: {os.path.basename(caminho_ods)}")
    print(f"📁 Destino: {caminho_xlsx}")

    excel = None
    workbook = None

    try:

# Abre uma instância independente do Excel
        excel = win32.DispatchEx("Excel.Application")

        # Não mostra o Excel na tela
        excel.Visible = False

        # Impede mensagens de confirmação
        excel.DisplayAlerts = False

        # Abre o ODS
        workbook = excel.Workbooks.Open(caminho_ods)

        # Se já existir XLSX, remove
        if os.path.exists(caminho_xlsx):
            os.remove(caminho_xlsx)

        # 51 = xlOpenXMLWorkbook (.xlsx)
        workbook.SaveAs(
            caminho_xlsx,
            FileFormat=51
        )

        print(f"✅ Criado: {os.path.basename(caminho_xlsx)}")

        return True

    except Exception as erro:

        print(f"❌ Erro ao converter {os.path.basename(caminho_ods)}")
        print(f"Detalhes: {erro}")

        return False

    finally:

        # Fecha o arquivo
        if workbook is not None:

            try:
                workbook.Close(SaveChanges=False)

            except:
                pass

        # Fecha o Excel
        if excel is not None:

            try:
                excel.Quit()

            except:
                pass

            
def manipular_janela_windows(caminho):
    time.sleep(1)
    pyautogui.write(caminho)
    time.sleep(0.5)
    pyautogui.press('enter')
    time.sleep(0.5)
 
def executar():
    print("🚀 Iniciando ERP...")
    os.startfile(PATH_ERP)
    time.sleep(6.5)

    # LOGIN # LOGIN E SENHA ALTERÁVEIS, VERIFICAR ANTES DE EXECUTAR.
    pyautogui.write("3532")
    pyautogui.press('tab')
    pyautogui.write("kelly003")
    pyautogui.press('enter')
    time.sleep(6.5)

    print("📊 Abrindo relatório_1...")

    pyautogui.hotkey('alt', 'r')
    time.sleep(1)
    pyautogui.press('C')
    time.sleep(1)
    pyautogui.press('enter')
    time.sleep(1.4)


     # RElatorios_Vendedor_1
    pyautogui.click(x=989, y=266) #Aba_Clientes
    pyautogui.click(x=998, y=447) #Filtro_Vendedor
    pyautogui.write("deborah")
    pyautogui.press('enter', presses=2, interval=0.8)
    time.sleep(0.8)
    
        # PROCESSAR_EXPORTAR
    pyautogui.hotkey('alt', 'p')
    time.sleep(4)
    pyautogui.hotkey('alt', 'h')
    pyautogui.press('enter')
    time.sleep(0.6)
    pyautogui.hotkey('ctrl', 'a')
    pyautogui.press('delete')
    time.sleep(0.6)
    
    print("Salvando Vendedor_1...")
    caminho_ods_1 = Vendedores["1"]
    manipular_janela_windows(caminho_ods_1)
    time.sleep(0.6)
    
    pyautogui.press('enter', presses=2, interval=0.6)
    time.sleep(0.8)
    pyautogui.click(x=612, y=241) #Aba_Filtros
    time.sleep(0.8)
    pyautogui.click(x=777, y=450) #caixa_Vendedor
    pyautogui.press('delete')
    time.sleep(0.6)
    
    
    print("📊 Abrindo relatório_2...")
    
         # RElatorios_Vendedor_2     
    pyautogui.click(x=998, y=447) #Filtro_Vendedor
    pyautogui.write("neuber")
    pyautogui.press('enter', presses=2, interval=0.8)
    time.sleep(1)

    
        # PROCESSAR_EXPORTAR
    pyautogui.hotkey('alt', 'p')
    time.sleep(4)
    pyautogui.hotkey('alt', 'h')
    pyautogui.press('enter')
    time.sleep(0.6)
    pyautogui.hotkey('ctrl', 'a')
    pyautogui.press('delete')
    time.sleep(0.6)
    
    print("Salvando Vendedor_2...")
    caminho_ods_2 = Vendedores["2"]
    manipular_janela_windows(caminho_ods_2)
    time.sleep(0.6)
    
    pyautogui.press('enter', presses=2, interval=0.6)
    time.sleep(0.8)
    pyautogui.click(x=612, y=241) #Aba_Filtros
    time.sleep(0.8)
    pyautogui.click(x=777, y=450) #caixa_Vendedor
    pyautogui.press('delete')
    time.sleep(0.6)
    
    
    print("📊 Abrindo relatório_3...")
    
         # RElatorios_Vendedor_3     
    pyautogui.click(x=998, y=447) #Filtro_Vendedor
    pyautogui.write("yago lopes")
    pyautogui.press('enter', presses=2, interval=0.8)
    time.sleep(1)

    
        # PROCESSAR_EXPORTAR
    pyautogui.hotkey('alt', 'p')
    time.sleep(4)
    pyautogui.hotkey('alt', 'h')
    pyautogui.press('enter')
    time.sleep(0.6)
    pyautogui.hotkey('ctrl', 'a')
    pyautogui.press('delete')
    time.sleep(0.6)
    
    print("Salvando Vendedor_3...")
    caminho_ods_3 = Vendedores["3"]
    manipular_janela_windows(caminho_ods_3)
    time.sleep(0.6)
    
    pyautogui.press('enter', presses=2, interval=0.6)
    time.sleep(0.8)
    pyautogui.click(x=612, y=241) #Aba_Filtros
    time.sleep(0.8)
    pyautogui.click(x=777, y=450) #caixa_Vendedor
    pyautogui.press('delete')
    time.sleep(0.6)
    
    """
    print("📊 Abrindo relatório_4...")
    
         # RElatorios_Vendedor_4     
    pyautogui.click(x=998, y=447) #Filtro_Vendedor
    pyautogui.write("ezequiel oliveira")
    pyautogui.press('enter', presses=2, interval=0.8)
    time.sleep(1)

    
        # PROCESSAR_EXPORTAR
    pyautogui.hotkey('alt', 'p')
    time.sleep(4)
    pyautogui.hotkey('alt', 'h')
    pyautogui.press('enter')
    time.sleep(0.6)
    pyautogui.hotkey('ctrl', 'a')
    pyautogui.press('delete')
    time.sleep(0.6)
    
    print("Salvando Vendedor_4...")
    caminho_ods_4 = Vendedores["4"]
    manipular_janela_windows(caminho_ods_4)
    time.sleep(0.6)
    
    pyautogui.press('enter', presses=2, interval=0.6)
    time.sleep(0.8)
    pyautogui.click(x=612, y=241) #Aba_Filtros
    time.sleep(0.8)
    pyautogui.click(x=777, y=450) #caixa_Vendedor
    pyautogui.press('delete')
    time.sleep(0.6)
    """
    
    print("📊 Abrindo relatório_5...")
    
         # RElatorios_Vendedor_5     
    pyautogui.click(x=998, y=447) #Filtro_Vendedor
    pyautogui.write("juscelia")
    pyautogui.press('enter', presses=2, interval=0.8)
    time.sleep(1)

    
        # PROCESSAR_EXPORTAR
    pyautogui.hotkey('alt', 'p')
    time.sleep(4)
    pyautogui.hotkey('alt', 'h')
    pyautogui.press('enter')
    time.sleep(0.6)
    pyautogui.hotkey('ctrl', 'a')
    pyautogui.press('delete')
    time.sleep(0.6)
    
    print("Salvando Vendedor_5...")
    caminho_ods_5 = Vendedores["5"]
    manipular_janela_windows(caminho_ods_5)
    time.sleep(0.6)
    
    pyautogui.press('enter', presses=2, interval=0.6)
    time.sleep(0.8)
    pyautogui.click(x=612, y=241) #Aba_Filtros
    time.sleep(0.8)
    pyautogui.click(x=777, y=450) #caixa_Vendedor
    pyautogui.press('delete')
    time.sleep(0.6)

    
    print("📊 Abrindo relatório_6...")
    
     # RElatorios_Vendedor_6     
    pyautogui.click(x=998, y=447) #Filtro_Vendedor
    pyautogui.write("claris")
    pyautogui.press('enter', presses=2, interval=0.8)
    time.sleep(1)

    
        # PROCESSAR_EXPORTAR
    pyautogui.hotkey('alt', 'p')
    time.sleep(4)
    pyautogui.hotkey('alt', 'h')
    pyautogui.press('enter')
    time.sleep(0.6)
    pyautogui.hotkey('ctrl', 'a')
    pyautogui.press('delete')
    time.sleep(0.6)
    
    print("Salvando Vendedor_6...")
    caminho_ods_6 = Vendedores["6"]
    manipular_janela_windows(caminho_ods_6)
    time.sleep(0.6)
    
    pyautogui.press('enter', presses=2, interval=0.6)
    time.sleep(0.8)
    pyautogui.click(x=612, y=241) #Aba_Filtros
    time.sleep(0.8)
    pyautogui.click(x=777, y=450) #caixa_Vendedor
    pyautogui.press('delete')
    time.sleep(0.6)
    
    
    print("📊 Abrindo relatório_7...")
    
         # RElatorios_Vendedor_7     
    pyautogui.click(x=998, y=447) #Filtro_Vendedor
    pyautogui.write("malu")
    pyautogui.press('enter', presses=2, interval=0.8)
    time.sleep(1)

    
        # PROCESSAR_EXPORTAR
    pyautogui.hotkey('alt', 'p')
    time.sleep(4)
    pyautogui.hotkey('alt', 'h')
    pyautogui.press('enter')
    time.sleep(0.6)
    pyautogui.hotkey('ctrl', 'a')
    pyautogui.press('delete')
    time.sleep(0.6)
    
    print("Salvando Vendedor_7...")
    caminho_ods_7 = Vendedores["7"]
    manipular_janela_windows(caminho_ods_7)
    time.sleep(0.6)
    
    pyautogui.press('enter', presses=2, interval=0.6)
    time.sleep(0.8)
    pyautogui.click(x=612, y=241) #Aba_Filtros
    time.sleep(0.8)
    pyautogui.click(x=777, y=450) #caixa_Vendedor
    pyautogui.press('delete')
    time.sleep(0.6)
    
    
    
    print("📊 Abrindo relatório_8...")
    
         # RElatorios_Vendedor_8     
    pyautogui.click(x=998, y=447) #Filtro_Vendedor
    pyautogui.write("gustavo farias")
    pyautogui.press('enter', presses=2, interval=0.8)
    time.sleep(1)

    
        # PROCESSAR_EXPORTAR
    pyautogui.hotkey('alt', 'p')
    time.sleep(4)
    pyautogui.hotkey('alt', 'h')
    pyautogui.press('enter')
    time.sleep(0.6)
    pyautogui.hotkey('ctrl', 'a')
    pyautogui.press('delete')
    time.sleep(0.6)
    
    print("Salvando Vendedor_8...")
    caminho_ods_8 = Vendedores["8"]
    manipular_janela_windows(caminho_ods_8)
    time.sleep(0.6)
    
    pyautogui.press('enter', presses=2, interval=0.6)
    time.sleep(0.8)
    pyautogui.click(x=612, y=241) #Aba_Filtros
    time.sleep(0.8)
    pyautogui.click(x=777, y=450) #caixa_Vendedor
    pyautogui.press('delete')
    time.sleep(0.6)
    
   
    print("📊 Abrindo relatório_9...")
    
         # RElatorios_Vendedor_9     
    pyautogui.click(x=998, y=447) #Filtro_Vendedor
    pyautogui.write("thalita conceicao")
    pyautogui.press('enter', presses=2, interval=0.8)
    time.sleep(1)

    
        # PROCESSAR_EXPORTAR
    pyautogui.hotkey('alt', 'p')
    time.sleep(4)
    pyautogui.hotkey('alt', 'h')
    pyautogui.press('enter')
    time.sleep(0.6)
    pyautogui.hotkey('ctrl', 'a')
    pyautogui.press('delete')
    time.sleep(0.6)
    
    print("Salvando Vendedor_9...")
    caminho_ods_9 = Vendedores["9"]
    manipular_janela_windows(caminho_ods_9)
    time.sleep(0.6)
    
    pyautogui.press('enter', presses=2, interval=0.6)
    time.sleep(0.8)
    pyautogui.click(x=612, y=241) #Aba_Filtros
    time.sleep(0.8)
    pyautogui.click(x=777, y=450) #caixa_Vendedor
    pyautogui.press('delete')
    time.sleep(0.6) 
    
    
    print("📊 Abrindo relatório_10...")
    
         # RElatorios_Vendedor_10     
    pyautogui.click(x=998, y=447) #Filtro_Vendedor
    pyautogui.write("paloma jesus")
    pyautogui.press('enter', presses=2, interval=0.8)
    time.sleep(1)

    
        # PROCESSAR_EXPORTAR
    pyautogui.hotkey('alt', 'p')
    time.sleep(4)
    pyautogui.hotkey('alt', 'h')
    pyautogui.press('enter')
    time.sleep(0.6)
    pyautogui.hotkey('ctrl', 'a')
    pyautogui.press('delete')
    time.sleep(0.6)
    
    print("Salvando Vendedor_10...")
    caminho_ods_10 = Vendedores["10"]
    manipular_janela_windows(caminho_ods_10)
    time.sleep(0.6)
    
    pyautogui.press('enter', presses=2, interval=0.6)
    time.sleep(0.8)
    pyautogui.click(x=612, y=241) #Aba_Filtros
    time.sleep(0.8)
    pyautogui.click(x=777, y=450) #caixa_Vendedor
    pyautogui.press('delete')
    time.sleep(0.6) 

    """
    print("📊 Abrindo relatório_11...")
    
         # RElatorios_Vendedor_11     
    pyautogui.click(x=998, y=447) #Filtro_Vendedor
    pyautogui.write("clara sousa")
    pyautogui.press('enter', presses=2, interval=0.8)
    time.sleep(1)

    
        # PROCESSAR_EXPORTAR
    pyautogui.hotkey('alt', 'p')
    time.sleep(4)
    pyautogui.hotkey('alt', 'h')
    pyautogui.press('enter')
    time.sleep(0.6)
    pyautogui.hotkey('ctrl', 'a')
    pyautogui.press('delete')
    time.sleep(0.6)
    
    print("Salvando Vendedor_11...")
    caminho_ods_11 = Vendedores["11"]
    manipular_janela_windows(caminho_ods_11)
    time.sleep(0.6)
    
    pyautogui.press('enter', presses=2, interval=0.6)
    time.sleep(0.8)
    pyautogui.click(x=612, y=241) #Aba_Filtros
    time.sleep(0.8)
    pyautogui.click(x=777, y=450) #caixa_Vendedor
    pyautogui.press('delete')
    time.sleep(0.6) 
    """
    
    
    print("📊 Abrindo relatório_12...")
    
         # RElatorios_Vendedor_12     
    pyautogui.click(x=998, y=447) #Filtro_Vendedor
    pyautogui.write("cristina magalhaes")
    pyautogui.press('enter', presses=2, interval=0.8)
    time.sleep(1)
    
        # PROCESSAR_EXPORTAR
    pyautogui.hotkey('alt', 'p')
    time.sleep(4)
    pyautogui.hotkey('alt', 'h')
    pyautogui.press('enter')
    time.sleep(0.6)
    pyautogui.hotkey('ctrl', 'a')
    pyautogui.press('delete')
    time.sleep(0.6)
    
    print("Salvando Vendedor_12...")
    caminho_ods_12 = Vendedores["12"]
    manipular_janela_windows(caminho_ods_12)
    time.sleep(0.6)
    
    pyautogui.press('enter', presses=2, interval=0.6)
    time.sleep(0.8)
    pyautogui.click(x=612, y=241) #Aba_Filtros
    time.sleep(0.8)
    pyautogui.click(x=777, y=450) #caixa_Vendedor
    pyautogui.press('delete')
    time.sleep(0.6)
    
    """
    print("📊 Abrindo relatório_13...")
        
             # RElatorios_Vendedor_13     
    pyautogui.click(x=998, y=447) #Filtro_Vendedor
    pyautogui.write("isabelly")
    pyautogui.press('enter', presses=2, interval=0.8)
    time.sleep(1)
        
            # PROCESSAR_EXPORTAR
    pyautogui.hotkey('alt', 'p')
    time.sleep(4)
    pyautogui.hotkey('alt', 'h')
    pyautogui.press('enter')
    time.sleep(0.6)
    pyautogui.hotkey('ctrl', 'a')
    pyautogui.press('delete')
    time.sleep(0.6)
        
    print("Salvando Vendedor_13...")
    caminho_ods_13 = Vendedores["13"]
    manipular_janela_windows(caminho_ods_13)
    time.sleep(0.6)
        
    pyautogui.press('enter', presses=2, interval=0.6)
    time.sleep(0.8)
    pyautogui.click(x=612, y=241) #Aba_Filtros
    time.sleep(0.8)
    pyautogui.click(x=777, y=450) #caixa_Vendedor
    pyautogui.press('delete')
    time.sleep(0.6) 
    """

    print("📊 Abrindo relatório_14...")
    
         # RElatorios_Vendedor_14     
    pyautogui.click(x=998, y=447)   #Filtro_Vendedor
    pyautogui.write("capital atacadista")
    pyautogui.press('enter')
    time.sleep(1)
    pyautogui.press('down', presses=2)
    pyautogui.press('enter')
    time.sleep(1)

    
        # PROCESSAR_EXPORTAR
    pyautogui.hotkey('alt', 'p')
    time.sleep(6)
    pyautogui.hotkey('alt', 'h')
    pyautogui.press('enter')
    time.sleep(0.7)
    pyautogui.hotkey('ctrl', 'a')
    pyautogui.press('delete')
    time.sleep(0.6)
    
    print("Salvando Vendedor_14...")
    caminho_ods_14 = Vendedores["14"]
    manipular_janela_windows(caminho_ods_14)
    time.sleep(0.6)
    
    pyautogui.press('enter', presses=2, interval=0.6)
    time.sleep(0.8)
    pyautogui.click(x=612, y=241) #Aba_Filtros
    time.sleep(0.8)
    pyautogui.click(x=777, y=450) #caixa_Vendedor
    pyautogui.press('delete')
    time.sleep(0.6)


# === conversão dos arquivos ODS para XLSX ===

    print("\n===========================")
    print("🔄 CONVERTENDO ODS PARA XLSX")



    for numero, caminho_ods in Vendedores.items():

        print(f"\n📁 Vendedor {numero}")

        converter_ods_para_xlsx(caminho_ods)


print("\n===========================")
print("✅ CONVERSÃO FINALIZADA")
print("Finalizado.")


# =============================================
# EXECUÇÃO
# =============================================

if __name__ == "__main__":

    executar()
    
    
    
    #converter_ods_para_xlsx(Vendedores["1"])
