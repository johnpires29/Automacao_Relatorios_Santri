import os
import time
import zipfile
import xml.etree.ElementTree as ET
import openpyxl
import pyautogui

# ================= CONFIG =================
pyautogui.FAILSAFE = True
pyautogui.PAUSE = 0.2

PATH_ERP = r"C:\Santri\adm.exe"
BASE_DIR = r"C:\Users\capital\Desktop\JOHN\1. INDICADORES\3. RELATORIOS_DIARIOS\PST_POR_CONSULTOR"
PATH_MARCAS = r"C:\Users\capital\Desktop\JOHN\2. LISTAS PARA RELATORIOS\MARCAS_SUV_SW.txt"

# ================= VENDEDORES =================
# --- MAPEAMENTO DE VENDEDORES ---
# O nome da chave pode ser o número ou o nome
Vendedores = {
    "1": r"C:\Users\capital\Desktop\JOHN\1. INDICADORES\3. RELATORIOS_DIARIOS\PST_POR_CONSULTOR\1. DEBORAH_4612.ods",
    "2": r"C:\Users\capital\Desktop\JOHN\1. INDICADORES\3. RELATORIOS_DIARIOS\PST_POR_CONSULTOR\2. NEUBER_4054.ods",
    "3": r"C:\Users\capital\Desktop\JOHN\1. INDICADORES\3. RELATORIOS_DIARIOS\PST_POR_CONSULTOR\3. CLARIS_5160.ods",
    "4": r"C:\Users\capital\Desktop\JOHN\1. INDICADORES\3. RELATORIOS_DIARIOS\PST_POR_CONSULTOR\4. YAGO_5099.ODS",
    "5": r"C:\Users\capital\Desktop\JOHN\1. INDICADORES\3. RELATORIOS_DIARIOS\PST_POR_CONSULTOR\5. JUSCELIA(VENDEDOR CAPITAL)_3381.ods",
    #"6": r"C:\Users\capital\Desktop\JOHN\1. INDICADORES\3. RELATORIOS_DIARIOS\PST_POR_CONSULTOR\6. EZEQUIEL(CAPITAL ATACADISTA)_4930.ods",
    "7": r"C:\Users\capital\Desktop\JOHN\1. INDICADORES\3. RELATORIOS_DIARIOS\PST_POR_CONSULTOR\7. MALU_3357.ods",
    "8": r"C:\Users\capital\Desktop\JOHN\1. INDICADORES\3. RELATORIOS_DIARIOS\PST_POR_CONSULTOR\8. GUSTAVO (CAPITAL)_4943.ods",
    "9": r"C:\Users\capital\Desktop\JOHN\1. INDICADORES\3. RELATORIOS_DIARIOS\PST_POR_CONSULTOR\9. THALITA_3706.ods",
    "10": r"C:\Users\capital\Desktop\JOHN\1. INDICADORES\3. RELATORIOS_DIARIOS\PST_POR_CONSULTOR\10. PALOMA_4387.ods",
    #"11": r"C:\Users\capital\Desktop\JOHN\1. INDICADORES\3. RELATORIOS_DIARIOS\PST_POR_CONSULTOR\11. ISABELA_5096.ods",
    "12": r"C:\Users\capital\Desktop\JOHN\1. INDICADORES\3. RELATORIOS_DIARIOS\PST_POR_CONSULTOR\12. CRISTINA_5108.ods",
    #"13": r"C:\Users\capital\Desktop\JOHN\1. INDICADORES\3. RELATORIOS_DIARIOS\PST_POR_CONSULTOR\13. YAGO_5099.ods",
    "16": r"C:\Users\capital\Desktop\JOHN\1. INDICADORES\3. RELATORIOS_DIARIOS\PST_POR_CONSULTOR\16. CAPITAL.ods",
}

# ================= FUNÇÕES =================

def manipular_janela_windows(caminho):
    time.sleep(1)
    pyautogui.write(caminho)
    time.sleep(0.8)
    pyautogui.press('enter')
    time.sleep(0.8)

def executar():
    print("🚀 Iniciando ERP...")
    os.startfile(PATH_ERP)
    time.sleep(5)

    # LOGIN # LOGIN E SENHA ALTERÁVEIS, VERIFICAR ANTES DE EXECUTAR.
    pyautogui.write("3532")
    pyautogui.press('tab') 
    pyautogui.write("kelly003") 
    pyautogui.press('enter')
    time.sleep(6.6)

    print("📊 Abrindo relatório...")

    pyautogui.hotkey('alt', 'r')
    time.sleep(1)
    pyautogui.press('v')
    time.sleep(1)
    pyautogui.press('enter')
    time.sleep(1)
    pyautogui.press('n')
    time.sleep(2)

    # DATArs\Deskt
    pyautogui.click(x=1007, y=369)
    time.sleep(1)
    pyautogui.write('01 12 2026')
    pyautogui.press('enter')

    time.sleep(0.6)
    pyautogui.write('23 12 2026')
    pyautogui.press('enter')

    # AGRUPADOR
    pyautogui.click(x=610, y=258)
    time.sleep(1)

    # ===== Vendedor_1 ======
    pyautogui.click(x=978, y=491) 
    pyautogui.write("deborah")
    pyautogui.press('enter', presses=2)
    time.sleep(1)

    #DEPARTAMENTO
    pyautogui.click(x=979, y=810)
    pyautogui.write("vendas capital")
    pyautogui.press('enter', presses=2)
    time.sleep(1)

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
    time.sleep(3.5)
    pyautogui.hotkey('alt', 'l')
    pyautogui.press('enter')
    time.sleep(0.4)
    pyautogui.hotkey('ctrl', 'a')
    pyautogui.press('delete')
    time.sleep(0.4)
    
    print("Salvando Vendedor_1...")
    caminho_ods_1 = Vendedores["1"] 
    manipular_janela_windows(caminho_ods_1)
    time.sleep(0.6)
    
    pyautogui.press('enter', presses=2, interval=0.6)
    time.sleep(0.8)
    
    # ===== Vendedor_2 ======

    pyautogui.click(x=610, y=223) #Aba_Filtro
    pyautogui.click(x=615, y=325) #Aba_Vendas
    pyautogui.click(x=744, y=495) #Apagar_vendedor
    pyautogui.press('delete')
    pyautogui.click(x=978, y=491) #Pesquisar_Vendedor
    pyautogui.write("neuber")
    pyautogui.press('enter', presses=2, interval=0.5)
    time.sleep(0.6)
    
        # PROCESSAR_EXPORTAR
    pyautogui.hotkey('alt', 'p')
    time.sleep(3.5)
    pyautogui.hotkey('alt', 'l')
    pyautogui.press('enter')
    time.sleep(0.4)
    pyautogui.hotkey('ctrl', 'a')
    pyautogui.press('delete')
    time.sleep(0.4)
    
    print("Salvando Vendedor_2...")
    caminho_ods_2 = Vendedores["2"] 
    manipular_janela_windows(caminho_ods_2)
    time.sleep(0.6)
    
    pyautogui.press('enter', presses=2, interval=0.6)
    time.sleep(0.8)
    
    
    # ===== Vendedor_3 ======
    
    pyautogui.click(x=610, y=223) #Aba_Filtro
    pyautogui.click(x=615, y=325) #Aba_Vendas
    pyautogui.click(x=744, y=495) #Apagar_vendedor
    pyautogui.press('delete')
    pyautogui.click(x=978, y=491) #Pesquisar_Vendedor
    pyautogui.write("CLARIS")
    pyautogui.press('enter', presses=2, interval=0.5)
    time.sleep(0.6)
    
        # PROCESSAR_EXPORTAR
    pyautogui.hotkey('alt', 'p')
    time.sleep(3.5)
    pyautogui.hotkey('alt', 'l')
    pyautogui.press('enter')
    time.sleep(0.4)
    pyautogui.hotkey('ctrl', 'a')
    pyautogui.press('delete')
    time.sleep(0.4)
    
    print("Salvando Vendedor_3...")
    caminho_ods_3 = Vendedores["3"] 
    manipular_janela_windows(caminho_ods_3)
    time.sleep(0.6)
    
    pyautogui.press('enter', presses=2, interval=0.6)
    time.sleep(0.8)
   
    
    # ===== Vendedor_4 ======

    pyautogui.click(x=610, y=223) #Aba_Filtro
    pyautogui.click(x=615, y=325) #Aba_Vendas
    pyautogui.click(x=744, y=495) #Apagar_vendedor
    pyautogui.press('delete')
    pyautogui.click(x=978, y=491) #Pesquisar_Vendedor
    pyautogui.write("YAGO LOPES")
    pyautogui.press('enter', presses=2, interval=0.5)
    time.sleep(0.8)
    
        # PROCESSAR_EXPORTAR
    pyautogui.hotkey('alt', 'p')
    time.sleep(3.5)
    pyautogui.hotkey('alt', 'l')
    pyautogui.press('enter')
    time.sleep(0.4)
    pyautogui.hotkey('ctrl', 'a')
    pyautogui.press('delete')
    time.sleep(0.4)
    
    print("Salvando Vendedor_4...")
    caminho_ods_4 = Vendedores["4"] 
    manipular_janela_windows(caminho_ods_4)
    time.sleep(0.6)
    
    pyautogui.press('enter', presses=2, interval=0.6)
    time.sleep(0.8)
    
    
    # ===== Vendedor_5 ======
    
    pyautogui.click(x=610, y=223) #Aba_Filtro
    pyautogui.click(x=615, y=325) #Aba_Vendas
    pyautogui.click(x=744, y=495) #Apagar_vendedor
    pyautogui.press('delete')
    pyautogui.click(x=978, y=491) #Pesquisar_Vendedor
    pyautogui.write("juscelia")
    pyautogui.press('enter', presses=2, interval=0.5)
    time.sleep(0.6)
    
    # PROCESSAR_EXPORTAR
    pyautogui.hotkey('alt', 'p')
    time.sleep(3.5)
    pyautogui.hotkey('alt', 'l')
    pyautogui.press('enter')
    time.sleep(0.4)
    pyautogui.hotkey('ctrl', 'a')
    pyautogui.press('delete')
    time.sleep(0.4)
    
    print("Salvando Vendedor_5...")
    caminho_ods_5 = Vendedores["5"] 
    manipular_janela_windows(caminho_ods_5)
    time.sleep(0.6)
    
    pyautogui.press('enter', presses=2, interval=0.6)
    time.sleep(0.8)
    
 
        # ===== Vendedor_6 ======
    """
    pyautogui.click(x=610, y=223) #Aba_Filtro
    pyautogui.click(x=615, y=325) #Aba_Vendas
    pyautogui.click(x=744, y=495) #Apagar_vendedor
    pyautogui.press('delete')
    pyautogui.click(x=978, y=491) #Pesquisar_Vendedor
    pyautogui.write("ezequiel de oliveira")
    pyautogui.press('enter', presses=2, interval=0.5)
    time.sleep(0.6)
    
    # PROCESSAR_EXPORTAR
    pyautogui.hotkey('alt', 'p')
    time.sleep(3.5)
    pyautogui.hotkey('alt', 'l')
    pyautogui.press('enter')
    time.sleep(0.4)
    pyautogui.hotkey('ctrl', 'a')
    pyautogui.press('delete')
    time.sleep(0.4)
    
    print("Salvando Vendedor_6...")
    caminho_ods_6 = Vendedores["6"] 
    manipular_janela_windows(caminho_ods_6)
    time.sleep(0.6)
    
    pyautogui.press('enter', presses=2, interval=0.6)
    time.sleep(0.8)
    """
        # ===== Vendedor_7 ======
    
    pyautogui.click(x=610, y=223) #Aba_Filtro
    pyautogui.click(x=615, y=325) #Aba_Vendas
    pyautogui.click(x=744, y=495) #Apagar_vendedor
    pyautogui.press('delete')
    pyautogui.click(x=978, y=491) #Pesquisar_Vendedor
    pyautogui.write("malu")
    pyautogui.press('enter', presses=2, interval=0.5)
    time.sleep(0.6)
    
    # PROCESSAR_EXPORTAR
    pyautogui.hotkey('alt', 'p')
    time.sleep(3.5)
    pyautogui.hotkey('alt', 'l')
    pyautogui.press('enter')
    time.sleep(0.4)
    pyautogui.hotkey('ctrl', 'a')
    pyautogui.press('delete')
    time.sleep(0.4)
    
    print("Salvando Vendedor_7...")
    caminho_ods_7 = Vendedores["7"] 
    manipular_janela_windows(caminho_ods_7)
    time.sleep(0.6)
    
    pyautogui.press('enter', presses=2, interval=0.6)
    time.sleep(0.8)
    
            
     # ===== Vendedor_8 ======      
    pyautogui.click(x=610, y=223) #Aba_Filtro
    pyautogui.click(x=615, y=325) #Aba_Vendas
    pyautogui.click(x=744, y=495) #Apagar_vendedor
    pyautogui.press('delete')
    pyautogui.click(x=978, y=491) #Pesquisar_Vendedor
    pyautogui.write("gustavo farias")
    pyautogui.press('enter', presses=2, interval=0.5)
    time.sleep(0.6)
    
        # PROCESSAR_EXPORTAR
    pyautogui.hotkey('alt', 'p')
    time.sleep(3.5)
    pyautogui.hotkey('alt', 'l')
    pyautogui.press('enter')
    time.sleep(0.4)
    pyautogui.hotkey('ctrl', 'a')
    pyautogui.press('delete')
    time.sleep(0.4)
    
    print("Salvando Vendedor_8...")
    caminho_ods_8 = Vendedores["8"] 
    manipular_janela_windows(caminho_ods_8)
    time.sleep(0.6)
    
    pyautogui.press('enter', presses=2, interval=0.6)
    time.sleep(0.8)
    
     # ===== Vendedor_9 ======
    pyautogui.click(x=610, y=223) #Aba_Filtro
    pyautogui.click(x=615, y=325) #Aba_Vendas
    pyautogui.click(x=744, y=495) #Apagar_vendedor
    pyautogui.press('delete')
    pyautogui.click(x=978, y=491) #Pesquisar_Vendedor
    pyautogui.write("thalita conceicao")
    pyautogui.press('enter', presses=2, interval=0.5)
    time.sleep(0.6)
    
        # PROCESSAR_EXPORTAR
    pyautogui.hotkey('alt', 'p')
    time.sleep(3.5)
    pyautogui.hotkey('alt', 'l')
    pyautogui.press('enter')
    time.sleep(0.4)
    pyautogui.hotkey('ctrl', 'a')
    pyautogui.press('delete')
    time.sleep(0.4)
    
    print("Salvando Vendedor_9...")
    caminho_ods_9 = Vendedores["9"] 
    manipular_janela_windows(caminho_ods_9)
    time.sleep(0.6)
    
    pyautogui.press('enter', presses=2, interval=0.6)
    time.sleep(0.8)
    
        # ===== Vendedor_10 ======
    pyautogui.click(x=610, y=223) #Aba_Filtro
    pyautogui.click(x=615, y=325) #Aba_Vendas
    pyautogui.click(x=744, y=495) #Apagar_vendedor
    pyautogui.press('delete')
    pyautogui.click(x=978, y=491) #Pesquisar_Vendedor
    pyautogui.write("paloma jesus")
    pyautogui.press('enter', presses=2, interval=0.5)
    time.sleep(0.6)
    
        # PROCESSAR_EXPORTAR
    pyautogui.hotkey('alt', 'p')
    time.sleep(3.5)
    pyautogui.hotkey('alt', 'l')
    pyautogui.press('enter')
    time.sleep(0.4)
    pyautogui.hotkey('ctrl', 'a')
    pyautogui.press('delete')
    time.sleep(0.4)
    
    print("Salvando Vendedor_10...")
    caminho_ods_10 = Vendedores["10"] 
    manipular_janela_windows(caminho_ods_10)
    time.sleep(0.6)
    
    pyautogui.press('enter', presses=2, interval=0.6)
    time.sleep(0.8)
    
    """
        # ===== Vendedor_11 ======
    pyautogui.click(x=610, y=223) #Aba_Filtro
    pyautogui.click(x=615, y=325) #Aba_Vendas
    pyautogui.click(x=744, y=495) #Apagar_vendedor
    pyautogui.press('delete')
    pyautogui.click(x=978, y=491) #Pesquisar_Vendedor
    pyautogui.write("isabela lopes")
    pyautogui.press('enter', presses=2, interval=0.5)
    time.sleep(0.6)
    
        # PROCESSAR_EXPORTAR
    pyautogui.hotkey('alt', 'p')
    time.sleep(3.5)
    pyautogui.hotkey('alt', 'l')
    pyautogui.press('enter')
    time.sleep(0.4)
    pyautogui.hotkey('ctrl', 'a')
    pyautogui.press('delete')
    time.sleep(0.4)
    
    print("Salvando Vendedor_11...")
    caminho_ods_11 = Vendedores["11"] 
    manipular_janela_windows(caminho_ods_11)
    time.sleep(0.6)
    
    pyautogui.press('enter', presses=2, interval=0.6)
    time.sleep(0.8) 
    """
    
        # ===== Vendedor_12 ======
    pyautogui.click(x=610, y=223) #Aba_Filtro
    pyautogui.click(x=615, y=325) #Aba_Vendas
    pyautogui.click(x=744, y=495) #Apagar_vendedor
    pyautogui.press('delete')
    pyautogui.click(x=978, y=491) #Pesquisar_Vendedor
    pyautogui.write("cristina magalhaes")
    pyautogui.press('enter', presses=2, interval=0.5)
    time.sleep(0.6)
    
        # PROCESSAR_EXPORTAR
    pyautogui.hotkey('alt', 'p')
    time.sleep(3.5)
    pyautogui.hotkey('alt', 'l')
    pyautogui.press('enter')
    time.sleep(0.4)
    pyautogui.hotkey('ctrl', 'a')
    pyautogui.press('delete')
    time.sleep(0.4)
    
    print("Salvando Vendedor_12...")
    caminho_ods_12 = Vendedores["12"] 
    manipular_janela_windows(caminho_ods_12)
    time.sleep(0.6)
    
    pyautogui.press('enter', presses=2, interval=0.6)
    time.sleep(0.8)
    
    """
            # ===== Vendedor_13 ======
    pyautogui.click(x=610, y=223) #Aba_Filtro
    pyautogui.click(x=615, y=325) #Aba_Vendas
    pyautogui.click(x=744, y=495) #Apagar_vendedor
    pyautogui.press('delete')
    pyautogui.click(x=978, y=491) #Pesquisar_Vendedor
    pyautogui.write("????? ")
    pyautogui.press('enter', presses=2, interval=0.5)
    time.sleep(0.6)
    
        # PROCESSAR_EXPORTAR
    pyautogui.hotkey('alt', 'p')
    time.sleep(3.5)
    pyautogui.hotkey('alt', 'l')
    pyautogui.press('enter')
    time.sleep(0.4)
    pyautogui.hotkey('ctrl', 'a')
    pyautogui.press('delete')
    time.sleep(0.4)
    
    print("Salvando Vendedor_13...")
    caminho_ods_13 = Vendedores["13"] 
    manipular_janela_windows(caminho_ods_13)
    time.sleep(0.6)
    
    pyautogui.press('enter', presses=2, interval=0.6)
    time.sleep(0.8)
    """
    
    # ===== Vendedor_16 ======
    pyautogui.click(x=610, y=223) #Aba_Filtro
    pyautogui.click(x=615, y=325) #Aba_Vendas
    pyautogui.click(x=744, y=495) #Apagar_vendedor
    pyautogui.press('delete')
    pyautogui.click(x=962, y=476) #omitir_pesquisa
    pyautogui.click(x=978, y=491) #Pesquisar_Vendedor
    pyautogui.write("capital atacadista")
    pyautogui.press('enter')
    time.sleep(0.3)
    pyautogui.press('down', presses=2)
    pyautogui.press('enter')
    time.sleep(0.6)
    
        # PROCESSAR_EXPORTAR
    pyautogui.hotkey('alt', 'p')
    time.sleep(3.5)
    pyautogui.hotkey('alt', 'l')
    pyautogui.press('enter')
    time.sleep(0.4)
    pyautogui.hotkey('ctrl', 'a')
    pyautogui.press('delete')
    time.sleep(0.4)
    
    print("Salvando Vendedor_16...")
    caminho_ods_16 = Vendedores["16"] 
    manipular_janela_windows(caminho_ods_16)
    time.sleep(0.6)
    
    pyautogui.press('enter', presses=2, interval=0.6)
    time.sleep(0.8)

    
    print("Finalizado! ✅")
  
     # EXECUÇÃO
    # ============================================================
if __name__ == "__main__":
    executar()