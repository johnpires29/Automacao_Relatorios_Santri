import os
import time
import pyautogui
import pyperclip

# ================= CONFIG =================
pyautogui.FAILSAFE = True
pyautogui.PAUSE = 0.2

PATH_ERP = r"C:\Santri\adm.exe"
PATH_MARCAS = r"C:\Users\capital\Desktop\JOHN\2. LISTAS PARA RELATORIOS\MARCAS_SUV_SW.txt"

DATA_INICIAL = "01 01 2026"
DATA_FINAL = "09 12 2026"

# ================= VENDEDORES =================
REL = r"C:\Users\capital\Desktop\JOHN\CARTEIRAS\1. TAXA_CONVERSAO\REL"

Vendedores = {
    "1": REL + r"\1. DEBORA.ods",
    "2": REL + r"\2. NEUBER.ods",
    "3": REL + r"\3. CLARIS.ods",
    "4": REL + r"\4. YAGO.ods",
    "5": REL + r"\5. JUH.ods",
    "6": REL + r"\6. ROTA 06.ods",
    "7": REL + r"\7. MALU.ods",
    "8": REL + r"\8. GUSTAVO.ods",
    "9": REL + r"\9. THALITA.ods",
    "10": REL + r"\10. PALOMA.ods",
    "11": REL + r"\11. CRIS.ods",
    #"12": REL + r"\12. CLARA.ods",
    #"13": REL + r"\13. CAROL.ods",

}

# Vendedores 2 em diante: (chave, texto digitado na pesquisa do ERP)
# Para reativar alguém, adicione a linha e o caminho em Vendedores.
LISTA_BUSCA = [
    ("2", "neuber"),
    ("3", "CLARIS"),
    ("4", "YAGO LOPES"),
    ("5", "juscelia"),
    #("6", "ROTA 06")
    ("7", "malu"),
    ("8", "gustavo farias"),
    ("9", "thalita conceicao"),
    ("10", "paloma jesus"),
    ("11", "cristina magalhaes"),
    #("11", "clara souza"),
    #("13", "carol")
    
]

# ================= FUNÇÕES =================

def colar_texto(texto):
    """Cola o texto via área de transferência (evita erro com acentos e caracteres especiais)."""
    pyperclip.copy(texto)
    time.sleep(0.2)
    pyautogui.hotkey('ctrl', 'v')


def manipular_janela_windows(caminho):
    time.sleep(1)
    colar_texto(caminho)
    time.sleep(0.8)
    pyautogui.press('enter')
    time.sleep(0.8)


def processar_e_salvar(chave, rotulo):
    # PROCESSAR_EXPORTAR
    pyautogui.hotkey('alt', 'p')
    time.sleep(3.5)
    pyautogui.hotkey('alt', 'l')
    pyautogui.press('enter')
    time.sleep(0.4)
    pyautogui.hotkey('ctrl', 'a')
    pyautogui.press('delete')
    time.sleep(0.4)

    print(f"Salvando {rotulo}...")
    manipular_janela_windows(Vendedores[chave])
    time.sleep(0.6)

    pyautogui.press('enter', presses=2, interval=0.6)
    time.sleep(0.8)


def trocar_vendedor(nome_busca):
    pyautogui.click(x=610, y=223)   # Aba_Filtro
    pyautogui.click(x=615, y=325)   # Aba_Vendas
    pyautogui.click(x=744, y=495)   # Apagar_vendedor
    pyautogui.press('delete')
    pyautogui.click(x=978, y=491)   # Pesquisar_Vendedor
    pyautogui.write(nome_busca)
    pyautogui.press('enter', presses=2, interval=0.5)
    time.sleep(0.8)


def executar():
    # Confere se os arquivos de destino estão em pastas que existem
    for chave, caminho in Vendedores.items():
        if not os.path.isdir(os.path.dirname(caminho)):
            print(f"⚠️ Pasta não encontrada para vendedor {chave}: {os.path.dirname(caminho)}")
            return
    if not os.path.isfile(PATH_MARCAS):
        print(f"⚠️ Arquivo de marcas não encontrado: {PATH_MARCAS}")
        return

    print("🚀 Iniciando ERP...")
    os.startfile(PATH_ERP)
    time.sleep(5)

    # LOGIN E SENHA ALTERÁVEIS, VERIFICAR ANTES DE EXECUTAR.
    pyautogui.write("3532")
    pyautogui.press('tab')
    pyautogui.write("kelly003")
    pyautogui.press('enter')
    time.sleep(6.7)

    print("📊 Abrindo relatório...")

    pyautogui.hotkey('alt', 'r')
    time.sleep(1)
    pyautogui.press('v')
    time.sleep(1)
    pyautogui.press('enter')
    time.sleep(1)
    pyautogui.press('n')
    time.sleep(2)

    # DATAS
    pyautogui.click(x=1007, y=369)
    time.sleep(1)
    pyautogui.write(DATA_INICIAL)
    pyautogui.press('enter')

    time.sleep(0.6)
    pyautogui.write(DATA_FINAL)
    pyautogui.press('enter')

    # AGRUPADOR
    pyautogui.click(x=610, y=258)
    time.sleep(1)

    # ===== Vendedor_1 ======
    pyautogui.click(x=978, y=491)
    pyautogui.write("deborah")
    pyautogui.press('enter', presses=2)
    time.sleep(1)

    # DEPARTAMENTO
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
    colar_texto(PATH_MARCAS)
    time.sleep(0.4)
    pyautogui.press('enter')

    processar_e_salvar("1", "Vendedor_1")

    # ===== Vendedores 2 em diante ======
    for chave, nome_busca in LISTA_BUSCA:
        trocar_vendedor(nome_busca)
        processar_e_salvar(chave, f"Vendedor_{chave}")

    print("Finalizado! ✅")


# EXECUÇÃO
if __name__ == "__main__":
    executar()