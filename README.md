# 🤖 RPA Desktop: Automação de Relatórios ERP Santri ADM

Este projeto é uma solução de **RPA (Robotic Process Automation)** desenvolvida em **Python** para automatizar a extração, processamento e conversão de relatórios do sistema ERP Santri ADM.

## 📈 Impacto e Resultados
Antes da automação, o processo manual levava cerca de **10 minutos por ciclo**, sendo repetido 3 vezes ao dia, além de extrações periódicas semanais. 
* **Economia estimada:** ~150 minutos (2,5 horas) por semana.
* **Vantagem:** Eliminação de erro humano no preenchimento de filtros e agrupadores complexos.

## 🛠️ Tecnologias Utilizadas
* **Python 3.x**: Linguagem principal.
* **PyAutoGUI & Pywinauto**: Manipulação de interface gráfica (cliques, digitação e controle de janelas Windows).
* **Openpyxl & XML.etree**: Manipulação de dados e arquivos Excel.
* **Git Bash**: Ambiente de execução (contornando restrições de CMD/Terminal local).

## ⚙️ Funcionalidades
1.  **Navegação no ERP:** Acesso automático aos caminhos de relatórios específicos.
2.  **Filtragem Inteligente:** Aplicação de filtros de data e alteração de agrupadores de dados.
3.  **Processamento de Arquivos:**
    * Download/Impressão em formato `.xlsx`.
    * Conversão automática para `.ods` (preparando os dados para consumo via Power Query no Office 365).
4.  **Gestão de Arquivos:** Uso de `zipfile` e `pathlib` para organização de pastas e compactação de logs/relatórios.

## 🚀 Como Executar
Devido às restrições de segurança do ambiente (sem acesso ao CMD), este script foi validado para rodar via **Git Bash** integrado ao **VS Code**.

1. Certifique-se de que o interpretador Python está no PATH.
2. Abra o terminal Git Bash no VS Code.
3. Execute o script:
   ```bash
   python nome_do_seu_script.py