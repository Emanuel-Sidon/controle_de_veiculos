# Controle de Veículos

Um sistema desktop construído em Python com interface gráfica moderna para gerenciar o fluxo de entrada e saída de veículos (operações de **Descarga** e **Carregamento**) em pátios ou armazéns. O aplicativo possui persistência em planilhas Excel e se integra diretamente com impressoras térmicas ESC/POS para a geração de senhas físicas, além de salvar backups em PDF.

## 🚀 Funcionalidades

- **Controle de Entrada:** Cadastro rápido de motoristas, veículos (cavalo e carretas), nota fiscal e modalidades (CIF/FOB).
- **Geração Automática de Senhas:** Atribui um número de senha único e sequencial para organizar o atendimento.
- **Impressão Térmica Direta:** Envia comandos brutos (ESC/POS) diretamente para uma impressora térmica (ex: EPSON TM-T20X) no Windows.
- **Backups em PDF:** Gera simultaneamente um cupom em formato `.pdf` para fins de auditoria, contendo todas as informações e um logo customizado.
- **Baixa de Saída:** Filtra registros pendentes por placa, senha, data ou operação, permitindo dar "baixa" de saída com registro de hora.
- **Cancelamentos:** Permite cancelar tickets emitidos incorretamente, movendo-os visualmente e na planilha para o status de "Cancelado".
- **Banco de Dados em Excel:** Todos os dados ficam salvos de forma organizada em abas dentro do arquivo `controle_veiculos.xlsx`.

## 🏗️ Arquitetura e Estrutura (Clean Code)

O projeto foi construído seguindo os princípios de *Clean Code*, dividindo as responsabilidades do sistema em módulos independentes, facilitando a manutenção e a escalabilidade:

1. **`controle_veiculos.py` (Interface Gráfica / UI)**
   - É o ponto de entrada principal do programa.
   - Responsável por montar todas as telas, abas e ler/validar o que o usuário digita.
   - Construído em cima do `tkinter` com o `ttkbootstrap` (estilo do Bootstrap para Python).

2. **`excel_handler.py` (Camada de Dados)**
   - Módulo isolado contendo toda a lógica de escrita e leitura de planilhas Excel.
   - Faz o uso do pacote `openpyxl`.
   - Controla a numeração de senhas através de um contador salvo localmente em `contador_senha.json`.

3. **`printer_handler.py` (Camada de Impressão)**
   - Módulo isolado focado no desenho visual dos cupons PDF (usando `reportlab`) e na comunicação de hardware via `pywin32`.
   - Contém a inteligência de conversão de imagens `.png` (logo) em matrizes de bytes hexadecimais compreendidos por impressoras matriciais/térmicas.

## 🛠️ Tecnologias e Bibliotecas Utilizadas

- **Python 3.12+**
- **ttkbootstrap:** UI moderna para o Tkinter.
- **openpyxl:** Manipulação do banco de dados (arquivos .xlsx).
- **reportlab:** Desenho vetorial de arquivos PDF.
- **Pillow (PIL):** Processamento da imagem de logotipo antes da impressão.
- **pywin32:** Comunicação em nível de Sistema Operacional com os drivers de impressão do Windows (`win32print`).

## 💻 Como Instalar e Executar

1. **Instale as dependências** abrindo um terminal na pasta do projeto e rodando:
   ```bash
   pip install ttkbootstrap openpyxl reportlab pillow pywin32
   ```

2. **Rode o aplicativo:**
   ```bash
   python controle_veiculos.py
   ```

*(Nota: Para customizar o logotipo, basta substituir o arquivo `logo.png` na mesma pasta do script principal).*

## 📦 Como Gerar o Executável (.exe)

O projeto possui um arquivo `controle_veiculos.spec` configurado. Caso queira transformá-lo em um executável autônomo (para máquinas que não possuem o Python instalado):

1. Instale o PyInstaller:
   ```bash
   pip install pyinstaller
   ```
2. Na pasta do projeto, execute o comando (ele irá ler as configurações, incluindo os novos arquivos refatorados):
   ```bash
   pyinstaller controle_veiculos.spec
   ```
3. O executável estará pronto na pasta `dist/`.
