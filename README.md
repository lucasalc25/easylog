# 🧩 EasyLog

Aplicação desktop desenvolvida em Python para automatizar tarefas operacionais em um sistema privado. A ferramenta auxilia na navegação por interfaces do sistema, com OCR para detectar elementos visuais na tela; automatiza interações com mouse e teclado; realiza o envio de mensagens via WhatsApp; registra ocorrências de eventos e processos corporativos; além de tratar e organizar planilhas geradas pelo sistema corporativo, estruturando os dados para facilitar o uso posterior.

Todo o processo é executado por meio de uma interface gráfica simples, voltada para reduzir o esforço manual e agilizar o fluxo de trabalho.

## ⚙️ Tecnologias utilizadas

- **Tkinter** – Interface gráfica
- **PyAutoGUI** – Automação de mouse e teclado
- **Pandas** – Manipulação de dados e planilhas
- **Pytesseract + OpenCV** – OCR e processamento de imagem
- **Pillow** – Captura e tratamento de imagens
- **Pynput** – Controle de teclado e mouse
- **NumPy** – Suporte a operações matriciais e arrays
- **Openpyxl** – Leitura e escrita em arquivos Excel (.xlsx)
- **Pathlib** – Manipulação de caminhos e diretórios
- **Datetime** – Manipulação de datas e horários
- **OS** – Operações no sistema de arquivos

## 💡 Funcionalidades principais

- Interface desktop para execução rápida de tarefas
- Automação de cliques, digitação e atalhos de teclado
- Captura e leitura de dados na tela via OCR (Pytesseract + OpenCV)
- Envio automático de mensagens via WhatsApp
- Registro de ocorrências de alunos com base em eventos e processos da corporação
- Leitura, tratamento e criação de relatórios com Pandas e Openpyxl
- Manipulação robusta de diretórios e datas com Pathlib e Datetime
- Validações, delays e simulação precisa de ações humanas

## 🔐 Acesso e limitações

- Este projeto foi desenvolvido exclusivamente para um sistema privado.
- A aplicação depende de acesso autenticado ao sistema interno;
- Não posso fornecer imagens, vídeos ou demonstrações públicas;
- **Atualmente não faço mais parte da empresa**, portanto não tenho mais acesso ao ambiente de produção.

## 🚀 Como executar

A automação foi desenvolvida para Windows. Os fluxos dependem de acesso autorizado ao sistema original, da interface esperada e do Tesseract OCR instalado no caminho usado pela configuração atual.

```powershell
git clone https://github.com/lucasalc25/easylog
cd easylog
python -m venv .venv
.\.venv\Scripts\python.exe -m pip install -r requirements.txt
.\.venv\Scripts\python.exe app.py
```

Não execute a automação como teste em uma sessão de trabalho: ela controla o mouse e o teclado e pode enviar mensagens ou registrar ocorrências.

### Verificação offline

O comando abaixo verifica a sintaxe sem abrir a aplicação, importar suas dependências ou se conectar ao sistema original. Como as funções de automação dependem daquele ambiente, essa verificação não substitui um teste de ponta a ponta.

```powershell
python -m compileall -q app.py bot.py config.py scripts
```

A formatação do código Python pode ser conferida com `ruff format --check app.py bot.py config.py scripts` (ferramenta opcional, não exigida para executar a aplicação).

## ✅ Status

Projeto finalizado e utilizado com sucesso durante minha atuação em ambiente corporativo.  

Atualmente não está em desenvolvimento ativo, como citado acima, mas o código base permanece disponível para fins de estudo e exibição em portfólio.

## 📫 Contato

<div align="start">
  <a href="https://www.linkedin.com/in/lucas-alcantara-holanda-673114213/" target="_blank">
    <img src="https://img.shields.io/badge/LinkedIn-0077B5?style=for-the-badge&logo=linkedin&logoColor=white" alt="LinkedIn" />
  </a>
  <a href="mailto:lucas.alc25@gmail.com" target="_blank">
    <img src="https://img.shields.io/badge/Email-D14836?style=for-the-badge&logo=gmail&logoColor=white" alt="Gmail" />
  </a>
  <a href="https://wa.me/5592994093550" target="_blank">
    <img src="https://img.shields.io/badge/WhatsApp-25D366?style=for-the-badge&logo=whatsapp&logoColor=white" alt="WhatsApp" />
  </a>
</div>
