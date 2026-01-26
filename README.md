Gerador de Mensagens e Lembretes - CEJUSC
Este é um aplicativo desktop desenvolvido em Python para facilitar a comunicação entre o CEJUSC e os cidadãos. Ele automatiza a geração de mensagens de convite e lembrete para audiências de conciliação via WhatsApp, processando dados diretamente de planilhas Excel.

🚀 Funcionalidades
Importação de Planilha: Carrega dados automaticamente (Nome, Data, Hora, Link, Processo e Telefone).

Geração de Mensagens Customizadas:

Convite: Mensagem completa com orientações sobre o uso do Microsoft Teams e documentos necessários.

Lembrete: Mensagem curta e direta para reforçar a data e hora do compromisso.

Integração com WhatsApp: Abre o chat do destinatário diretamente no navegador com um clique.

Gestão de Status: Permite marcar linhas como "Enviadas" (Verde) ou "Não Enviadas/Sem WhatsApp" (Vermelho).

Exportação de Relatório: Salva uma nova planilha Excel com o status de cada atendimento e cores correspondentes para controle administrativo.

🛠️ Tecnologias Utilizadas
Python 3.x

Pandas: Manipulação de dados e leitura de Excel.

Tkinter: Interface gráfica (GUI).

Openpyxl: Formatação e estilização de arquivos Excel.

Webbrowser: Automação da abertura de links externos.

📋 Estrutura da Planilha Esperada
Para o correto funcionamento, a planilha .xlsx deve conter as seguintes colunas (nesta ordem):

Nome do destinatário.

Data da audiência.

Hora da audiência.

Link da sala virtual (Teams).

Número do Processo.

Telefone (com DDD).

🔧 Como Instalar
Clone o repositório:

Bash

git clone https://github.com/seu-usuario/nome-do-repositorio.git
Instale as dependências necessárias:

Bash

pip install pandas openpyxl
Execute o aplicativo:

Bash

python main.py
📖 Como Usar
Clique em "Carregar Planilha Excel" e selecione seu arquivo de dados.

Selecione uma linha na tabela exibida.

Escolha entre gerar a mensagem de Convite ou Lembrete.

Clique em "Copiar mensagem" e depois em "Abrir WhatsApp".

Cole a mensagem no chat do navegador.

Utilize os botões de status (✅ ou 🟥) para organizar seu progresso.

Ao final, utilize o botão "Salvar Excel" para gerar o relatório de produtividade.


Este projeto é voltado para uso institucional e educacional. 
