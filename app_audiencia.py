import pandas as pd
import tkinter as tk
from tkinter import filedialog, messagebox, ttk, scrolledtext
import webbrowser
from datetime import datetime
from openpyxl.styles import PatternFill

# ----------------------------------------------
# Função para gerar o texto da mensagem
# ----------------------------------------------
def gerar_mensagem(nome, processo, data, hora, link):     
    data_format = data.replace("-","/")
    if len(data_format) > 10:
        data_format = data_format[:10]

    partes = data_format.split('/')

    data_format_ofc = f"{partes[2]}/{partes[1]}/{partes[0]}"
        
   
    return f"""
Convite para Audiência de Conciliação – CEJUSC Virtual Estadual

Prezado(a) {nome},

O Tribunal de Justiça do Estado de Mato Grosso, por meio do CEJUSC Virtual Estadual, convida você a participar da Audiência de Conciliação com a ENERGISA, uma oportunidade para dialogar, negociar e buscar um acordo sobre os débitos existentes em seu nome.
Caso os débitos já tenham sido quitados, pedimos que nos informe por esta mensagem.

A audiência será on-line, realizada por videoconferência, com a presença de um conciliador/mediador credenciado pelo Tribunal de Justiça do Estado de Mato Grosso.

📋 Dados da audiência
📌 Processo RPP n.º: {processo}
📅 Data e sala: {data_format_ofc}, às {hora} (horário de MT)
🔗 Link de acesso: {link}

🖥️ Orientações para participar
Para utilização de smartphone é necessário a instalação prévia do aplicativo Teams (antes de acessar o link da audiência), que se encontra disponível gratuitamente na loja virtual de aplicativos, sendo desnecessário a criação/abertura de uma “conta Microsoft”.
Tutorial de utilização do Teams para Acesso as audiências (https://www.youtube.com/watch?v=4t3zOpasD1s&list=PLL9e2waGUuu_vNAjdsBfn2jJkbs7s3Iyd&index=5)

No dia e horário agendados, acesse o link e entre como convidado, utilizando seu nome completo.
Tenha em mãos seus documentos pessoais originais, preferencialmente CNH. Caso não possua, utilize RG ou algum outro documento oficial com foto.
Certifique-se de que seu celular ou computador esteja carregado e, se possível, mantenha o carregador por perto.
Escolha um ambiente tranquilo e iluminado, com roupas adequadas, preferencialmente em sua residência, para evitar interrupções.
O conciliador poderá entrar em contato previamente para confirmar a presença e prestar informações sobre o acesso à audiência.

Em caso de dúvidas, entre em contato com o CEJUSC Virtual Estadual – MT pelo telefone/WhatsApp: (66) 9.9332-5268.

Contamos com sua participação!
Promova o diálogo. Construa o acordo.
"""

def gerar_lembrete(nome, processo, data, hora, link):     
    data_format = data.replace("-","/")
    if len(data_format) > 10:
        data_format = data_format[:10]

    partes = data_format.split('/')

    data_format_ofc = f"{partes[2]}/{partes[1]}/{partes[0]}"

    return f"""
📌 PODER JUDICIÁRIO DE MT – CEJUSC VIRTUAL ESTADUAL
Lembramos que sua audiência de conciliação referente ao processo nº {processo} será:
🗓 {data_format_ofc} ⏰ {hora} (horário de MT)
💻 Link: {link}

A audiência será on-line, pelo aplicativo Microsoft Teams.
👉 Clique no link acima e escolha “Ingressar na reunião”.
Sua presença é muito importante!
Dúvidas: (65) 99332-5268.
"""

# ----------------------------------------------
# Abrir WhatsApp no navegador
# ----------------------------------------------
def abrir_whatsapp(telefone):
    telefone = str(telefone)
    telefone = telefone.replace("(", "").replace(")", "").replace("-", "").replace(" ", "")
    if not telefone.startswith("55"):
        telefone = f"55{telefone}"
    webbrowser.open(f"https://wa.me/{telefone}")

# ----------------------------------------------
# Carregar planilha (por posição de coluna)
# ----------------------------------------------
def carregar_planilha():
    caminho = filedialog.askopenfilename(filetypes=[("Planilhas Excel", "*.xlsx")])
    if not caminho:
        return

    try:
        df = pd.read_excel(caminho, header=0)

        # Verifica se há ao menos 6 colunas
        if df.shape[1] < 6:
            raise ValueError("A planilha deve ter pelo menos 6 colunas (nome, data, hora, link, processo, telefone).")

        # Lê colunas pela posição (índice fixo)
        for i, row in df.iterrows():
            nome = row.iloc[0]
            data = row.iloc[1]
            hora = row.iloc[2]
            link = row.iloc[3]
            processo = row.iloc[4]
            telefone = row.iloc[5]

            tree.insert("", "end", values=(nome, data, hora, link, processo, telefone))

        messagebox.showinfo("Sucesso", "Planilha carregada com sucesso!")

    except Exception as e:
        messagebox.showerror("Erro", f"Erro ao carregar planilha:\n{e}")

# ----------------------------------------------
# Exibir mensagem gerada
# ----------------------------------------------
def exibir_mensagem_convite():
    item = tree.selection()
    if not item:
        messagebox.showwarning("Atenção", "Selecione uma linha primeiro.")
        return

    valores = tree.item(item, "values")
    nome, data, hora, link, processo, telefone = valores
    texto = gerar_mensagem(nome, processo, data, hora, link)

    txt_mensagem.delete(1.0, tk.END)
    txt_mensagem.insert(tk.END, texto)


def exibir_mensagem_lembrete():
    item = tree.selection()
    if not item:
        messagebox.showwarning("Atenção", "Selecione uma linha primeiro.")
        return

    valores = tree.item(item, "values")
    nome, data, hora, link, processo, telefone = valores
    texto = gerar_lembrete(nome, processo, data, hora, link)

    txt_mensagem.delete(1.0, tk.END)
    txt_mensagem.insert(tk.END, texto)
# ----------------------------------------------
# Marcar como enviada 
# ----------------------------------------------
def marcar_enviada():
    item = tree.selection()
    if not item:
        messagebox.showwarning("Atenção", "Selecione uma linha para marcar.")
        return
    tree.item(item, tags=("enviada",))


def marcar_sem_whats():
    item = tree.selection()
    if not item:
        messagebox.showwarning("Atenção", "Selecione uma linha para marcar.")
        return
    tree.item(item, tags=("sem_whats",))


def copiar_mensagem():
    texto = txt_mensagem.get("1.0", tk.END).strip()
    if not texto:
        messagebox.showwarning("Atenção", "Nenhuma mensagem para copiar.")
        return
    root.clipboard_clear()
    root.clipboard_append(texto)
    root.update()

def limpar_excel():
    for item in tree.get_children():
        tree.delete(item)
    txt_mensagem.delete(1.0, tk.END)
    messagebox.showinfo("Limpeza concluída")



def salvar_excel():
    try:
        agora = datetime.now().strftime("%Y/%m/%d_%H")
        name = f"ajustado_{agora}ok.xlsx"
        # Abrir janela para escolher onde salvar
        caminho = filedialog.asksaveasfilename(
            initialfile=name,
            defaultextension=".xlsx",
            filetypes=[("Planilha Excel", "*.xlsx")],
            title="Salvar tabela como Excel"
        )
        if not caminho:
            return  # usuário cancelou

        # Extrair dados da Treeview
        dados = []
        for item in tree.get_children():
            valores = list(tree.item(item, "values"))
            tags = tree.item(item, "tags")

            if "enviada" in tags:
                status = "Feita"
            elif "sem_whats" in tags:
                status = "Não feita"
            else:
                status = "Pendente"

            valores.append(status)
            dados.append(valores)

        # Criar DataFrame com nova coluna "Status"
        cols = ["Nome", "Data", "Hora", "Link", "Processo", "Telefone", "Status"]
        df = pd.DataFrame(dados, columns=cols)

        # Salvar para Excel
        with pd.ExcelWriter(caminho, engine="openpyxl") as writer:
            df.to_excel(writer, index=False, sheet_name="CEJUSC")

            # Colorir linhas no Excel
            ws = writer.sheets["CEJUSC"]

            from openpyxl.styles import PatternFill

            green_fill = PatternFill(start_color="00B050", end_color="00B050", fill_type="solid")  # verde
            red_fill = PatternFill(start_color="FF0000", end_color="FF0000", fill_type="solid")    # vermelho

            for i, status in enumerate(df["Status"], start=2):  # começa na linha 2 (linha 1 = cabeçalho)
                if status == "Feita":
                    for col in range(1, len(cols) + 1):
                        ws.cell(row=i, column=col).fill = green_fill
                elif status == "Não feita":
                    for col in range(1, len(cols) + 1):
                        ws.cell(row=i, column=col).fill = red_fill

        messagebox.showinfo("Sucesso", f"Planilha salva com sucesso em:\n{caminho}")

    except Exception as e:
        messagebox.showerror("Erro", f"Erro ao salvar planilha:\n{e}")




# ----------------------------------------------
# Interface Tkinter
# ----------------------------------------------
root = tk.Tk()
root.title("Gerador de Mensagens CEJUSC")
root.geometry("1200x700")

frm_top = tk.Frame(root)
frm_top.pack(pady=10)
tk.Button(frm_top, text="📂 Carregar Planilha Excel", command=carregar_planilha).pack()

cols = ["Nome", "Data", "Hora", "Link", "Processo", "Telefone"]
tree = ttk.Treeview(root, columns=cols, show="headings", height=10)



# Define estilo para a tag "enviada"
tree.tag_configure("enviada", background="green",foreground="white")
tree.tag_configure("sem_whats", background="red",foreground="white")


for col in cols:
    tree.heading(col, text=col)
    tree.column(col, width=180 if col != "Link" else 250)
tree.pack(fill="x", padx=10, pady=10)

frm_buttons = tk.Frame(root)
frm_buttons.pack(pady=5)
tk.Button(frm_buttons, text="📜msg LEMBRETE", command=exibir_mensagem_lembrete).grid(row=0, column=0, padx=5)
tk.Button(frm_buttons, text="📜msg Convite", command=exibir_mensagem_convite).grid(row=0, column=1, padx=5)
tk.Button(frm_buttons, text="💬 Abrir WhatsApp", command=lambda: abrir_whatsapp(tree.item(tree.selection(), "values")[5]) if tree.selection() else None).grid(row=0, column=2, padx=5)
tk.Button(frm_buttons, text="Copiar mensagem", command=copiar_mensagem).grid(row=0, column=3, padx=5)
tk.Button(frm_buttons, text="✅ Marcar como Enviada", command=marcar_enviada).grid(row=0, column=4, padx=5)
tk.Button(frm_buttons, text="🟥 Marcar como não enviado", command=marcar_sem_whats).grid(row=0, column=5, padx=5)
tk.Button(frm_buttons, text="limpar excel", command=limpar_excel).grid(row=0, column=6, padx=5)
tk.Button(frm_buttons, text="💾 Salvar Excel", command=salvar_excel).grid(row=0, column=7, padx=5)




txt_mensagem = scrolledtext.ScrolledText(root, wrap=tk.WORD, height=18)
txt_mensagem.pack(fill="both", expand=True, padx=10, pady=10)

root.mainloop()
