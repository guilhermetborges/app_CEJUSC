import pandas as pd
import tkinter as tk
from tkinter import filedialog, messagebox, ttk, scrolledtext
import webbrowser

# ----------------------------------------------
# Função para gerar o texto da mensagem
# ----------------------------------------------
def gerar_mensagem(nome, processo, data, hora, link):
    return f"""
Convite para Audiência de Conciliação – CEJUSC Virtual Estadual

Prezado(a) {nome},

O Tribunal de Justiça do Estado de Mato Grosso, por meio do CEJUSC Virtual Estadual, convida você a participar da Audiência de Conciliação com a ENERGISA, uma oportunidade para dialogar, negociar e buscar um acordo sobre os débitos existentes em seu nome.
Caso os débitos já tenham sido quitados, pedimos que nos informe por esta mensagem.

A audiência será on-line, realizada por videoconferência, com a presença de um conciliador/mediador credenciado pelo Tribunal de Justiça do Estado de Mato Grosso.

📋 Dados da audiência
📌 Processo RPP n.º: {processo}
📅 Data e sala: {data}, às {hora} (horário de MT)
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
def exibir_mensagem():
    item = tree.selection()
    if not item:
        messagebox.showwarning("Atenção", "Selecione uma linha primeiro.")
        return

    valores = tree.item(item, "values")
    nome, data, hora, link, processo, telefone = valores
    texto = gerar_mensagem(nome, processo, data, hora, link)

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



def copiar_mensagem():
    texto = txt_mensagem.get("1.0", tk.END).strip()
    if not texto:
        messagebox.showwarning("Atenção", "Nenhuma mensagem para copiar.")
        return
    root.clipboard_clear()
    root.clipboard_append(texto)
    root.update()
    messagebox.showinfo("Copiado", "Mensagem copiada para a área de transferência!")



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


for col in cols:
    tree.heading(col, text=col)
    tree.column(col, width=180 if col != "Link" else 250)
tree.pack(fill="x", padx=10, pady=10)

frm_buttons = tk.Frame(root)
frm_buttons.pack(pady=5)
tk.Button(frm_buttons, text="📜 Gerar Mensagem", command=exibir_mensagem).grid(row=0, column=0, padx=5)
tk.Button(frm_buttons, text="💬 Abrir WhatsApp", command=lambda: abrir_whatsapp(tree.item(tree.selection(), "values")[5]) if tree.selection() else None).grid(row=0, column=1, padx=5)
tk.Button(frm_buttons, text="✅ Marcar como Enviada", command=marcar_enviada).grid(row=0, column=2, padx=5)
tk.Button(frm_buttons, text="Copiar mensagem", command=copiar_mensagem).grid(row=0, column=3, padx=5)


txt_mensagem = scrolledtext.ScrolledText(root, wrap=tk.WORD, height=18)
txt_mensagem.pack(fill="both", expand=True, padx=10, pady=10)

root.mainloop()
