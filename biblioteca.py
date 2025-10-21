import tkinter as tk
from tkinter import ttk, messagebox
import pandas as pd
import os
import subprocess
from datetime import datetime
from PIL import Image, ImageTk

# --- VARIÁVEIS GLOBAIS ---
df_global = None # DataFrame em memória para acesso rápido

def get_filename_for_tipologia(tipologia):
    """Gera um nome de arquivo padronizado para uma dada tipologia."""
    # Remove acentos, espaços e converte para minúsculas para um nome de arquivo seguro
    safe_name = tipologia.lower().replace(' ', '_').replace('ç', 'c').replace('ã', 'a')
    return f'biblioteca_{safe_name}.xlsx'

# --- FUNÇÕES ---
def inicializar_dados():
    """Função mantida por compatibilidade, mas a carga de dados agora é feita sob demanda na aba de pesquisa."""
    global df_global
    df_global = pd.DataFrame(columns=all_columns)
    pass

def validar_data(data_str):
    if not data_str: return True
    try:
        datetime.strptime(data_str, '%d/%m/%Y')
        return True
    except ValueError: return False

def salvar_dados(tipologia, entries, obs_text):
    """Coleta, valida e salva os dados em sua respectiva planilha de tipologia."""
    dados = {entry['label']: entry['widget'].get() for entry in entries}
    dados['Tipologia'] = tipologia
    dados['Observação'] = obs_text.get("1.0", tk.END).strip()

    if not dados.get('Registro') or not dados.get('Título'):
        messagebox.showwarning("Atenção", "Os campos 'Registro' e 'Título' são obrigatórios.")
        return

    if not validar_data(dados.get('Data')):
        messagebox.showwarning("Atenção", "Formato de data inválido. Use DD/MM/AAAA.")
        return

    filename = get_filename_for_tipologia(tipologia)
    df_local = pd.DataFrame(columns=all_columns)
    if os.path.exists(filename):
        df_local = pd.read_excel(filename)

    if 'Registro' in df_local.columns and not df_local.empty:
        registros_existentes = df_local['Registro'].astype(str).tolist()
        if dados['Registro'] in registros_existentes:
            messagebox.showerror("Erro", f"O Registro '{dados['Registro']}' já existe na planilha {filename}!")
            return

    try:
        novo_registro = pd.DataFrame([dados])
        df_local = pd.concat([df_local, novo_registro], ignore_index=True)
        df_local.to_excel(filename, index=False)
        messagebox.showinfo("Sucesso", "Dados salvos com sucesso!")
        # Limpa os campos após salvar com sucesso
        limpar_campos(entries, obs_text)
        # Atualiza a visualização na aba de pesquisa
        atualizar_visualizacao_pesquisa()
    except Exception as e:
        messagebox.showerror("Erro ao Salvar", f"Ocorreu um erro ao salvar os dados.\nVerifique se o arquivo Excel não está aberto.\n\nErro: {e}")

def limpar_campos(entries, obs_text):
    for entry in entries:
        entry['widget'].delete(0, tk.END)
    obs_text.delete("1.0", tk.END)

def abrir_planilha_geral():
    """Salva o DataFrame global consolidado em um único arquivo Excel e o abre."""
    global df_global
    if df_global is None or df_global.empty:
        messagebox.showwarning("Atenção", "Não há dados para exportar. Realize uma pesquisa ou clique em 'Mostrar Todos' primeiro.")
        return

    filename = "biblioteca_geral.xlsx"
    try:
        # Garante que os dados estão ordenados como na visualização, se necessário (opcional)
        df_global.to_excel(filename, index=False)
        messagebox.showinfo("Sucesso", f"Planilha geral '{filename}' criada com sucesso!")
        if os.name == 'nt': os.startfile(filename)
        else: subprocess.call(('open' if sys.platform == 'darwin' else 'xdg-open', filename))
    except Exception as e:
        messagebox.showerror("Erro ao Gerar Planilha", f"Não foi possível criar ou abrir a planilha geral.\n\nErro: {e}")

def abrir_planilha():
    """Abre a planilha correspondente à aba ativa."""
    try:
        selected_tab_index = tab_control.index(tab_control.select())
        tipologia_ativa = tab_control.tab(selected_tab_index, 'text')
        
        # Não faz sentido abrir planilha para a aba de pesquisa
        if tipologia_ativa == 'Pesquisar Tudo':
            messagebox.showinfo("Informação", "Selecione uma aba de cadastro (Livro, Folhetos, etc.) para ver a planilha correspondente.")
            return

        filename = get_filename_for_tipologia(tipologia_ativa)

        if not os.path.exists(filename):
            messagebox.showwarning("Atenção", f"Nenhum dado foi salvo para '{tipologia_ativa}' ainda. O arquivo '{filename}' não existe.")
            return

        if os.name == 'nt': os.startfile(filename)
        else: subprocess.call(('open' if sys.platform == 'darwin' else 'xdg-open', filename))
    except Exception as e:
        messagebox.showerror("Erro", f"Não foi possível abrir o arquivo.\n{e}")

def atualizar_visualizacao_pesquisa(df_filtrado=None):
    """Carrega todos os dados de todas as planilhas, os combina e exibe na tabela."""
    global df_global
    
    # Se um DataFrame filtrado for fornecido, use-o. Caso contrário, recarregue tudo.
    if df_filtrado is None:
        todos_os_dfs = []
        for tipologia in tipologias:
            filename = get_filename_for_tipologia(tipologia)
            if os.path.exists(filename):
                try:
                    df_temp = pd.read_excel(filename)
                    todos_os_dfs.append(df_temp)
                except Exception as e:
                    print(f"Erro ao ler {filename}: {e}")
        
        if todos_os_dfs:
            df_global = pd.concat(todos_os_dfs, ignore_index=True)
        else:
            df_global = pd.DataFrame(columns=all_columns)

    # Limpa a visualização antiga
    for item in result_tree.get_children():
        result_tree.delete(item)

    df_para_mostrar = df_filtrado if df_filtrado is not None else df_global
    
    if df_para_mostrar is not None and not df_para_mostrar.empty:
        df_temp = df_para_mostrar.astype(str)
        for index, row in df_temp.iterrows():
            result_tree.insert('', tk.END, values=list(row))

def buscar_registro():
    """Filtra o DataFrame em memória e atualiza a visualização."""
    termo_busca = search_entry.get().strip().lower()
    if not termo_busca:
        atualizar_visualizacao_pesquisa()
        return
    if df_global is None or df_global.empty: return
    df_filtrado = df_global[df_global['Registro'].astype(str).str.lower().str.contains(termo_busca, na=False)]
    atualizar_visualizacao_pesquisa(df_filtrado)

def excluir_registro():
    """Exclui o registro selecionado do arquivo de planilha correto."""
    selected_item = result_tree.focus()
    if not selected_item:
        messagebox.showwarning("Atenção", "Selecione um registro para excluir.")
        return

    item_values = result_tree.item(selected_item, 'values')
    # Identifica o registro e a tipologia pelas colunas correspondentes
    registro_para_excluir = item_values[all_columns.index('Registro')]
    tipologia_do_registro = item_values[all_columns.index('Tipologia')]
    autor = item_values[all_columns.index('Autor')]

    confirm = messagebox.askyesno("Confirmar Exclusão", f"Tem certeza que deseja excluir o registro?\n\nRegistro: {registro_para_excluir}\nAutor: {autor}\nTipologia: {tipologia_do_registro}")
    if confirm:
        filename = get_filename_for_tipologia(tipologia_do_registro)
        if not os.path.exists(filename):
            messagebox.showerror("Erro", f"Arquivo de origem '{filename}' não encontrado!")
            return
        
        try:
            df_local = pd.read_excel(filename)
            df_local = df_local[df_local['Registro'].astype(str) != str(registro_para_excluir)]
            df_local.to_excel(filename, index=False)
            messagebox.showinfo("Sucesso", "Registro excluído com sucesso.")
            # Recarrega a visualização da pesquisa para refletir a exclusão
            atualizar_visualizacao_pesquisa()
        except Exception as e:
            messagebox.showerror("Erro ao Salvar", f"Não foi possível salvar as alterações no arquivo '{filename}'.\n\nErro: {e}")

def editar_registro():
    """Abre uma nova janela para editar o registro selecionado."""
    selected_item = result_tree.focus()
    if not selected_item:
        messagebox.showwarning("Atenção", "Selecione um registro para editar.")
        return

    item_values = {all_columns[i]: result_tree.item(selected_item, 'values')[i] for i in range(len(all_columns))}

    edit_window = tk.Toplevel(app)
    edit_window.title("Editar Registro")
    edit_window.geometry("700x600")

    edit_entries = []
    for i, (key, value) in enumerate(item_values.items()):
        if key not in ['Tipologia', 'Observação']:
            label = ttk.Label(edit_window, text=f"{key}:")
            label.grid(row=i // 2, column=(i % 2) * 2, padx=10, pady=5, sticky='w')
            entry = ttk.Entry(edit_window, width=40)
            entry.grid(row=i // 2, column=(i % 2) * 2 + 1, padx=10, pady=5, sticky='ew')
            entry.insert(0, value)
            if key == 'Registro':
                entry.config(state='readonly')
            edit_entries.append({'label': key, 'widget': entry})
    
    edit_window.grid_columnconfigure(1, weight=1)
    edit_window.grid_columnconfigure(3, weight=1)

    # Tipologia e Observação
    tipologia_label = ttk.Label(edit_window, text="Tipologia:")
    tipologia_label.grid(row=len(campos_registro)//2 + 1, column=0, padx=10, pady=5, sticky='w')
    edit_tipologia_var = tk.StringVar(value=item_values.get('Tipologia'))
    edit_tipologia_menu = ttk.OptionMenu(edit_window, edit_tipologia_var, item_values.get('Tipologia'), *tipologias)
    edit_tipologia_menu.grid(row=len(campos_registro)//2 + 1, column=1, padx=10, pady=5, sticky='w')

    obs_label = ttk.Label(edit_window, text="Observação:")
    obs_label.grid(row=len(campos_registro)//2 + 2, column=0, padx=10, pady=5, sticky='nw')
    edit_obs_text = tk.Text(edit_window, height=5)
    edit_obs_text.grid(row=len(campos_registro)//2 + 2, column=1, columnspan=3, padx=10, pady=5, sticky='ew')
    edit_obs_text.insert("1.0", item_values.get('Observação'))

    def salvar_edicao():
        novos_dados = {e['label']: e['widget'].get() for e in edit_entries}
        novos_dados['Tipologia'] = edit_tipologia_var.get()
        novos_dados['Observação'] = edit_obs_text.get("1.0", tk.END).strip()

        registro_id = novos_dados['Registro']
        tipologia_do_registro = novos_dados['Tipologia']
        filename = get_filename_for_tipologia(tipologia_do_registro)

        if not os.path.exists(filename):
            messagebox.showerror("Erro", f"Arquivo de origem '{filename}' não encontrado!", parent=edit_window)
            return

        try:
            df_local = pd.read_excel(filename)
            idx = df_local[df_local['Registro'].astype(str) == str(registro_id)].index

            if not idx.empty:
                for col, val in novos_dados.items():
                    df_local.loc[idx, col] = val
                
                df_local.to_excel(filename, index=False)
                messagebox.showinfo("Sucesso", "Registro atualizado com sucesso.", parent=edit_window)
                edit_window.destroy()
                atualizar_visualizacao_pesquisa()
            else:
                messagebox.showerror("Erro", f"Registro '{registro_id}' não encontrado no arquivo '{filename}'.", parent=edit_window)

        except Exception as e:
            messagebox.showerror("Erro ao Salvar", f"Não foi possível salvar as alterações no arquivo '{filename}'.\n\nErro: {e}", parent=edit_window)

    btn_salvar_edicao = ttk.Button(edit_window, text="Salvar Alterações", command=salvar_edicao)
    btn_salvar_edicao.grid(row=len(campos_registro)//2 + 3, column=0, columnspan=4, pady=20)

def ver_registro_individual():
    """Abre uma nova janela para visualizar os detalhes de um registro selecionado."""
    selected_item = result_tree.focus()
    if not selected_item:
        messagebox.showwarning("Atenção", "Selecione um registro para visualizar.")
        return

    item_values = {all_columns[i]: result_tree.item(selected_item, 'values')[i] for i in range(len(all_columns))}

    view_window = tk.Toplevel(app)
    view_window.title("Detalhes do Registro")
    view_window.geometry("500x550")
    
    main_frame = ttk.Frame(view_window, padding="15")
    main_frame.pack(expand=True, fill="both")

    row_counter = 0
    for key, value in item_values.items():
        key_label = ttk.Label(main_frame, text=f"{key}:", font=("Arial", 10, "bold"))
        key_label.grid(row=row_counter, column=0, padx=5, pady=4, sticky='ne')

        value_label = ttk.Label(main_frame, text=value, wraplength=350, justify=tk.LEFT)
        value_label.grid(row=row_counter, column=1, padx=5, pady=4, sticky='nw')
        
        row_counter += 1

    main_frame.grid_columnconfigure(1, weight=1)

    close_button = ttk.Button(main_frame, text="Fechar", command=view_window.destroy)
    close_button.grid(row=row_counter, column=0, columnspan=2, pady=20)

def ir_para_pesquisa():
    # Encontra a aba de pesquisa pelo texto para garantir que funcione após a reordenação
    for i, tab in enumerate(tab_control.tabs()):
        if tab_control.tab(tab, 'text') == 'Pesquisar Tudo':
            tab_control.select(i)
            break

def on_tab_selected(event):
    selected_tab = event.widget.select()
    if not selected_tab: return
    tab_text = event.widget.tab(selected_tab, "text")
    if tab_text == "Pesquisar Tudo":
        atualizar_visualizacao_pesquisa()

# --- DEFINIÇÕES DE LAYOUT ---
campos_registro = [
    'Data', 'Registro', 'Autor', 'Título', 'Local', 'Editora',
    'Edição', 'Volume', 'Ano', 'Exemplar', 'Quantidade', 'Origem',
    'Cutter', 'Classificação - CDU', 'Assuntos'
]
tipologias = ['Livro', 'Folhetos', 'Multimeios', 'Periódicos', 'Plaquetes', 'Obras Raras', 'Folhetos de Cordel', 'Outros']
all_columns = campos_registro + ['Tipologia', 'Observação'] # Definido globalmente

def create_registration_form(parent_tab, tipologia):
    """Cria um formulário de cadastro completo dentro de uma aba (parent_tab)."""
    entries = []

    # 1. Frame dos campos de registro
    registro_frame = ttk.LabelFrame(parent_tab, text="Registro de Material Bibliográfico", padding="10")
    registro_frame.pack(fill=tk.X, expand=False, pady=5)

    for i, campo_text in enumerate(campos_registro):
        label = ttk.Label(registro_frame, text=f"{campo_text}:")
        label.grid(row=i // 2, column=(i % 2) * 2, padx=5, pady=5, sticky='w')
        entry = ttk.Entry(registro_frame, width=40)
        entry.grid(row=i // 2, column=(i % 2) * 2 + 1, padx=5, pady=5, sticky='ew')
        entries.append({'label': campo_text, 'widget': entry})

    registro_frame.grid_columnconfigure(1, weight=1)
    registro_frame.grid_columnconfigure(3, weight=1)

    # 2. Frame de observação
    obs_frame = ttk.LabelFrame(parent_tab, text="Observação", padding="10")
    obs_frame.pack(fill=tk.X, expand=False, pady=5)
    obs_text = tk.Text(obs_frame, height=5)
    obs_text.pack(fill=tk.BOTH, expand=True, padx=5, pady=5)

    # 3. Frame de botões
    botoes_frame = ttk.Frame(parent_tab, padding="10")
    botoes_frame.pack(fill=tk.X, pady=10)
    
    # Comandos dos botões com lambda para passar os argumentos corretos
    btn_salvar = ttk.Button(botoes_frame, text="Salvar", command=lambda: salvar_dados(tipologia, entries, obs_text))
    btn_salvar.pack(side=tk.LEFT, padx=10, ipadx=10, ipady=5)

    btn_limpar = ttk.Button(botoes_frame, text="Limpar Campos", command=lambda: limpar_campos(entries, obs_text))
    btn_limpar.pack(side=tk.LEFT, padx=10, ipadx=10, ipady=5)

    btn_pesquisar = ttk.Button(botoes_frame, text="Pesquisar Tudo", command=ir_para_pesquisa)
    btn_pesquisar.pack(side=tk.LEFT, padx=10, ipadx=10, ipady=5)

    btn_abrir = ttk.Button(botoes_frame, text="Ver Planilha Excel", command=abrir_planilha)
    btn_abrir.pack(side=tk.RIGHT, padx=10, ipadx=10, ipady=5)

    return entries, obs_text


# --- INTERFACE GRÁFICA ---
app = tk.Tk()
app.title("Sistema de Catalogação da Biblioteca")
app.geometry("900x700")
app.configure(bg='white') # Define um fundo branco para a janela principal

# --- CABEÇALHO ---
header_frame = tk.Frame(app, bg='#ff6666')
header_frame.pack(side=tk.TOP, fill=tk.X)

# Tenta carregar e adicionar a imagem do logo
try:
    image_path = r'C:\Users\Wenderson Barboza\OneDrive\Área de Trabalho\fcja2.jpg'
    original_image = Image.open(image_path)
    # Redimensiona a imagem para uma altura de 60 pixels (um pouco maior)
    h_size = 60
    ratio = original_image.width / original_image.height
    w_size = int(h_size * ratio)
    resized_image = original_image.resize((w_size, h_size), Image.Resampling.LANCZOS)
    logo_image = ImageTk.PhotoImage(resized_image)
    
    logo_label = tk.Label(header_frame, image=logo_image, bg='#ff6666')
    logo_label.image = logo_image # Mantém uma referência
    logo_label.pack(side=tk.LEFT, padx=10, pady=2) # Padding vertical reduzido
except FileNotFoundError:
    print("AVISO: Arquivo 'fcja2.jpg' não encontrado na Área de Trabalho. O logo não será exibido.")
except Exception as e:
    print(f"AVISO: Erro ao carregar o logo: {e}")

header_label = tk.Label(header_frame, text="Sistema de Catalogação da Biblioteca", bg='#ff6666', fg='white', font=("Arial", 18, "bold"))
# O expand=True centraliza o texto no espaço restante
header_label.pack(expand=True, pady=2) # Padding vertical reduzido

# --- RODAPÉ ---
footer_frame = tk.Frame(app, bg='#ff6666', height=30)
footer_frame.pack(side=tk.BOTTOM, fill=tk.X)
footer_label = tk.Label(footer_frame, text="Desenvolvido por [ Wenderson Barboza] - 2024", bg='#ff6666', fg='white', font=("Arial", 9))
footer_label.pack(pady=5)

# --- Abas (Notebook) ---
tab_control = ttk.Notebook(app)
tab_control.pack(expand=1, fill="both", padx=10, pady=5)
tab_control.bind("<<NotebookTabChanged>>", on_tab_selected)

# Cria uma aba para cada tipologia
for tipologia in tipologias:
    tab = ttk.Frame(tab_control, padding="10")
    tab_control.add(tab, text=tipologia)
    create_registration_form(tab, tipologia)

# Adiciona a aba de Pesquisa por último
tab_pesquisa = ttk.Frame(tab_control, padding="10")
tab_control.add(tab_pesquisa, text='Pesquisar Tudo')


# --- ABA DE PESQUISA ---
search_frame = ttk.LabelFrame(tab_pesquisa, text="Filtrar Registros", padding="10")
search_frame.pack(fill=tk.X, pady=10)

search_label = ttk.Label(search_frame, text="Registro:")
search_label.pack(side=tk.LEFT, padx=5)
search_entry = ttk.Entry(search_frame, width=30)
search_entry.pack(side=tk.LEFT, padx=5, fill=tk.X, expand=True)

search_button = ttk.Button(search_frame, text="Filtrar", command=buscar_registro)
search_button.pack(side=tk.LEFT, padx=10)

show_all_button = ttk.Button(search_frame, text="Mostrar Todos", command=atualizar_visualizacao_pesquisa)
show_all_button.pack(side=tk.LEFT, padx=10)

# Frame para os botões de ação (Editar/Excluir)
acoes_frame = ttk.Frame(tab_pesquisa, padding=(0, 10))
acoes_frame.pack(fill=tk.X)

btn_editar = ttk.Button(acoes_frame, text="Editar Selecionado", command=editar_registro)
btn_editar.pack(side=tk.LEFT, padx=5)

btn_visualizar = ttk.Button(acoes_frame, text="Registro Individual", command=ver_registro_individual)
btn_visualizar.pack(side=tk.LEFT, padx=5)

btn_excluir = ttk.Button(acoes_frame, text="Excluir Selecionado", command=excluir_registro)
btn_excluir.pack(side=tk.LEFT, padx=5)

btn_geral = ttk.Button(acoes_frame, text="Ver Planilha Geral", command=abrir_planilha_geral)
btn_geral.pack(side=tk.RIGHT, padx=5)

result_frame = ttk.Frame(tab_pesquisa)
result_frame.pack(fill=tk.BOTH, expand=True, pady=5)

result_tree = ttk.Treeview(result_frame, columns=all_columns, show='headings')

for col in all_columns:
    result_tree.heading(col, text=col)
    # Define larguras de coluna mais apropriadas, mantendo o alinhamento central
    if col in ['Título', 'Assuntos', 'Observação']:
        result_tree.column(col, width=250, anchor='center')
    elif col in ['Autor', 'Local', 'Editora']:
        result_tree.column(col, width=150, anchor='center')
    else:
        result_tree.column(col, width=100, anchor='center')

vsb = ttk.Scrollbar(result_frame, orient="vertical", command=result_tree.yview)
hsb = ttk.Scrollbar(result_frame, orient="horizontal", command=result_tree.xview)
hsb.pack(side='bottom', fill='x')
result_tree.configure(yscrollcommand=vsb.set, xscrollcommand=hsb.set)

result_tree.pack(fill=tk.BOTH, expand=True)

# --- INICIALIZAÇÃO ---
inicializar_dados() # Carrega os dados na memória ao iniciar

# Inicia o loop da aplicação
app.mainloop()