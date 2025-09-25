import tkinter as tk
from tkinter import ttk
import xlwings as xw

# Mapeamento dos campos técnicos por grupo e respetivas colunas no Excel
mapeamento_tecnico = {
    "B": {
        "campos": [
            "Vcb",
            "Vce",
            "Veb",
            "Ic",
            "Pwr",
            "fT",
            "Vf",
            "HfeMin",
            "HfeMedTyp",
            "HfeMax",
            "BJTpin1",
            "BJTpin2",
            "BJTpin3",
        ],
        "colunas": ["P", "Q", "R", "S", "T", "U", "V", "W", "X", "Y", "Z", "AA", "AB"],
    },
    "D": {"campos": ["Vrm", "If", "Vf"], "colunas": ["AG", "AH", "AI"]},
    "F": {"campos": ["Vds", "Vgs", "Id", "Rds"], "colunas": ["AC", "AD", "AE", "AF"]},
}

# Mapeamento dos campos principais e respetivas colunas no Excel
campos_principais = [
    "Grupo",
    "Stock",
    "Inv",
    "ID_marcado",
    "ID_oficial",
    "Tipo",
    "SMD",
    "Material",
    "Package",
    "Aplicação",
    "Descrição",
    "Alternativos",
    "Datasheet",
    "Obs",
]
colunas_principais = [
    "B",
    "C",
    "D",
    "E",
    "F",
    "G",
    "H",
    "I",
    "J",
    "K",
    "L",
    "M",
    "N",
    "O",
]

# Variáveis globais para controlar o estado da aplicação
linha_atual = None
modo_edicao = False


def carregar_excel():
    """Abre a ligação com o ficheiro Excel."""
    try:
        app = xw.App(visible=False)
        wb = app.books.open("SC_Py.xlsm")
        return wb
    except Exception as e:
        print(f"Erro ao abrir Excel: {e}")
        return None


def extrair_lista(wb, folha_nome):
    """Extrai uma lista de valores de uma coluna na folha de cálculo."""
    try:
        sht = wb.sheets[folha_nome]
        col = sht.range("A1").expand("down").value
        return [item for item in col if item]
    except Exception as e:
        print(f"Erro ao extrair lista: {e}")
        return []


def normalizar(valor):
    """Normaliza os valores para comparação."""
    if valor is None:
        return ""
    # ... (código da função inalterado)
    if isinstance(valor, str):
        valor = valor.strip()
        try:
            valor_float = float(valor)
            if valor_float.is_integer():
                return str(int(valor_float))
            return str(valor_float)
        except (ValueError, TypeError):
            return valor
    if isinstance(valor, float) and valor.is_integer():
        return str(int(valor))
    return str(valor).strip()


def pesquisar_registo(
    termo, wb, entradas, frame_tecnico, widgets_tecnicos, label_rodape
):
    """Pesquisa por um termo nas colunas de ID e mostra os resultados."""
    if not termo:
        atualizar_rodape(label_rodape, "Introduza um ID de pesquisa.", "orange")
        return
    # ... (resto do código da função inalterado, apenas adicionamos a passagem do label_rodape)
    sht = wb.sheets["SC"]
    ultima_linha = sht.range("A" + str(sht.cells.last_cell.row)).end("up").row
    col_e = sht.range(f"E4:E{ultima_linha}").value
    col_f = sht.range(f"F4:F{ultima_linha}").value

    if not isinstance(col_e, list):
        col_e = [col_e]
    if not isinstance(col_f, list):
        col_f = [col_f]

    termo_proc = normalizar(termo).lower()
    resultados = []
    for idx, (val_e, val_f) in enumerate(zip(col_e, col_f), start=4):
        id_marcado = normalizar(val_e).lower()
        id_oficial = normalizar(val_f).lower()
        if termo_proc in id_marcado or termo_proc in id_oficial:
            dados = [sht.range(f"{col}{idx}").value for col in colunas_principais]
            resultados.append((idx, dados))

    if resultados:
        mostrar_resultados(
            resultados, wb, entradas, frame_tecnico, widgets_tecnicos, label_rodape
        )
        atualizar_rodape(
            label_rodape, f"{len(resultados)} resultado(s) encontrado(s).", "black"
        )
    else:
        atualizar_rodape(label_rodape, "Nenhum registo encontrado.", "orange")


def bloquear_campos(entradas, widgets_tecnicos):
    """Bloqueia todos os campos de entrada."""
    global modo_edicao
    modo_edicao = False
    for widget in entradas.values():
        try:
            widget.config(state="disabled")
        except tk.TclError:
            pass
    for grupo_widgets in widgets_tecnicos.values():
        for _, ent in grupo_widgets:
            ent.config(state="disabled")


def ativar_campos(entradas, widgets_tecnicos):
    """Ativa os campos principais e os técnicos correspondentes ao grupo."""
    global modo_edicao
    modo_edicao = True
    for widget in entradas.values():
        widget.config(state="normal")

    grupo = entradas["Grupo"].get()
    if grupo and grupo in widgets_tecnicos:
        for _, ent in widgets_tecnicos[grupo]:
            ent.config(state="normal")


def atualizar_rodape(label_rodape, texto, cor="black"):
    """Atualiza o texto e a cor da label de estado no rodapé."""
    label_rodape.config(text=texto, fg=cor)


def acao_criar(entradas, frame_tecnico, widgets_tecnicos, label_rodape):
    """Prepara a interface para a criação de um novo registo."""
    global linha_atual, modo_edicao
    linha_atual = None
    modo_edicao = True

    for campo, widget in entradas.items():
        widget.config(state="normal")
        widget.delete(0, tk.END)

    frame_tecnico.pack_forget()
    for grupo_widgets in widgets_tecnicos.values():
        for _, ent in grupo_widgets:
            ent.config(state="normal")
            ent.delete(0, tk.END)

    atualizar_rodape(
        label_rodape, "Modo de Criação: Preencha os campos e clique em Guardar.", "blue"
    )
    entradas["Grupo"].focus_set()


### Validação de preenchimento de campos obrigatórios

def guardar_registo(wb, entradas, widgets_tecnicos, label_rodape):
    """Guarda as alterações de um registo (novo ou existente) no ficheiro Excel."""
    global linha_atual

    if not entradas["Grupo"].get():
        atualizar_rodape(label_rodape, "ERRO: O campo 'Grupo' é obrigatório!", "red")
        return
    if not entradas["Stock"].get():
        atualizar_rodape(label_rodape, "ERRO: O campo 'Stock' é obrigatório!", "red")
        return
    if not entradas["ID_marcado"].get():
        atualizar_rodape(label_rodape, "ERRO: O campo 'ID_marcado' é obrigatório!", "red")
        return
    if not entradas["ID_oficial"].get():
        atualizar_rodape(label_rodape, "ERRO: O campo 'ID_oficial' é obrigatório!", "red")
        return
    if not entradas["Tipo"].get():
        atualizar_rodape(label_rodape, "ERRO: O campo 'Tipo' é obrigatório!", "red")
        return
    if not entradas["Package"].get():
        atualizar_rodape(label_rodape, "ERRO: O campo 'Package' é obrigatório!", "red")
        return
    try:
        sht = wb.sheets["SC"]

        if linha_atual is None:
            ultima_linha_usada = (
                sht.range("B" + str(sht.cells.last_cell.row)).end("up").row
            )
            linha_para_escrever = ultima_linha_usada + 1
            mensagem_sucesso = (
                f"Novo registo guardado com sucesso na linha {linha_para_escrever}."
            )
        else:
            linha_para_escrever = linha_atual
            mensagem_sucesso = (
                f"Registo da linha {linha_para_escrever} guardado com sucesso."
            )

        for campo, col in zip(campos_principais, colunas_principais):
            sht.range(f"{col}{linha_para_escrever}").value = entradas[campo].get()

        grupo = entradas["Grupo"].get().strip()
        if grupo in mapeamento_tecnico:
            campos_do_grupo = widgets_tecnicos[grupo]
            colunas_do_grupo = mapeamento_tecnico[grupo]["colunas"]
            for i, col in enumerate(colunas_do_grupo):
                entry_widget = campos_do_grupo[i][1]
                valor = entry_widget.get()
                try:
                    valor_final = float(valor) if valor else None
                except (ValueError, TypeError):
                    valor_final = valor
                sht.range(f"{col}{linha_para_escrever}").value = valor_final

        wb.save()
        print(mensagem_sucesso)

        bloquear_campos(entradas, widgets_tecnicos)
        linha_atual = linha_para_escrever
        atualizar_rodape(label_rodape, mensagem_sucesso, "green")

    except Exception as e:
        print(f"ERRO AO GUARDAR: {e}")
        atualizar_rodape(label_rodape, f"ERRO AO GUARDAR: {e}", "red")


### Atualização dos campos técnicos com base no grupo selecionado

def atualizar_campos_tecnicos(grupo, wb, frame_tecnico, widgets_tecnicos, linha=None):
    """Atualiza a visibilidade e os valores dos campos técnicos com base no grupo."""
    for grupo_widgets in widgets_tecnicos.values():
        for lbl, ent in grupo_widgets:
            lbl.grid_forget()
            ent.grid_forget()

    if grupo in mapeamento_tecnico:
        frame_tecnico.pack(side="right", fill="y", padx=10, pady=10)
        sht = wb.sheets["SC"] if wb and linha else None

        for i, col in enumerate(mapeamento_tecnico[grupo]["colunas"]):
            lbl, ent = widgets_tecnicos[grupo][i]
            lbl.grid(row=i, column=0, sticky="w", pady=2)
            ent.grid(row=i, column=1, pady=2)

            valor = sht.range(f"{col}{linha}").value if sht and linha else ""
            ent.config(state="normal")
            ent.delete(0, tk.END)
            ent.insert(0, str(valor) if valor is not None else "")
            if not modo_edicao:
                ent.config(state="disabled")
    else:
        frame_tecnico.pack_forget()


def preencher_campos(
    linha, wb, entradas, frame_tecnico, widgets_tecnicos, label_rodape
):
    """Preenche todos os campos da interface com os dados da linha selecionada."""
    global linha_atual, modo_edicao
    modo_edicao = False
    linha_atual = linha
    sht = wb.sheets["SC"]

    for campo, col in zip(campos_principais, colunas_principais):
        valor = sht.range(f"{col}{linha}").value
        widget = entradas[campo]
        widget.config(state="normal")
        widget.delete(0, tk.END)
        widget.insert(0, str(valor) if valor is not None else "")
        widget.config(state="disabled")

    grupo = entradas["Grupo"].get()
    atualizar_campos_tecnicos(grupo, wb, frame_tecnico, widgets_tecnicos, linha)
    atualizar_rodape(
        label_rodape,
        f"A visualizar registo da linha {linha_atual}. Clique em Editar para alterar.",
    )


def mostrar_resultados(
    lista_resultados, wb, entradas, frame_tecnico, widgets_tecnicos, label_rodape
):
    """Mostra os resultados da pesquisa numa nova janela com uma tabela."""
    janela = tk.Toplevel()
    janela.title("Resultados da Pesquisa")
    tree = ttk.Treeview(
        janela, columns=["Stock", "ID_marcado", "ID_oficial", "Tipo"], show="headings"
    )
    for col in ["Stock", "ID_marcado", "ID_oficial", "Tipo"]:
        tree.heading(col, text=col)
        tree.column(col, width=150)

    for linha, dados in lista_resultados:
        valores_a_inserir = [
            dados[campos_principais.index(c)]
            for c in ["Stock", "ID_marcado", "ID_oficial", "Tipo"]
        ]
        tree.insert("", "end", values=valores_a_inserir, tags=(f"linha:{linha}",))

    tree.pack(fill="both", expand=True)

    def ao_selecionar(event):
        selected_items = tree.selection()
        if selected_items:
            item = selected_items[0]
            linha_tag = tree.item(item, "tags")[0]
            linha = int(linha_tag.split(":")[1])
            preencher_campos(
                linha, wb, entradas, frame_tecnico, widgets_tecnicos, label_rodape
            )

    def ao_duplo_clicar(event):
        item = tree.identify_row(event.y)
        if item:
            linha_tag = tree.item(item, "tags")[0]
            linha = int(linha_tag.split(":")[1])
            preencher_campos(
                linha, wb, entradas, frame_tecnico, widgets_tecnicos, label_rodape
            )
            janela.destroy()

    tree.bind("<<TreeviewSelect>>", ao_selecionar)
    tree.bind("<Double-1>", ao_duplo_clicar)


def construir_interface_consulta(root, wb):
    """Constrói todos os elementos da interface gráfica principal."""
    frame_estado = tk.Frame(root)
    frame_estado.pack(fill="x", pady=5)
    tk.Label(
        frame_estado,
        text=":: Ligado ao Excel ::",
        fg="green",
        font=("Arial", 10, "bold"), bg=COR_FUNDO, 
    ).pack(side="right")
    frame_conteudo = tk.Frame(root)
    frame_conteudo.pack(fill="both", expand=True, padx=10)
    frame_campos = tk.Frame(frame_conteudo)
    frame_campos.pack(side="left", fill="y", padx=10, pady=10)
    entradas = {}
    valores_grupo = extrair_lista(wb, "Grupo")
    valores_tipo = extrair_lista(wb, "Tipo")
    valores_package = extrair_lista(wb, "Package")
    valores_aplicacao = extrair_lista(wb, "Aplicação")

    # Define todas as larguras personalizadas num único dicionário.
    custom_widths = {
        "Stock": 10,
        "Inv": 1,
        "SMD": 1,
        "Grupo": 1,
        "Tipo": 37,
        "Package": 37,
        "Aplicação": 37,
    }
    default_width = 40  # Largura para todos os outros campos

    for i, campo in enumerate(campos_principais):
        tk.Label(frame_campos, text=campo).grid(row=i, column=0, sticky="w", pady=2)

        # Obtém a largura a partir do dicionário; se não existir, usa a default.
        width = custom_widths.get(campo, default_width)

        if campo in ["Grupo", "Tipo", "Package", "Aplicação"]:
            valores = {
                "Grupo": valores_grupo,
                "Tipo": valores_tipo,
                "Package": valores_package,
                "Aplicação": valores_aplicacao,
            }[campo]
            entradas[campo] = ttk.Combobox(
                frame_campos, values=valores, width=width, state="disabled"
            )
        else:
            entradas[campo] = tk.Entry(
                frame_campos,
                width=width,
                state="disabled",
                disabledbackground="#d9d9d9",
            )
        entradas[campo].grid(row=i, column=1, pady=2, sticky="w", ipadx=5, ipady=3)

        info_label = tk.Label(
            frame_campos,
            text="Grupo, Stock, ID marcado, ID oficial, Tipo e Package são campos obrigatórios.",
            font=("Arial", 9, "italic"),
            fg="gray",
        )
        info_label.grid(
            row=len(campos_principais), column=0, columnspan=2, sticky="w", pady=(10, 0)
        )

    # ... (o resto da função continua exatamente igual)
    frame_tecnico = tk.LabelFrame(frame_conteudo, text="Campos Técnicos")
    widgets_tecnicos = {}
    for grupo, dados in mapeamento_tecnico.items():
        widgets_tecnicos[grupo] = []
        for campo_tecnico in dados["campos"]:
            lbl = tk.Label(frame_tecnico, text=campo_tecnico)
            ent = tk.Entry(
                frame_tecnico, width=25, state="disabled", disabledbackground="#d9d9d9"
            )
            widgets_tecnicos[grupo].append((lbl, ent))

    frame_rodape = tk.Frame(root, relief="sunken", bd=1)
    frame_rodape.pack(side="bottom", fill="x")
    label_rodape = tk.Label(
        frame_rodape,
        text="Bem-vindo! Pesquise por um registo ou crie um novo.",
        anchor="w",
        font=("Arial", 9),
    )
    label_rodape.pack(fill="x", padx=5)

    entradas["Grupo"].bind(
        "<<ComboboxSelected>>",
        lambda e: atualizar_campos_tecnicos(
            entradas["Grupo"].get(), wb, frame_tecnico, widgets_tecnicos, linha_atual
        ),
    )

    frame_acoes = tk.Frame(root, bg="#e0e0e0", pady=10)
    frame_acoes.pack(fill="x", padx=10)

    def acao_editar():
        if not linha_atual:
            atualizar_rodape(
                label_rodape, "Nenhum registo selecionado para editar.", "orange"
            )
            return
        ativar_campos(entradas, widgets_tecnicos)
        atualizar_rodape(
            label_rodape,
            f"Modo de Edição: A alterar registo da linha {linha_atual}.",
            "blue",
        )

    for texto, comando in [
        ("Editar", acao_editar),
        (
            "Criar",
            lambda: acao_criar(entradas, frame_tecnico, widgets_tecnicos, label_rodape),
        ),
        (
            "Guardar",
            lambda: guardar_registo(wb, entradas, widgets_tecnicos, label_rodape),
        ),
    ]:
        tk.Button(frame_acoes, text=texto, command=comando, width=12).pack(
            side="left", padx=5
        )

    frame_pesq = tk.LabelFrame(root, text="Pesquisa")
    frame_pesq.pack(fill="x", padx=10, pady=5)
    tk.Label(
        frame_pesq, text="Pesquisar por ID Marcado ou ID Oficial:", width=30, anchor="w"
    ).grid(row=0, column=0, padx=10, pady=4)
    entry_termo = tk.Entry(frame_pesq, width=30)
    entry_termo.grid(row=0, column=1, padx=10, pady=4)
    entry_termo.bind(
        "<Return>",
        lambda event: pesquisar_registo(
            entry_termo.get(),
            wb,
            entradas,
            frame_tecnico,
            widgets_tecnicos,
            label_rodape,
        ),
    )
    tk.Button(
        frame_pesq,
        text="Pesquisar",
        command=lambda: pesquisar_registo(
            entry_termo.get(),
            wb,
            entradas,
            frame_tecnico,
            widgets_tecnicos,
            label_rodape,
        ),
    ).grid(row=0, column=2, padx=10, pady=4)


if __name__ == "__main__":
    root = tk.Tk()
    root.title("Consulta de Registos SC.Py")
    root.geometry("1000x700")

    wb = carregar_excel()

    if wb:
        construir_interface_consulta(root, wb)

        def fechar_app():
            try:
                app = wb.app
                wb.close()
                if app.books.count == 0:
                    app.quit()
            except Exception as e:
                print(f"Erro ao fechar Excel: {e}")
            root.destroy()

        root.protocol("WM_DELETE_WINDOW", fechar_app)
    else:
        tk.Label(
            root,
            text="Não foi possível carregar o ficheiro Excel. A aplicação será fechada.",
            fg="red",
        ).pack(pady=20)
        root.after(3000, root.destroy)

    root.mainloop()
