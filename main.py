# Passo 1. Importar as bibliotecas necessárias
import tkinter as tk
from tkinter import filedialog, messagebox
from datetime import datetime
from openpyxl import load_workbook

# =================================================================
# Passo 2. Funções de Suporte e Lógica de Procura
# =================================================================

def obter_aba_por_prefixo(planilha, prefixo):
    """Encontra uma aba na planilha que comece com o prefixo fornecido."""
    for nome_aba in planilha.sheetnames:
        if nome_aba.startswith(prefixo):
            return planilha[nome_aba]
    raise ValueError(f"Nenhuma aba começando com '{prefixo}' foi encontrada.")

def encontrar_linha_mesano(aba, mes_ano):
    """Localiza a linha correspondente à data (MM-AA) na coluna 1."""
    coluna_data = 1
    for li in aba.iter_rows(min_col=coluna_data, max_col=coluna_data):
        data = li[0].value
        if data and isinstance(data, datetime):
            data_formatada = data.strftime('%m-%y')
            if data_formatada == mes_ano:
                return li[0].row
    raise ValueError(f"Data {mes_ano} não encontrada na aba {aba.title}.")

def linha_mesano_P8(aba, mes_ano):
    """Lógica específica para encontrar a linha na Pág. 8 (Ano e depois Mês)."""
    mes, ano = mes_ano.split('-')
    ano_completo = 2000 + int(ano)
    
    ano_li = None
    for li in aba.iter_rows(min_col=2, max_col=2):
        valor_celula = li[0].value
        if isinstance(valor_celula, int) and valor_celula == ano_completo:
            ano_li = li[0].row
            break
    
    if not ano_li:
        raise ValueError(f"O ano {ano_completo} não identificado na {aba.title}")
   
    for li in aba.iter_rows(min_col=2, max_col=2, min_row=ano_li + 1):
        valor_celula = li[0].value
        if valor_celula == int(mes):
            return li[0].row
   
    raise ValueError(f"O mês {mes} para o ano {ano_completo} não localizado na {aba.title}")

def alterar_mesano_destino(planilha_destino, mes_ano1, mes_ano2):
    """Atualiza os cabeçalhos de data nos slides de destino."""
    def converter_mesano(mes_ano):
        mes, ano = mes_ano.split('-')
        meses = ["Janeiro","Fevereiro","Março","Abril","Maio","Junho","Julho",
                 "Agosto", "Setembro","Outubro","Novembro","Dezembro"]
        return meses[int(mes)-1], ano
   
    m1, a1 = converter_mesano(mes_ano1)
    m2, a2 = converter_mesano(mes_ano2)
   
    # Slides 6 e 7
    P67 = planilha_destino['Slides 6 e 7']
    for prefixo in ['A', 'K']:
        P67[f'{prefixo}2'] = f"{m1}-{a1}"
        P67[f'{prefixo}3'] = f"{m2}-{a2}"
        P67[f'{prefixo}7'] = f"{m1}-{a1}"
        P67[f'{prefixo}8'] = f"{m2}-{a1}"
   
    # Slide 8, 9, 13
    for nome in ['Slide 8', 'Slide 9', 'Slide 13']:
        aba = planilha_destino[nome]
        aba['A2'], aba['A7'] = f"{m1}-{a1}", f"{m1}-{a1}"
        aba['A3'], aba['A8'] = f"{m2}-{a2}", f"{m2}-{a2}"
   
    # Slide 11
    P11 = planilha_destino['Slide 11']
    P11['A2'], P11['A3'] = f"{m1}-{a1}", f"{m2}-{a2}"
    
    # Nota: O Slide 10 não é alterado aqui para não sobrescrever a cópia da Pág. 4

# =================================================================
# Passo 3. Execução do Processo Principal
# =================================================================

def executar_processo(caminho_inicial, caminho_destino, mes_ano1, mes_ano2):
    # Carregar planilhas (data_only=True para pegar valores de fórmulas)
    planilha_inicial = load_workbook(caminho_inicial, data_only=True)
    planilha_destino = load_workbook(caminho_destino)

    # --- A. PREPARAÇÃO PÁG. 4 (Necessária para Slide 8 e Slide 10) ---
    pag_inicial_P4 = obter_aba_por_prefixo(planilha_inicial, 'Pág. 4')
    l1_P4 = encontrar_linha_mesano(pag_inicial_P4, mes_ano1)
    l2_P4 = encontrar_linha_mesano(pag_inicial_P4, mes_ano2)

    # --- B. PREENCHIMENTO SLIDE 10 (Cópia integral A até M) ---
    pag_destino_S10 = planilha_destino['Slide 10']
    
    for col in range(1, 14): # Colunas 1 a 13 (A até M)
        pag_destino_S10.cell(row=2, column=col, value=pag_inicial_P4.cell(row=l1_P4, column=col).value)
        pag_destino_S10.cell(row=3, column=col, value=pag_inicial_P4.cell(row=l2_P4, column=col).value)

    pag_destino_S10['A6'] = None # Limpeza de células mencionadas
    pag_destino_S10['A7'] = "=A2"
    pag_destino_S10['A8'] = "=A3"
    
    # --- C. PREENCHIMENTO SLIDE 8 ---
    pag_destino_S8 = planilha_destino['Slide 8']
    for col in range(2, 14): # Colunas 2 a 13 (B até M)
        pag_destino_S8.cell(row=2, column=col, value=pag_inicial_P4.cell(row=l1_P4, column=col).value)
        pag_destino_S8.cell(row=3, column=col, value=pag_inicial_P4.cell(row=l2_P4, column=col).value)

    # --- D. PÁG. 2 -> SLIDES 6 e 7 ---
    pag_inicial_P2 = obter_aba_por_prefixo(planilha_inicial, 'Pág. 2')
    pag_destino_S67 = planilha_destino['Slides 6 e 7']
    l1_P2 = encontrar_linha_mesano(pag_inicial_P2, mes_ano1)
    l2_P2 = encontrar_linha_mesano(pag_inicial_P2, mes_ano2)

    for i, linha_origem in enumerate([l1_P2, l2_P2], start=2):
        pag_destino_S67[f'B{i}'] = pag_inicial_P2[f'B{linha_origem}'].value
        pag_destino_S67[f'C{i}'] = pag_inicial_P2[f'C{linha_origem}'].value
        pag_destino_S67[f'L{i}'] = pag_inicial_P2[f'F{linha_origem}'].value
        pag_destino_S67[f'M{i}'] = pag_inicial_P2[f'G{linha_origem}'].value

    # --- E. PÁG. 3 -> SLIDE 9 ---
    pag_inicial_P3 = obter_aba_por_prefixo(planilha_inicial, 'Pág. 3')
    pag_destino_S9 = planilha_destino['Slide 9']
    l1_P3 = encontrar_linha_mesano(pag_inicial_P3, mes_ano1)
    l2_P3 = encontrar_linha_mesano(pag_inicial_P3, mes_ano2)

    for col in range(2, 14):
        pag_destino_S9.cell(row=2, column=col, value=pag_inicial_P3.cell(row=l1_P3, column=col).value)
        pag_destino_S9.cell(row=3, column=col, value=pag_inicial_P3.cell(row=l2_P3, column=col).value)

    # --- F. PÁG. 13 -> SLIDE 13 ---
    pag_inicial_P13 = obter_aba_por_prefixo(planilha_inicial, 'Pág. 13')
    pag_destino_S13 = planilha_destino['Slide 13']
    l1_P13 = encontrar_linha_mesano(pag_inicial_P13, mes_ano1)
    l2_P13 = encontrar_linha_mesano(pag_inicial_P13, mes_ano2)

    for col in range(2, 16):
        pag_destino_S13.cell(row=2, column=col, value=pag_inicial_P13.cell(row=l1_P13, column=col).value)
        pag_destino_S13.cell(row=3, column=col, value=pag_inicial_P13.cell(row=l2_P13, column=col).value)

    # --- G. PÁG. 8 -> SLIDE 11 ---
    pag_inicial_P8 = obter_aba_por_prefixo(planilha_inicial, 'Pág. 8')
    pag_destino_S11 = planilha_destino['Slide 11']
    L1_P8 = linha_mesano_P8(pag_inicial_P8, mes_ano1)
    L2_P8 = linha_mesano_P8(pag_inicial_P8, mes_ano2)

    for i, linha_origem in enumerate([L1_P8, L2_P8], start=2):
        for j in range(13): # 13 colunas
            valor = pag_inicial_P8.cell(row=linha_origem, column=j+3).value
            col_letra = chr(66 + j) # Inicia em B
            pag_destino_S11[f"{col_letra}{i}"].value = valor
            
    pag_destino_S11['A6'] = "=A2" # Limpeza de células mencionadas
    pag_destino_S11['A7'] = "=A3"

    # Finalização: Atualizar nomes de meses e salvar
    alterar_mesano_destino(planilha_destino, mes_ano1, mes_ano2)
    planilha_destino.save(caminho_destino)

# =================================================================
# Passo 4. Interface Gráfica
# =================================================================

def escolher_arquivos():
    caminho_inicial = filedialog.askopenfilename(title="Escolha a planilha do boletim", filetypes=[("Excel files", "*.xlsx")])
    caminho_destino = filedialog.askopenfilename(title="Escolha a planilha modelo", filetypes=[("Excel files", "*.xlsx")])
    return caminho_inicial, caminho_destino

def confirmar_dados():
    m1 = entrada_mes_ano1.get()
    m2 = entrada_mes_ano2.get()
    c_ini, c_dest = escolher_arquivos()
    if c_ini and c_dest:
        try:
            executar_processo(c_ini, c_dest, m1, m2)
            messagebox.showinfo("Sucesso", "Processo concluído! Dados copiados e colados.")
        except Exception as e:
            messagebox.showerror("Erro", f"Erro detalhado: {str(e)}")
    else:
        messagebox.showwarning("Aviso", "Por favor, selecione ambos os ficheiros.")

# Janela Principal
janela = tk.Tk()
janela.title("MZ - Automação Boletim de Fundos")
janela.geometry("350x250")

tk.Label(janela, text="Mês-Ano 1 (ex: 06-23):").pack(pady=5)
entrada_mes_ano1 = tk.Entry(janela)
entrada_mes_ano1.pack()

tk.Label(janela, text="Mês-Ano 2 (ex: 06-24):").pack(pady=5)
entrada_mes_ano2 = tk.Entry(janela)
entrada_mes_ano2.pack()

tk.Button(janela, text="Confirmar e Processar", command=confirmar_dados, bg="#2ecc71", fg="white", font=("Arial", 10, "bold")).pack(pady=20)

janela.mainloop()