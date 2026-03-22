import tkinter as tk
from tkinter import messagebox, filedialog
import pandas as pd
from datetime import datetime, timedelta
from openpyxl import Workbook
from openpyxl.styles import PatternFill, Font

file_path = None  

def selecionarArquivo():
    global file_path
    file_path = filedialog.askopenfilename(
        title="Selecione o arquivo Excel com os dados dos recrutas",
        filetypes=[("Arquivos Excel", "*.xlsx")]
    )
    if file_path:
        label_arquivo.config(text=f"Arquivo selecionado: {file_path.split('/')[-1]}")
    else:
        label_arquivo.config(text="Nenhum arquivo selecionado")

def gerarEscala(ano, mes):
    if not file_path:
        messagebox.showerror("Erro", "Por favor, selecione um arquivo Excel primeiro!")
        return

    try:
        baseRecrutas = pd.read_excel(file_path)
    except Exception as e:
        messagebox.showerror("Erro", f"Erro ao carregar o arquivo: {str(e)}")
        return

    QTD_recrutas_POR_DIA = 3
    TIPO_ESCALA = 'Escala Preta'

    nomeRecrutas = baseRecrutas["Nome"].tolist()
    baseRecrutas['Escala Preta'] = 30  
    baseRecrutas['Escala Vermelha'] = 30   


    def tipoDia(data):
        if data.weekday() >= 5:  
            return "Vermelha"
        return "Preta"

    def escolherRecruta(recruta, quantidade): 
        
        recrutas_normais = [r for r in recruta if r.get('CFC') != 'SIM']
        ordenar = sorted(recrutas_normais, key=lambda x: x['Escala Vermelha'], reverse=True)
        selecionados = ordenar[:quantidade]
        return selecionados

    def escolherChefeDaGuarda(recrutas):
        
        recrutas_cfc = [r for r in recrutas if r.get('CFC') == 'SIM']
        if not recrutas_cfc:
            return None
        
        chefe = max(recrutas_cfc, key=lambda x: x['Escala Vermelha'])
        return chefe

    def gerarData(ano, mes):
        datas = []
        data = datetime(ano, mes, 1)
        while data.month == mes:
            datas.append(data)
            data += timedelta(days=1)
        return datas

    def atualizarEscala(recrutas, selecionados):
        recrutasSelecionados = [recruta['Nome'] for recruta in selecionados]
        for recruta in recrutas:
            if recruta['Nome'] in recrutasSelecionados:
                recruta['Escala Vermelha'] = 0
            else:
                recruta['Escala Vermelha'] += 1

    datas = gerarData(ano, mes)
    escala = []
    recrutas = baseRecrutas.to_dict('records')

    for data in datas: 
        tipo = tipoDia(data)
        selecionados = escolherRecruta(recrutas, QTD_recrutas_POR_DIA)
        chefe = escolherChefeDaGuarda(recrutas)
        
        escala.append({
            "Data": data.strftime("%d/%m/%Y"),
            "Tipo Dia": tipo,
            "Chefe": chefe['Nome de Guerra'] if chefe else "N/A",
            "Recrutas": [recruta['Nome de Guerra'] for recruta in selecionados]
        })
        
       
        atualizarEscala(recrutas, selecionados)
        
        
        if chefe:
            for recruta in recrutas:
                if recruta['Nome de Guerra'] == chefe['Nome de Guerra']:
                    recruta['Escala Vermelha'] = 0
                elif recruta['Nome de Guerra'] not in [r['Nome de Guerra'] for r in selecionados]:
                    recruta['Escala Vermelha'] += 1

    wb = Workbook()
    ws = wb.active
    ws.title = "Escala de Guarda"

    cabecalho = ['Data', 'Dia da Semana', 'Escala', 'Chefe da Guarda'] + [f'Recruta {i+1}' for i in range(QTD_recrutas_POR_DIA)]
    ws.append(cabecalho)

    diaSemana = ['Segunda-feira', 'Terça-feira', 'Quarta-feira', 'Quinta-feira', 'Sexta-feira', 'Sábado', 'Domingo']

    for item in escala:
        data = item['Data']
        tipo_dia = item['Tipo Dia']
        chefe_nome = item['Chefe']
        recrutas_lista = item['Recrutas']
        dia_semana = diaSemana[datetime.strptime(data, "%d/%m/%Y").weekday()]
        
        linha = [data, dia_semana, tipo_dia, chefe_nome] + recrutas_lista + [''] * (QTD_recrutas_POR_DIA - len(recrutas_lista))
        ws.append(linha)

        if tipo_dia == 'Vermelha':
            for col in range(1, len(linha) + 1):
                cell = ws.cell(row=ws.max_row, column=col)
                cell.fill = PatternFill(start_color="FF0000", end_color="FF0000", fill_type="solid")
                cell.font = Font(color="FFFFFF")
        elif tipo_dia == 'Preta':
            for col in range(1, len(linha) + 1):
                cell = ws.cell(row=ws.max_row, column=col)
                cell.fill = PatternFill(start_color="000000", end_color="000000", fill_type="solid")
                cell.font = Font(color="FFFFFF")

    wb.save(f"escala_guarda_{mes}_{ano}.xlsx")
    messagebox.showinfo("Sucesso", f"Planilha 'escala_guarda_{mes}_{ano}.xlsx' gerada com sucesso!")

def on_gerar():
    try:
        ano = int(anoInserido.get())
        mes = int(mesInserido.get())
        if not (1 <= mes <= 12):
            raise ValueError
        gerarEscala(ano, mes)
    except ValueError:
        messagebox.showerror("Erro", "Por favor, insira valores válidos para Ano e Mês (Mês entre 1 e 12).")


root = tk.Tk()
root.title("Gerador de Escala de Guarda")

tk.Button(root, text="Selecionar Base Dados Recrutas em Excel", command=selecionarArquivo).grid(row=2, column=0, columnspan=2, pady=10)
label_arquivo = tk.Label(root, text="Nenhum arquivo selecionado")
label_arquivo.grid(row=3, column=0, columnspan=2, pady=5)

tk.Label(root, text="Ano:").grid(row=0, column=0, padx=10, pady=10)
anoInserido = tk.Entry(root)
anoInserido.grid(row=0, column=1, padx=10, pady=10)

tk.Label(root, text="Mês:").grid(row=1, column=0, padx=10, pady=10)
mesInserido = tk.Entry(root)
mesInserido.grid(row=1, column=1, padx=10, pady=10)


tk.Button(root, text="Gerar Escala", command=on_gerar).grid(row=4, column=0, columnspan=2, pady=20)

root.mainloop()