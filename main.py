# ----------------- Importações ------------------ #
import tkinter as tk
from tkinter import ttk
from openpyxl import load_workbook, Workbook
from openpyxl.utils import get_column_letter
from datetime import date, datetime, timedelta
import matplotlib.pyplot as plt
from matplotlib.backends.backend_tkagg import FigureCanvasTkAgg
import calendar

global canvas

# ----------------- Funções ------------------ #
    # -------- Salvar valores --------- #
def salvar_valor(): 
    valor_dia = float(entry_valor.get())
    valores.append(valor_dia)
    total_valores = sum(valores)
    entry_valor.delete(0,tk.END)
     
    label_status.config(text='Valor salvo com sucesso!', foreground='green')
    label_total.config(text=f'Total economizado: R$ {total_valores:.2f}')

    # -------- Adicionar valores -------- # 
    linha = len(valores) + 1 
    coluna_data = get_column_letter(1) 
    coluna_valor = get_column_letter(2)
    sheet.cell(row=linha, column=1, value=date.today().strftime('%d-%m-%y'))
    sheet.cell(row=linha, column=2, value=valor_dia)

    # ------- Limpando o grafico ------- # 
    canvas.get_tk_widget()

    # -------- Plotando o grafico -------- # 
def plotar_grafico(): 
    global canvas 

        # ---- Obtendo as datas e valores ---- # 
    datas =[cell.value.date() 
            if isinstance(cell.value, datetime) 
            else datetime.strptime(cell.value, "%d-%m-%y").date() 
            for cell in sheet['A'][1:]]
    valores = [cell.value for cell in sheet['B'][1:]]

        # ---- Agrupa valores por mes ---- # 
    dados_mensais = {}
    for data, valor in zip(datas, valores): 
        mes_ano = data.strftime("%m-%Y") 
        if mes_ano in dados_mensais: 
            dados_mensais[mes_ano].append(valor)
        else:  
            dados_mensais[mes_ano] = [valor]
# ----------------- Programa Principal ------------------ #

    # -------- Criando um maplot com tamanho ajustado -------- # 
    fig = plt.figure(figsize=(12,6), dpi=80)
    
    # -------- Criando subsplot para os graficos de barras e pie cut (pizza) -------- # 
    ax_barras = fig.add_subplot(121)
    ax_pie = fig.add_subplot(122)

    # ---- Plotando o grafico de barras por mes ---- # 
    barras = ax_barras.bar(range(len(dados_mensais)), [sum(valores) for valores in dados_mensais.values()])

    # -------- Adicionando os valores das barras -------- # 
    for i, barra in enumerate(barras):
        altura = barra.get_height()
        ax_barras.text(barra.get_x() + barra.get_width() / 2, altura, f'R${altura:.2f}', ha='center', va='bottom')
    # ---- Formando os eixo x para a exibição dos nomes em portugues ---- #

    nomes_meses = []
    
    for mes_ano in dados_mensais.keys():
        mes, ano = mes_ano.split('-')
        nome_mes = calendar.month_name[int(mes)]
        nomes_meses.append(f'{nome_mes}-{ano}')

    # ---- Configs do eixo x para o grafico de barras ---- # 
    ax_barras.set_xticks(range(len(dados_mensais)))
    ax_barras.set_xticklabels(nomes_meses, ha='right')

    # ---- Removendo as bordas do grafico ---- # 
    ax_barras.spines['top'].set_visible(False)   
    ax_barras.spines['right'].set_visible(False)   
    ax_barras.spines['bottom'].set_visible(False)   
    ax_barras.spines['left'].set_visible(False)        

    # ---- Configs do titulo e dos nomes dos eixos para o grafico de barras ---- # 
    ax_barras.set_title('Economia por Mês')

    # ---- Distancia entre o titulo e as barras ---- # 
    ax_barras.title.set_position([.5,8.05])
    ax_barras.set_xlabel('Mês')
    ax_barras.set_ylabel('Valor Economizado')

    # ---- Contagem de semanas ---- #
    data_inicial = min(datas)
    data_final = max(datas)
     
    dif = (data_final - data_inicial).days
    semanas = dif//7

    # ---- Plotando o grafico de pizza ---- # 
    labels = [f'{i+1} Semana' for i in range(semanas)]
    valores_semana = []
    for i in range(semanas): 
        inicio_semana = inicio_semana + timedelta(days=i * 7)
        fim_semana = inicio_semana + timedelta(days=6)
        valores_semana.append(sum([valor for data, valor in zip(datas, valores) if inicio_semana <= data <= fim_semana]))

    ax_pie.pie(valores_semana, labels=None, startangle=90, labeldistance=0.7)
    ax_pie.axis('equal')
    # ---- Criando as labels com o valor em reais ---- # 
    labels_valores = [f'{labels}\nR${valor:.2f}' for label, valor in zip(labels, valores_semana)]
    # ---- Ativação da legenda do grafico de pizza ---- # 
    ax_pie.legend(labels=labels_valores, loc='center left',bbox_to_anchor=(0.75,0.5), ncol=1)
    # ---- Config do titulo ----- # 
    ax_pie.set_title('Economia da Semana')
    # ------- Exibindo o grafivo de pizza no Tkinter ----- # 
    canvas = FigureCanvasTkAgg(fig, master=janela) 
    canvas.draw() 
    canvas.get_tk_widget().pack(side=tk.TOP, fill=tk.BOTH, expand=True)

    # -------- Exibindo o grafico no Tkinter -------- # 
    canvas = FigureCanvasTkAgg(fig, master=janela) 
    canvas.draw() 
    canvas.get_tk_widget().pack(side=tk.TOP, fill=tk.BOTH, expand=True)


    # -------- Interface -------- #
janela = tk.Tk() 
janela.title('App de Poupança Pesosoal')
janela.geometry('700x500')
janela.config(bg='#252525')

style = ttk.Style() 
style.theme_use('clam')
style.configure('TLabel', background='#252525', foreground='#FFFFFF', font=('Arial', 12))
style.configure('TEntry', fieldbackground='FFFFFF', font=('Arial', 12))
style.configure('TButton', background='#252525', foreground='#FFFFFF', font=('Arial', 12))


label_instrucao = ttk.Label(janela, text='Insira o valor diário')
label_status = ttk.Label(janela, text='---------', foreground='red')
label_total = ttk.Label(janela, text='1000', font=('Arial', 14, 'bold'))
entry_valor = ttk.Entry(janela)

button_salvar = ttk.Button(janela, text='Salvar', command=salvar_valor)
# ----------------- Posicionamento os Elementos ------------------ #
label_instrucao.pack(pady=5)
entry_valor.pack(pady=5)
button_salvar.pack(pady=10)
label_status.pack() 
label_total.pack(pady=10)
# ----------------- Carregamento de uma planilha existente ou criação de uma nova ------------------ #
try: 
    workbook = load_workbook('valores_diarios.xlsx')
except FileNotFoundError:  
    workbook = Workbook() 
# ----------------- Selecionando a primeira panilha ------------------ #
sheet = workbook.active
# ----------------- Verificação de valores já salvos na planilha  ------------------ #
if sheet.max_row == 0: 
    sheet.cell(row=1, column=1, value='Data')
    sheet.cell(row=1, column=2, value='Valor diario')
# ----------------- Obtendo a lista de valores ja salvos ------------------ #
valores = [cell.value for cell in sheet['B'][1:]]
# ----------------- Exibe o total economizado ------------------ #
label_total.config(text=f'Total economizado: R${sum(valores):.2f}')
# ---------------- Plotando o grafico inicial ------------------ # 
plotar_grafico()

janela.mainloop()

# ----------------- Salvar a planilha com valores atualizados ------------------ #
workbook.save('valores_diarios.xlsx')