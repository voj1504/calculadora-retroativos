import pandas as pd
from datetime import datetime
import tkinter as tk
from tkinter import filedialog, messagebox
import os
import sys

# ==============================================================================
# LÓGICA DE NEGÓCIO (O CÉREBRO DO PROGRAMA)
# ==============================================================================
INICIO_CONGELAMENTO = pd.to_datetime('2020-05-28')
FIM_CONGELAMENTO = pd.to_datetime('2021-12-31')
LIMITE_CALCULO = pd.to_datetime('2025-12-31')

def calcular_retroativo_completo(linha_servidor):
    # DADOS CADASTRAIS
    nome = linha_servidor['Nome']
    matricula = linha_servidor['Matrícula']
    contrato = linha_servidor['Contrato']
    admissao = pd.to_datetime(linha_servidor['Data_Admissao'])
    
    # Tratamento da Data de Demissão
    demissao = pd.to_datetime('2099-12-31')
    if 'Data_Demissao' in linha_servidor and pd.notnull(linha_servidor['Data_Demissao']):
        demissao = pd.to_datetime(linha_servidor['Data_Demissao'])

    # Calcular Dias de Atraso
    inicio_efetivo = max(admissao, INICIO_CONGELAMENTO)
    fim_efetivo = min(pd.to_datetime('today'), FIM_CONGELAMENTO)
    
    dias_atraso = 0
    if inicio_efetivo < fim_efetivo:
        dias_atraso = (fim_efetivo - inicio_efetivo).days
    
    # Prepara leitura de Salários/Férias
    mapa_salarios = {}
    mapa_ferias = {}
    for ano in range(2020, 2027):
        col_sal = f'Salario_{ano}'
        col_fer = f'Mes_Ferias_{ano}'
        mapa_salarios[ano] = float(linha_servidor[col_sal]) if col_sal in linha_servidor else 0.0
        mapa_ferias[ano] = int(linha_servidor[col_fer]) if col_fer in linha_servidor else 0

    detalhes = []
    total_devido = 0.0

    # Eventos (Triênios e Quinquênios)
    eventos = []
    for i in range(1, 12): eventos.append((i * 3, f"{i}º Triênio"))
    for i in range(1, 8): eventos.append((i * 5, f"{i}º Quinquênio"))
    eventos.sort(key=lambda x: x[0])

    for anos_necessarios, nome_evento in eventos:
        data_virtual = admissao + pd.DateOffset(years=anos_necessarios)
        data_real = data_virtual + pd.DateOffset(days=dias_atraso)
        
        mes_virtual_inicio = data_virtual.replace(day=1)
        mes_real_fim = data_real.replace(day=1)
        
        if mes_virtual_inicio > LIMITE_CALCULO or mes_virtual_inicio > demissao:
            continue
            
        data_ponteiro = mes_virtual_inicio
        
        while data_ponteiro <= LIMITE_CALCULO:
            if data_ponteiro > demissao: break

            if data_ponteiro < mes_real_fim:
                ano_atual = data_ponteiro.year
                mes_atual = data_ponteiro.month
                salario_base = mapa_salarios.get(ano_atual, 0.0)
                mes_ferias_servidor = mapa_ferias.get(ano_atual, 0)
                
                if salario_base > 0:
                    valor_evento = salario_base * 0.05
                    
                    # Mensal
                    detalhes.append({
                        'Nome': nome, 'Matrícula': matricula, 'Contrato': contrato,
                        'Competência': data_ponteiro.strftime('%m/%Y'),
                        'Evento': nome_evento, 'Tipo': 'Mensal',
                        'Base Cálculo': salario_base, 'Valor a Pagar': valor_evento
                    })
                    total_devido += valor_evento
                    
                    # Férias
                    if mes_atual == mes_ferias_servidor:
                        adic_ferias = valor_evento / 3
                        detalhes.append({
                            'Nome': nome, 'Matrícula': matricula, 'Contrato': contrato,
                            'Competência': data_ponteiro.strftime('%m/%Y'),
                            'Evento': nome_evento, 'Tipo': '1/3 Férias',
                            'Base Cálculo': salario_base, 'Valor a Pagar': adic_ferias
                        })
                        total_devido += adic_ferias
                        
                    # 13º
                    if mes_atual == 12:
                        detalhes.append({
                            'Nome': nome, 'Matrícula': matricula, 'Contrato': contrato,
                            'Competência': data_ponteiro.strftime('%m/%Y'),
                            'Evento': nome_evento, 'Tipo': '13º Salário',
                            'Base Cálculo': salario_base, 'Valor a Pagar': valor_evento
                        })
                        total_devido += valor_evento
            else:
                break
            data_ponteiro = data_ponteiro + pd.DateOffset(months=1)

    return detalhes, total_devido, dias_atraso

# ==============================================================================
# INTERFACE GRÁFICA (GUI)
# ==============================================================================

def processar_arquivo():
    caminho_arquivo = filedialog.askopenfilename(
        title="Selecione a Planilha de Dados",
        filetypes=[("Planilhas Excel", "*.xlsx *.xls"),
            ("Todos os Arquivos", "*.*")]
    )
    
    if not caminho_arquivo:
        return

    lbl_status.config(text="Processando... Aguarde.", fg="blue")
    root.update()

    try:
        # Lê o arquivo
        df_entrada = pd.read_excel(caminho_arquivo, converters={'Matrícula': str, 'Contrato': str})
        
        todos_pagamentos = []
        resumo_geral = []
        
        for index, linha in df_entrada.iterrows():
            pagamentos, total, dias_delay = calcular_retroativo_completo(linha)
            
            status_func = "Ativo"
            if 'Data_Demissao' in linha and pd.notnull(linha['Data_Demissao']):
                status_func = f"Inativo ({linha['Data_Demissao'].strftime('%d/%m/%Y')})"

            if pagamentos:
                todos_pagamentos.extend(pagamentos)
                resumo_geral.append({
                    'Nome': linha['Nome'],
                    'Matrícula': linha['Matrícula'],
                    'Contrato': linha['Contrato'],
                    'Status': status_func,
                    'Admissão': linha['Data_Admissao'],
                    'Dias Congelados': dias_delay,
                    'Total Retroativo': total
                })

        if not todos_pagamentos:
            messagebox.showinfo("Aviso", "Nenhum valor retroativo encontrado para os dados informados.")
            lbl_status.config(text="Concluído (Sem valores).", fg="orange")
            return

        # Gera Saída
        df_detalhado = pd.DataFrame(todos_pagamentos)
        df_resumo = pd.DataFrame(resumo_geral)
        
        cols_order = ['Matrícula', 'Contrato', 'Nome', 'Competência', 'Evento', 'Tipo', 'Base Cálculo', 'Valor a Pagar']
        df_detalhado = df_detalhado[cols_order]

        # Salva no mesmo local do arquivo original com sufixo
        pasta = os.path.dirname(caminho_arquivo)
        nome_original = os.path.splitext(os.path.basename(caminho_arquivo))[0]
        caminho_saida = os.path.join(pasta, f"{nome_original}_CALCULADO.xlsx")

        with pd.ExcelWriter(caminho_saida) as writer:
            df_resumo.to_excel(writer, sheet_name='Resumo Gerencial', index=False)
            df_detalhado.to_excel(writer, sheet_name='Detalhamento Folha', index=False)

        lbl_status.config(text="Sucesso!", fg="green")
        messagebox.showinfo("Sucesso", f"Cálculo concluído!\nArquivo salvo em:\n{caminho_saida}")
        
    except Exception as e:
        lbl_status.config(text="Erro ao processar.", fg="red")
        messagebox.showerror("Erro Crítico", f"Ocorreu um erro ao processar a planilha:\n{str(e)}")

# Configuração da Janela
root = tk.Tk()
root.title("Calculadora Retroativa - LC 173/2020 — LC 226/2026")
root.geometry("500x300")

# Layout
frame = tk.Frame(root, padx=20, pady=20)
frame.pack(expand=True, fill="both")

lbl_titulo = tk.Label(frame, text="Sistema de Cálculo Retroativo", font=("Segoe UI", 14, "bold"))
lbl_titulo.pack(pady=5)

lbl_instrucao = tk.Label(frame, text="LC 173/2020 — LC 226/2026", font=("Segoe UI", 10), fg="gray")
lbl_instrucao.pack(pady=(0, 15))

btn_carregar = tk.Button(frame, text="Selecionar Planilha e Calcular", command=processar_arquivo, 
                         font=("Segoe UI", 11), bg="#0078D7", fg="white", height=2, width=30)
btn_carregar.pack(pady=10)

lbl_status = tk.Label(frame, text="Aguardando arquivo...", font=("Segoe UI", 9), fg="gray")
lbl_status.pack(pady=10)

lbl_footer = tk.Label(frame, text="Desenvolvido internamente para o RH da Prefeitura de Carazinho", font=("Segoe UI", 8), fg="#ccc")
lbl_footer.pack(side="bottom")

root.mainloop()