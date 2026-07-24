import os
import openpyxl

def ajustar_colunas_excel(caminho, aba_especifica=None):
    try:
        wb = openpyxl.load_workbook(caminho)
        abas = [aba_especifica] if aba_especifica and aba_especifica in wb.sheetnames else wb.sheetnames
        for sheet in abas:
            ws = wb[sheet]
            for col in ws.columns:
                max_length = 0
                column = col[0].column_letter
                for cell in col:
                    try:
                        if len(str(cell.value)) > max_length:
                            max_length = len(str(cell.value))
                    except:
                        pass
                ws.column_dimensions[column].width = (max_length + 3)
        wb.save(caminho)
        wb.close()
    except:
        pass

def carregar_chaves_registradas(nome_arquivo):
    chaves = set()
    if os.path.exists(nome_arquivo):
        try:
            wb = openpyxl.load_workbook(nome_arquivo, data_only=True, read_only=True)
            for sheet_name in wb.sheetnames:
                ws = wb[sheet_name]
                for row in ws.iter_rows(min_row=2, values_only=True):
                    if len(row) > 5 and row[5]:
                        chaves.add(str(row[5]).strip())
            wb.close()
        except:
            pass
    return chaves

def inicializar_planilha(nome_arquivo, aba_atual, cabecalhos):
    if not os.path.exists(nome_arquivo):
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = aba_atual
        ws.append(cabecalhos)
        wb.save(nome_arquivo)
        wb.close()
        ajustar_colunas_excel(nome_arquivo)
    else:
        wb = openpyxl.load_workbook(nome_arquivo)
        for sheet_name in wb.sheetnames:
            ws = wb[sheet_name]
            if ws.max_row >= 1:
                header_row = [str(cell.value) if cell.value else "" for cell in ws[1]]
                if "VALOR TOTAL" not in header_row and "QTD VOL." in header_row:
                    idx_qtd = header_row.index("QTD VOL.") + 1
                    ws.insert_cols(idx_qtd + 1)
                    ws.cell(row=1, column=idx_qtd + 1, value="VALOR TOTAL")
                    header_row.insert(idx_qtd, "VALOR TOTAL")
                
                novas_colunas = ["ORDEM DE COMPRA", "ENTREGA NO PRAZO", "TEMPERATURA", "ENTREGA TOTAL", "SETOR DESTINO", "CLASSE PRODUTO"]
                for col in novas_colunas:
                    if col not in header_row:
                        header_row.append(col)
                        ws.cell(row=1, column=len(header_row), value=col)
                        
        if aba_atual not in wb.sheetnames:
            ws = wb.create_sheet(title=aba_atual)
            ws.append(cabecalhos)
        
        wb.save(nome_arquivo)
        wb.close()
        ajustar_colunas_excel(nome_arquivo)

def salvar_nota(nome_arquivo, aba_atual, cabecalhos, nova_linha):
    wb = openpyxl.load_workbook(nome_arquivo)
    if aba_atual not in wb.sheetnames:
        ws = wb.create_sheet(title=aba_atual)
        ws.append(cabecalhos)
    else:
        ws = wb[aba_atual]
    
    ws.append(nova_linha)
    wb.save(nome_arquivo)
    wb.close()
    ajustar_colunas_excel(nome_arquivo, aba_especifica=aba_atual)

def buscar_notas(nome_arquivo, modo, termo):
    resultados = []
    if not os.path.exists(nome_arquivo):
        return resultados

    wb = openpyxl.load_workbook(nome_arquivo, data_only=True, read_only=True)
    for sheet_name in reversed(wb.sheetnames):
        ws = wb[sheet_name]
        todas_linhas = list(ws.iter_rows(min_row=2, values_only=True))
        for row in reversed(todas_linhas):
            dado_alvo = ""
            if modo == "Data Recebimento" and len(row) > 0 and row[0]: dado_alvo = str(row[0])
            elif modo == "Colaborador" and len(row) > 1 and row[1]: dado_alvo = str(row[1])
            elif modo == "Fornecedor" and len(row) > 2 and row[2]: dado_alvo = str(row[2])
            elif modo == "Data Emissão" and len(row) > 4 and row[4]: dado_alvo = str(row[4])
            elif modo == "Chave de Acesso" and len(row) > 5 and row[5]: dado_alvo = str(row[5])
            elif modo == "Ordem de Compra" and len(row) > 12 and row[12]: dado_alvo = str(row[12])
            
            if termo in dado_alvo.lower():
                resultados.append((row, sheet_name))
                
    wb.close()
    return resultados

def editar_nota(nome_arquivo, sheet_name, chave, novos_valores):
    wb = openpyxl.load_workbook(nome_arquivo)
    if sheet_name not in wb.sheetnames:
        wb.close()
        raise Exception(f"Aba '{sheet_name}' não encontrada no banco de dados.")
        
    ws = wb[sheet_name]
    linha_alvo = None
    for row_idx, row in enumerate(ws.iter_rows(min_row=2, values_only=True), start=2):
        if len(row) > 5 and str(row[5]).strip() == chave:
            linha_alvo = row_idx
            break
            
    if not linha_alvo:
        wb.close()
        raise Exception("Nota fiscal não encontrada no banco de dados.")
        
    ws.cell(row=linha_alvo, column=7, value=novos_valores.get("especie", ""))
    ws.cell(row=linha_alvo, column=8, value=novos_valores.get("volumes", ""))
    ws.cell(row=linha_alvo, column=9, value=novos_valores.get("valor", ""))
    ws.cell(row=linha_alvo, column=11, value=novos_valores.get("problema", ""))
    ws.cell(row=linha_alvo, column=13, value=novos_valores.get("oc", ""))
    ws.cell(row=linha_alvo, column=14, value=novos_valores.get("prazo", ""))
    ws.cell(row=linha_alvo, column=15, value=novos_valores.get("temp", ""))
    ws.cell(row=linha_alvo, column=16, value=novos_valores.get("entrega_total", ""))
    ws.cell(row=linha_alvo, column=17, value=novos_valores.get("setor", ""))
    ws.cell(row=linha_alvo, column=18, value=novos_valores.get("classe", ""))
    
    wb.save(nome_arquivo)
    wb.close()
    ajustar_colunas_excel(nome_arquivo, aba_especifica=sheet_name)


def excluir_nota(nome_arquivo, chave_alvo):
    import os
    if not os.path.exists(nome_arquivo): return False, None
    import openpyxl
    wb = openpyxl.load_workbook(nome_arquivo)
    encontrou = False
    nf = None
    for sheet_name in wb.sheetnames:
        ws = wb[sheet_name]
        for row_idx in range(ws.max_row, 1, -1):
            chave_celula = ws.cell(row=row_idx, column=6).value
            if chave_celula and str(chave_celula).strip() == str(chave_alvo).strip():
                nf = ws.cell(row=row_idx, column=4).value
                ws.delete_rows(row_idx)
                wb.save(nome_arquivo)
                encontrou = True
                break
        if encontrou: break
    wb.close()
    try:
        ajustar_colunas_excel(nome_arquivo)
    except:
        pass
    return encontrou, nf
