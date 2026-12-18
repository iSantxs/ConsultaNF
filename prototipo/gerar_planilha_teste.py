import os
import openpyxl

CABECALHOS = [
    "DATA REC.", "COLABORADOR", "FORNECEDOR", "NOTA FISCAL", "DATA EMISSÃO",
    "CHAVE DE ACESSO", "ESPECIE", "QTD VOL.", "VALOR TOTAL", "HORÁRIO REC.",
    "NF PROBLEMA", "LINK PDF", "ORDEM DE COMPRA", "ENTREGA NO PRAZO",
    "TEMPERATURA", "ENTREGA TOTAL", "SETOR DESTINO", "CLASSE PRODUTO"
]

def make_chave(aamm: str, nf_num: int) -> str:
    # 2 + 4 + 14 + 2 + 3 + 9 + 1 + 8 = 43 dígitos + 1 DV Módulo 11 = 44 dígitos válidos
    base43 = f"35{aamm}1234567800019055001{nf_num:09d}1{nf_num:08d}"
    soma = 0
    peso = 2
    for ch in reversed(base43):
        soma += int(ch) * peso
        peso += 1
        if peso > 9:
            peso = 2
    resto = soma % 11
    dv = 0 if resto in (0, 1) else 11 - resto
    return f"{base43}{dv}"

def ajustar_colunas(ws):
    for col in ws.columns:
        max_len = 0
        col_letter = col[0].column_letter
        for cell in col:
            val = str(cell.value or "")
            if len(val) > max_len:
                max_len = len(val)
        ws.column_dimensions[col_letter].width = min(max_len + 4, 60)

def main():
    pasta_atual = os.path.dirname(os.path.abspath(__file__))
    caminho_saida = os.path.join(pasta_atual, "Recebimento_Teste.xlsx")

    wb = openpyxl.Workbook()
    wb.remove(wb.active)

    dados_por_aba = {
        "Outubro-2026": [
            ["05/10/26", "Ithalo Dias", "Medfarma Distribuidora Ltda", "1001", "02/10/26", make_chave("2610", 1001), "1 - Medicamento", "12", "4580.90", "08:30", "", "", "4101", "Sim", "Sim (4)", "Sim", "", ""],
            ["12/10/26", "Nathan Barbosa", "Cirurgica Brasil S/A", "1002", "10/10/26", make_chave("2610", 1002), "2 - Material Hospitalar", "8", "1890.50", "10:15", "", "", "4102, 4103", "Antecipado", "Não se aplica", "Sim", "", ""],
            ["19/10/26", "Alex Junior", "Biolab Produtos Medicos", "1003", "15/10/26", make_chave("2610", 1003), "1 - Medicamento", "4", "9250.00", "14:20", "CAIXA AVARIADA NO TRANSPORTE", "", "4104", "Não", "Sim (-12)", "Não", "UTI", "Termolabil"],
            ["27/10/26", "Ithalo Dias", "Techmed Informatica Ltda", "1004", "24/10/26", make_chave("2610", 1004), "7 - Material de Informatica", "3", "3200.00", "16:45", "", "", "4105", "Sim", "Não se aplica", "Sim", "", ""],
        ],
        "Novembro-2026": [
            ["03/11/26", "Nathan Barbosa", "Medfarma Distribuidora Ltda", "1005", "01/11/26", make_chave("2611", 1005), "1 - Medicamento", "20", "6420.30", "09:10", "", "", "4201", "Sim", "Sim (6)", "Sim", "", ""],
            ["11/11/26", "Alex Junior", "Ortohealth Implantes Ltda", "1006", "09/11/26", make_chave("2611", 1006), "3 - Ortese e Protese", "2", "15400.00", "11:05", "", "", "4202", "Antecipado", "Não se aplica", "Sim", "Centro Cirurgico", "Opme Especial"],
            ["18/11/26", "Ithalo Dias", "Limpamax Suprimentos", "1007", "14/11/26", make_chave("2611", 1007), "10 - Material de Limpeza", "15", "875.40", "13:50", "", "", "4203", "Não", "Não se aplica", "Sim", "", ""],
            ["25/11/26", "Nathan Barbosa", "Cirurgica Brasil S/A", "1008", "22/11/26", make_chave("2611", 1008), "2 - Material Hospitalar", "10", "3110.80", "15:25", "FALTA DE 2 CAIXAS NA ENTREGA", "", "4204, 4205", "Não", "Não se aplica", "Não", "", ""],
        ],
        "Dezembro-2026": [
            ["02/12/26", "Alex Junior", "Medfarma Distribuidora Ltda", "1009", "30/11/26", make_chave("2612", 1009), "1 - Medicamento", "18", "7840.00", "08:45", "", "", "4301", "Sim", "Sim (5)", "Sim", "", ""],
            ["07/12/26", "Ithalo Dias", "Labdiagnostica Comercio", "1010", "04/12/26", make_chave("2612", 1010), "14 - Laboratório", "6", "5320.75", "10:40", "", "", "4302", "Antecipado", "Sim (-18)", "Sim", "Laboratorio", "Reagente"],
            ["10/12/26", "Nathan Barbosa", "Papelaria Central Ltda", "1011", "08/12/26", make_chave("2612", 1011), "12 - Material de Expediente", "5", "490.20", "14:00", "", "", "4303", "Sim", "Não se aplica", "Sim", "", ""],
            ["14/12/26", "Alex Junior", "Biolab Produtos Medicos", "1012", "11/12/26", make_chave("2612", 1012), "1 - Medicamento", "9", "11250.60", "16:10", "TEMPERATURA FORA DA FAIXA", "", "4304", "Não", "Não", "Sim", "Farmacia", "Alto Custo"],
            ["17/12/26", "Ithalo Dias", "Cirurgica Brasil S/A", "1013", "15/12/26", make_chave("2612", 1013), "2 - Material Hospitalar", "14", "2980.00", "09:30", "", "", "4305, 4306", "Sim", "Não se aplica", "Sim", "", ""],
            ["18/12/26", "Nathan Barbosa", "Segwork Equipamentos EPI", "1014", "16/12/26", make_chave("2612", 1014), "9 - Material de Segurança", "7", "1650.00", "11:15", "", "", "4307", "Antecipado", "Não se aplica", "Sim", "", ""],
        ]
    }

    for aba, linhas in dados_por_aba.items():
        ws = wb.create_sheet(title=aba)
        ws.append(CABECALHOS)
        for linha in linhas:
            ws.append(linha)
        ajustar_colunas(ws)

    wb.save(caminho_saida)
    wb.close()
    print(f"Planilha de testes gerada com sucesso em:\n{caminho_saida}")

if __name__ == "__main__":
    main()
