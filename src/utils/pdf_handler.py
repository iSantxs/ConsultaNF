import re
import base64
from datetime import datetime

def processar_pdf(caminho_pdf):
    """
    Processa um arquivo PDF local e tenta extrair informações como
    Chave de Acesso, Número da NF, Fornecedor, Data de Emissão e Valor.
    Retorna um dicionário com os dados extraídos e o PDF em base64.
    """
    resultado = {
        "pdf_b64": None,
        "texto_pdf": "",
        "chave": "",
        "nf": "",
        "fornecedor": "",
        "data_emissao": "",
        "valor": ""
    }

    try:
        import PyPDF2

        with open(caminho_pdf, "rb") as f:
            resultado["pdf_b64"] = base64.b64encode(f.read()).decode('utf-8')
        
        texto_pdf = ""
        try:
            with open(caminho_pdf, "rb") as f:
                leitor = PyPDF2.PdfReader(f)
                for pagina in leitor.pages:
                    texto_extraido = pagina.extract_text()
                    if texto_extraido:
                        texto_pdf += texto_extraido + "\n"
            resultado["texto_pdf"] = texto_pdf
        except: 
            pass
        
        chave_match = re.search(r'\b(?:\d[\s\.\-]*){44}\b', texto_pdf)
        if chave_match:
            chave = re.sub(r'[\s\.\-]', '', chave_match.group())
            resultado["chave"] = chave
            try: 
                resultado["nf"] = str(int(chave[25:34]))
            except: 
                pass
            
        if not resultado["nf"]:
            nf_match = re.search(r'N[\s]*[º°\.]?[\s]*([0-9\.]+)', texto_pdf, re.IGNORECASE)
            if nf_match:
                try: 
                    resultado["nf"] = str(int(nf_match.group(1).replace('.', '')))
                except: 
                    pass
            
        data_match = re.search(r'DATA DA EMISSÃO\s*\n\s*(\d{2}/\d{2}/\d{4})', texto_pdf)
        if data_match:
            data_emi_str = data_match.group(1)[:10]
            resultado["data_emissao"] = datetime.strptime(data_emi_str, "%d/%m/%Y").strftime("%d/%m/%y")
        elif re.search(r'(\d{2}/\d{2}/\d{4})', texto_pdf):
            data_emi_str = re.search(r'(\d{2}/\d{2}/\d{4})', texto_pdf).group(1)[:10]
            resultado["data_emissao"] = datetime.strptime(data_emi_str, "%d/%m/%Y").strftime("%d/%m/%y")
            
        valor_match = re.search(r'VALOR TOTAL(?: DA NOTA)?[\s\S]{0,80}?R?\$?[\s]*([0-9\.]+,\d{2})', texto_pdf, re.IGNORECASE)
        if valor_match:
            resultado["valor"] = valor_match.group(1).strip()
        if not resultado["valor"]:
            valor_match = re.search(r'V\.? TOTAL[\s\S]{0,80}?R?\$?[\s]*([0-9\.]+,\d{2})', texto_pdf, re.IGNORECASE)
            if valor_match: 
                resultado["valor"] = valor_match.group(1).strip()

        forn_match = re.search(r'(?:NOME\s*/\s*RAZÃO\s*SOCIAL|IDENTIFICAÇÃO\s*DO\s*EMITENTE|EMITENTE)\s*\n\s*([A-Z0-9\-\.\s&]{5,60})\b', texto_pdf, re.IGNORECASE)
        if forn_match:
            resultado["fornecedor"] = forn_match.group(1).strip()
        
        if not resultado["fornecedor"]:
            linhas = [L.strip() for L in texto_pdf.split('\n') if L.strip()]
            for L in linhas[:6]:
                if L.isupper() and len(L) > 5 and "DANFE" not in L and "DOCUMENTO" not in L and "NOTA FISCAL" not in L:
                    resultado["fornecedor"] = L
                    break
                    
        return resultado
    except Exception as e:
        raise Exception(f"Falha ao ler o PDF localmente: {e}")
