import requests
import base64

def consultar_api_gratuita(chave, timeout=12):
    """
    Faz a requisição para a API ConsultaDanfe (Gratuita).
    Retorna (xml_string, pdf_b64) ou lança Exception em caso de erro.
    """
    resp = requests.post('https://consultadanfe.com/api/v1/consulta', json={'chave': chave}, timeout=timeout)
    if resp.status_code == 200:
        data = resp.json()
        xml_b64 = data.get('xml_base64')
        pdf_b64 = data.get('pdf_base64') 
        
        if not xml_b64:
            raise Exception("A SEFAZ não retornou o XML desta nota.")
            
        xml_string = base64.b64decode(xml_b64).decode('utf-8')
        return xml_string, pdf_b64
    else:
        erro_msg = f"A API Gratuita retornou erro. Status: {resp.status_code}"
        try:
            erro_json = resp.json()
            for key in ["error", "message", "msg", "detalhes"]:
                if key in erro_json and erro_json[key]:
                    erro_msg = f"API Gratuita ({resp.status_code}): {erro_json[key]}"
                    break
        except: 
            pass
        raise Exception(erro_msg)

def consultar_api_paga(chave, api_key, timeout=12):
    """
    Faz a requisição para a API MeuDanfe (Paga).
    Retorna (xml_string, pdf_b64) ou lança Exception em caso de erro.
    """
    headers = {"api-key": api_key}
    resp = requests.put(f'https://api.meudanfe.com.br/v2/fd/add/{chave}', headers=headers, timeout=timeout)
    
    if resp.status_code == 200:
        data = resp.json()
        xml_string = data.get('data', '')
        if not xml_string:
            raise Exception("A API MeuDanfe não retornou o XML.")
            
        xml_b64 = base64.b64encode(xml_string.encode('utf-8')).decode('utf-8')
        pdf_b64 = None
        
        try:
            # Tentar gerar PDF auxiliar
            resp_pdf = requests.post('https://consultadanfe.com/api/v1/danfe', json={'xml_base64': xml_b64}, timeout=10)
            if resp_pdf.status_code == 200:
                pdf_b64 = resp_pdf.json().get('pdf_base64')
        except Exception:
            pass # Falha na conversão de PDF não impede o salvamento do XML
            
        return xml_string, pdf_b64
    else:
        erro_msg = f"A API MeuDanfe retornou erro. Status: {resp.status_code}"
        if resp.status_code in [402, 403]:
            erro_msg = "Saldo insuficiente no MeuDanfe ou Chave Inválida."
        raise Exception(erro_msg)
