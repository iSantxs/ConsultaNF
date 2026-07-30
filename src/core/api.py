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
    resp_add = requests.put(f'https://api.meudanfe.com.br/v2/fd/add/{chave}', headers=headers, timeout=timeout)
    
    if resp_add.status_code == 200:
        # 2. Buscar o XML
        resp_xml = requests.get(f'https://api.meudanfe.com.br/v2/fd/get/xml/{chave}', headers=headers, timeout=timeout)
        if resp_xml.status_code == 200:
            xml_json = resp_xml.json()
            xml_string = xml_json.get('data', '')
        else:
            raise Exception(f"Falha ao buscar XML no MeuDanfe. Status: {resp_xml.status_code}")
            
        if not xml_string or "<" not in xml_string:
            raise Exception("A API MeuDanfe não retornou o XML válido.")
            
        xml_b64 = base64.b64encode(xml_string.encode('utf-8')).decode('utf-8')
        pdf_b64 = None
        
        # 3. Buscar o PDF
        try:
            resp_pdf = requests.get(f'https://api.meudanfe.com.br/v2/fd/get/da/{chave}', headers=headers, timeout=timeout)
            if resp_pdf.status_code == 200:
                pdf_json = resp_pdf.json()
                pdf_data = pdf_json.get('data', '')
                if pdf_data:
                    # O PDF já vem em base64 da API
                    pdf_b64 = pdf_data
        except Exception:
            pass 
            
        # Fallback de conversão de PDF caso o GET PDF falhe
        if not pdf_b64:
            try:
                resp_pdf_fb = requests.post('https://consultadanfe.com/api/v1/danfe', json={'xml_base64': xml_b64}, timeout=10)
                if resp_pdf_fb.status_code == 200:
                    pdf_b64 = resp_pdf_fb.json().get('pdf_base64')
            except Exception:
                pass
            
        return xml_string, pdf_b64
    else:
        erro_msg = f"A API MeuDanfe retornou erro no ADD. Status: {resp_add.status_code}"
        if resp_add.status_code in [402, 403]:
            erro_msg = "Saldo insuficiente no MeuDanfe ou Chave Inválida."
        raise Exception(erro_msg)
