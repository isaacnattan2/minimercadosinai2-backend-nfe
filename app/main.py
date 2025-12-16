from fastapi import FastAPI, UploadFile, File, HTTPException, Form
from fastapi.middleware.cors import CORSMiddleware
from fastapi.responses import StreamingResponse
from pydantic import BaseModel
from typing import Optional
from datetime import datetime
import io
import os
import tempfile
import base64
import gzip
import re
from openpyxl import Workbook
from cryptography.hazmat.primitives.serialization import pkcs12, Encoding, PrivateFormat, NoEncryption
import httpx
from lxml import etree

app = FastAPI()

# Disable CORS. Do not remove this for full-stack development.
app.add_middleware(
    CORSMiddleware,
    allow_origins=["*"],
    allow_credentials=True,
    allow_methods=["*"],
    allow_headers=["*"],
)

# In-memory storage for purchases and certificate info
storage = {
    "certificate_pem": None,
    "key_pem": None,
    "cnpj": None,
    "company_name": None,
    "valid_until": None,
    "purchases": [],
    "last_nsu": "0",
    "uf_code": None,
}

# Pydantic models for NFe data
class Product(BaseModel):
    name: str
    gtin: str
    unit_price: float
    quantity: float
    total_price: float
    discount: float
    discount_percentage: float
    ncm: str = ""
    cfop: str = ""
    unit: str = ""

class Purchase(BaseModel):
    id: str
    danfe_code: str
    datetime: str
    establishment_name: str
    establishment_cnpj: str
    total_value: float
    products: list[Product]
    nsu: str = ""

class CertificateInfo(BaseModel):
    cnpj: str
    company_name: str
    valid_until: str

class SearchResponse(BaseModel):
    new_purchases_count: int
    total_purchases: int
    message: str = ""

# SEFAZ DF-e Distribution endpoints
SEFAZ_ENDPOINTS = {
    "production": "https://www1.nfe.fazenda.gov.br/NFeDistribuicaoDFe/NFeDistribuicaoDFe.asmx",
    "homologation": "https://hom1.nfe.fazenda.gov.br/NFeDistribuicaoDFe/NFeDistribuicaoDFe.asmx"
}

# UF codes mapping
UF_CODES = {
    "AC": "12", "AL": "27", "AP": "16", "AM": "13", "BA": "29",
    "CE": "23", "DF": "53", "ES": "32", "GO": "52", "MA": "21",
    "MT": "51", "MS": "50", "MG": "31", "PA": "15", "PB": "25",
    "PR": "41", "PE": "26", "PI": "22", "RJ": "33", "RN": "24",
    "RS": "43", "RO": "11", "RR": "14", "SC": "42", "SP": "35",
    "SE": "28", "TO": "17"
}

def extract_cnpj_from_cert(cert) -> tuple[str, str, str]:
    """Extract CNPJ, company name, and UF from certificate subject."""
    subject = cert.subject
    cnpj = ""
    company_name = ""
    uf = ""
    
    for attr in subject:
        oid_name = attr.oid._name
        value = attr.value
        
        if oid_name == "commonName":
            company_name = value
            if ":" in value:
                parts = value.split(":")
                if len(parts) >= 2:
                    cnpj_candidate = parts[-1].strip().replace(".", "").replace("/", "").replace("-", "")
                    if len(cnpj_candidate) == 14 and cnpj_candidate.isdigit():
                        cnpj = cnpj_candidate
                        company_name = ":".join(parts[:-1]).strip()
        elif oid_name == "stateOrProvinceName":
            uf = value.upper()
        elif oid_name == "serialNumber":
            clean_value = value.replace(".", "").replace("/", "").replace("-", "")
            if len(clean_value) == 14 and clean_value.isdigit():
                cnpj = clean_value
    
    if not cnpj:
        try:
            for ext in cert.extensions:
                ext_value = str(ext.value)
                cnpj_match = re.search(r'\d{14}', ext_value.replace(".", "").replace("/", "").replace("-", ""))
                if cnpj_match:
                    cnpj = cnpj_match.group()
                    break
        except Exception:
            pass
    
    return cnpj, company_name, uf

def build_dist_dfe_request(cnpj: str, uf_code: str, ult_nsu: str = "0") -> str:
    """Build SOAP request for DF-e Distribution."""
    return f'''<?xml version="1.0" encoding="UTF-8"?>
<soap12:Envelope xmlns:soap12="http://www.w3.org/2003/05/soap-envelope">
    <soap12:Body>
        <nfeDistDFeInteresse xmlns="http://www.portalfiscal.inf.br/nfe/wsdl/NFeDistribuicaoDFe">
            <nfeDadosMsg>
                <distDFeInt xmlns="http://www.portalfiscal.inf.br/nfe" versao="1.01">
                    <tpAmb>1</tpAmb>
                    <cUFAutor>{uf_code}</cUFAutor>
                    <CNPJ>{cnpj}</CNPJ>
                    <distNSU>
                        <ultNSU>{ult_nsu.zfill(15)}</ultNSU>
                    </distNSU>
                </distDFeInt>
            </nfeDadosMsg>
        </nfeDistDFeInteresse>
    </soap12:Body>
</soap12:Envelope>'''

def parse_nfe_xml(xml_content: str) -> Optional[Purchase]:
    """Parse NFe XML and extract purchase and product information."""
    try:
        root = etree.fromstring(xml_content.encode('utf-8'))
        ns = {'nfe': 'http://www.portalfiscal.inf.br/nfe'}
        
        nfe = root.find('.//nfe:NFe', ns) or root.find('.//NFe') or root
        inf_nfe = nfe.find('.//nfe:infNFe', ns) or nfe.find('.//infNFe')
        
        if inf_nfe is None:
            return None
        
        danfe_code = ""
        nfe_id = inf_nfe.get('Id', '')
        if nfe_id.startswith('NFe'):
            danfe_code = nfe_id[3:]
        
        emit = inf_nfe.find('.//nfe:emit', ns) or inf_nfe.find('.//emit')
        establishment_name = ""
        establishment_cnpj = ""
        if emit is not None:
            xnome = emit.find('.//nfe:xNome', ns) or emit.find('.//xNome')
            cnpj_elem = emit.find('.//nfe:CNPJ', ns) or emit.find('.//CNPJ')
            if xnome is not None:
                establishment_name = xnome.text or ""
            if cnpj_elem is not None:
                establishment_cnpj = cnpj_elem.text or ""
        
        ide = inf_nfe.find('.//nfe:ide', ns) or inf_nfe.find('.//ide')
        purchase_datetime = ""
        if ide is not None:
            dhemi = ide.find('.//nfe:dhEmi', ns) or ide.find('.//dhEmi')
            if dhemi is not None and dhemi.text:
                dt_str = dhemi.text
                try:
                    if 'T' in dt_str:
                        dt = datetime.fromisoformat(dt_str.replace('Z', '+00:00').split('-03:00')[0].split('-02:00')[0])
                        purchase_datetime = dt.strftime("%Y-%m-%d %H:%M:%S")
                    else:
                        purchase_datetime = dt_str
                except Exception:
                    purchase_datetime = dt_str
        
        total = inf_nfe.find('.//nfe:total', ns) or inf_nfe.find('.//total')
        total_value = 0.0
        if total is not None:
            icms_tot = total.find('.//nfe:ICMSTot', ns) or total.find('.//ICMSTot')
            if icms_tot is not None:
                vnf = icms_tot.find('.//nfe:vNF', ns) or icms_tot.find('.//vNF')
                if vnf is not None and vnf.text:
                    total_value = float(vnf.text)
        
        products = []
        det_elements = inf_nfe.findall('.//nfe:det', ns) or inf_nfe.findall('.//det')
        
        for det in det_elements:
            prod = det.find('.//nfe:prod', ns) or det.find('.//prod')
            if prod is None:
                continue
            
            xprod = prod.find('.//nfe:xProd', ns) or prod.find('.//xProd')
            name = xprod.text if xprod is not None and xprod.text else "Produto"
            
            cean = prod.find('.//nfe:cEAN', ns) or prod.find('.//cEAN')
            gtin = cean.text if cean is not None and cean.text and cean.text != "SEM GTIN" else ""
            
            qcom = prod.find('.//nfe:qCom', ns) or prod.find('.//qCom')
            quantity = float(qcom.text) if qcom is not None and qcom.text else 1.0
            
            vuncom = prod.find('.//nfe:vUnCom', ns) or prod.find('.//vUnCom')
            unit_price = float(vuncom.text) if vuncom is not None and vuncom.text else 0.0
            
            vprod = prod.find('.//nfe:vProd', ns) or prod.find('.//vProd')
            prod_total = float(vprod.text) if vprod is not None and vprod.text else unit_price * quantity
            
            vdesc = prod.find('.//nfe:vDesc', ns) or prod.find('.//vDesc')
            discount = float(vdesc.text) if vdesc is not None and vdesc.text else 0.0
            discount_percentage = (discount / prod_total * 100) if prod_total > 0 and discount > 0 else 0.0
            
            ncm_elem = prod.find('.//nfe:NCM', ns) or prod.find('.//NCM')
            ncm = ncm_elem.text if ncm_elem is not None and ncm_elem.text else ""
            
            cfop_elem = prod.find('.//nfe:CFOP', ns) or prod.find('.//CFOP')
            cfop = cfop_elem.text if cfop_elem is not None and cfop_elem.text else ""
            
            ucom = prod.find('.//nfe:uCom', ns) or prod.find('.//uCom')
            unit = ucom.text if ucom is not None and ucom.text else ""
            
            products.append(Product(
                name=name,
                gtin=gtin,
                unit_price=round(unit_price, 2),
                quantity=round(quantity, 3),
                total_price=round(prod_total - discount, 2),
                discount=round(discount, 2),
                discount_percentage=round(discount_percentage, 2),
                ncm=ncm,
                cfop=cfop,
                unit=unit
            ))
        
        if not products:
            return None
        
        return Purchase(
            id=danfe_code[:12] if danfe_code else str(hash(xml_content))[:12],
            danfe_code=danfe_code,
            datetime=purchase_datetime,
            establishment_name=establishment_name,
            establishment_cnpj=establishment_cnpj,
            total_value=round(total_value, 2),
            products=products
        )
    except Exception as e:
        print(f"Error parsing NFe XML: {e}")
        return None

async def fetch_nfes_from_sefaz(cert_pem: bytes, key_pem: bytes, cnpj: str, uf_code: str, ult_nsu: str = "0") -> tuple[list[Purchase], str, str]:
    """Fetch NFes from SEFAZ DF-e Distribution service."""
    purchases = []
    max_nsu = ult_nsu
    message = ""
    
    try:
        with tempfile.NamedTemporaryFile(mode='wb', suffix='.pem', delete=False) as cert_file:
            cert_file.write(cert_pem)
            cert_path = cert_file.name
        
        with tempfile.NamedTemporaryFile(mode='wb', suffix='.pem', delete=False) as key_file:
            key_file.write(key_pem)
            key_path = key_file.name
        
        try:
            soap_request = build_dist_dfe_request(cnpj, uf_code, ult_nsu)
            
            async with httpx.AsyncClient(
                cert=(cert_path, key_path),
                verify=True,
                timeout=60.0
            ) as client:
                response = await client.post(
                    SEFAZ_ENDPOINTS["production"],
                    content=soap_request.encode('utf-8'),
                    headers={
                        'Content-Type': 'application/soap+xml; charset=utf-8',
                        'SOAPAction': 'http://www.portalfiscal.inf.br/nfe/wsdl/NFeDistribuicaoDFe/nfeDistDFeInteresse'
                    }
                )
                
                if response.status_code != 200:
                    message = f"SEFAZ returned status {response.status_code}"
                    return purchases, max_nsu, message
                
                response_xml = etree.fromstring(response.content)
                ret_dist = response_xml.find('.//{http://www.portalfiscal.inf.br/nfe}retDistDFeInt')
                
                if ret_dist is None:
                    message = "Invalid response from SEFAZ"
                    return purchases, max_nsu, message
                
                cstat = ret_dist.find('.//{http://www.portalfiscal.inf.br/nfe}cStat')
                xmotivo = ret_dist.find('.//{http://www.portalfiscal.inf.br/nfe}xMotivo')
                
                if cstat is not None:
                    status_code = cstat.text
                    if status_code not in ['137', '138']:
                        message = xmotivo.text if xmotivo is not None else f"SEFAZ status: {status_code}"
                        return purchases, max_nsu, message
                
                max_nsu_elem = ret_dist.find('.//{http://www.portalfiscal.inf.br/nfe}maxNSU')
                if max_nsu_elem is not None and max_nsu_elem.text:
                    max_nsu = max_nsu_elem.text.lstrip('0') or "0"
                
                lot_dist = ret_dist.find('.//{http://www.portalfiscal.inf.br/nfe}loteDistDFeInt')
                if lot_dist is not None:
                    doc_zips = lot_dist.findall('.//{http://www.portalfiscal.inf.br/nfe}docZip')
                    
                    for doc_zip in doc_zips:
                        nsu = doc_zip.get('NSU', '0')
                        schema = doc_zip.get('schema', '')
                        
                        if 'procNFe' not in schema and 'nfe' not in schema.lower():
                            continue
                        
                        try:
                            compressed_data = base64.b64decode(doc_zip.text)
                            xml_content = gzip.decompress(compressed_data).decode('utf-8')
                            
                            purchase = parse_nfe_xml(xml_content)
                            if purchase:
                                purchase.nsu = nsu
                                purchases.append(purchase)
                        except Exception as e:
                            print(f"Error processing docZip: {e}")
                            continue
                
                if not purchases:
                    message = "No new purchase documents found (you may only have summaries - full XMLs require 'Manifestacao do Destinatario')"
                else:
                    message = f"Found {len(purchases)} purchase(s)"
                    
        finally:
            os.unlink(cert_path)
            os.unlink(key_path)
            
    except httpx.SSLError as e:
        message = f"SSL/Certificate error: {str(e)}"
    except httpx.ConnectError as e:
        message = f"Connection error: {str(e)}"
    except Exception as e:
        message = f"Error fetching from SEFAZ: {str(e)}"
    
    return purchases, max_nsu, message

@app.get("/healthz")
async def healthz():
    return {"status": "ok"}

@app.post("/api/upload-certificate")
async def upload_certificate(
    file: UploadFile = File(...),
    password: str = Form(...)
):
    """Upload and process PFX certificate."""
    if not file.filename:
        raise HTTPException(status_code=400, detail="No file provided")
    
    content = await file.read()
    
    if len(content) == 0:
        raise HTTPException(status_code=400, detail="Empty file provided")
    
    if not password:
        raise HTTPException(status_code=400, detail="Certificate password is required")
    
    try:
        private_key, certificate, additional_certs = pkcs12.load_key_and_certificates(
            content,
            password.encode('utf-8')
        )
        
        if private_key is None or certificate is None:
            raise HTTPException(status_code=400, detail="Invalid certificate or password")
        
        cnpj, company_name, uf = extract_cnpj_from_cert(certificate)
        
        if not cnpj:
            raise HTTPException(status_code=400, detail="Could not extract CNPJ from certificate")
        
        valid_until = certificate.not_valid_after_utc.strftime("%Y-%m-%d")
        uf_code = UF_CODES.get(uf, "35")
        
        cert_pem = certificate.public_bytes(Encoding.PEM)
        key_pem = private_key.private_bytes(Encoding.PEM, PrivateFormat.TraditionalOpenSSL, NoEncryption())
        
        storage["certificate_pem"] = cert_pem
        storage["key_pem"] = key_pem
        storage["cnpj"] = cnpj
        storage["company_name"] = company_name or f"CNPJ: {cnpj}"
        storage["valid_until"] = valid_until
        storage["uf_code"] = uf_code
        storage["purchases"] = []
        storage["last_nsu"] = "0"
        
        purchases, max_nsu, message = await fetch_nfes_from_sefaz(
            cert_pem, key_pem, cnpj, uf_code, "0"
        )
        
        storage["purchases"] = purchases
        storage["last_nsu"] = max_nsu
        
        return {
            "success": True,
            "certificate_info": CertificateInfo(
                cnpj=cnpj,
                company_name=storage["company_name"],
                valid_until=valid_until
            ),
            "initial_purchases_count": len(purchases),
            "message": message
        }
        
    except ValueError as e:
        raise HTTPException(status_code=400, detail=f"Invalid certificate or password: {str(e)}")
    except Exception as e:
        raise HTTPException(status_code=500, detail=f"Error processing certificate: {str(e)}")

@app.get("/api/purchases")
async def get_purchases():
    if storage["certificate_pem"] is None:
        raise HTTPException(status_code=400, detail="No certificate uploaded. Please upload a certificate first.")
    
    purchases_summary = []
    for p in storage["purchases"]:
        purchases_summary.append({
            "id": p.id,
            "danfe_code": p.danfe_code,
            "datetime": p.datetime,
            "establishment_name": p.establishment_name,
            "establishment_cnpj": p.establishment_cnpj,
            "total_value": p.total_value,
            "products_count": len(p.products)
        })
    
    purchases_summary.sort(key=lambda x: x["datetime"], reverse=True)
    
    return {
        "cnpj": storage["cnpj"],
        "purchases": purchases_summary
    }

@app.get("/api/purchases/{purchase_id}")
async def get_purchase_details(purchase_id: str):
    if storage["certificate_pem"] is None:
        raise HTTPException(status_code=400, detail="No certificate uploaded. Please upload a certificate first.")
    
    for p in storage["purchases"]:
        if p.id == purchase_id:
            return {
                "id": p.id,
                "danfe_code": p.danfe_code,
                "datetime": p.datetime,
                "establishment_name": p.establishment_name,
                "establishment_cnpj": p.establishment_cnpj,
                "total_value": p.total_value,
                "products": [prod.model_dump() for prod in p.products]
            }
    
    raise HTTPException(status_code=404, detail="Purchase not found")

@app.post("/api/search-new")
async def search_new_purchases():
    if storage["certificate_pem"] is None:
        raise HTTPException(status_code=400, detail="No certificate uploaded. Please upload a certificate first.")
    
    new_purchases, max_nsu, message = await fetch_nfes_from_sefaz(
        storage["certificate_pem"],
        storage["key_pem"],
        storage["cnpj"],
        storage["uf_code"],
        storage["last_nsu"]
    )
    
    existing_ids = {p.id for p in storage["purchases"]}
    for purchase in new_purchases:
        if purchase.id not in existing_ids:
            storage["purchases"].append(purchase)
    
    storage["last_nsu"] = max_nsu
    
    return SearchResponse(
        new_purchases_count=len(new_purchases),
        total_purchases=len(storage["purchases"]),
        message=message
    )

@app.get("/api/export-xlsx")
async def export_xlsx():
    if storage["certificate_pem"] is None:
        raise HTTPException(status_code=400, detail="No certificate uploaded. Please upload a certificate first.")
    
    if len(storage["purchases"]) == 0:
        raise HTTPException(status_code=400, detail="No purchases to export")
    
    wb = Workbook()
    
    ws_purchases = wb.active
    ws_purchases.title = "Compras"
    ws_purchases.append([
        "ID", "Codigo DANFE (44 digitos)", "Data/Hora", 
        "Estabelecimento", "CNPJ Estabelecimento", "Valor Total (R$)"
    ])
    
    for p in storage["purchases"]:
        ws_purchases.append([
            p.id, p.danfe_code, p.datetime,
            p.establishment_name, p.establishment_cnpj, p.total_value
        ])
    
    ws_products = wb.create_sheet("Produtos")
    ws_products.append([
        "ID Compra", "Codigo DANFE", "Estabelecimento", "Data/Hora",
        "Produto", "GTIN", "NCM", "CFOP", "Unidade", "Preco Unitario (R$)", 
        "Quantidade", "Preco Total (R$)", "Desconto (R$)", "% Desconto"
    ])
    
    for p in storage["purchases"]:
        for prod in p.products:
            ws_products.append([
                p.id, p.danfe_code, p.establishment_name, p.datetime,
                prod.name, prod.gtin, prod.ncm, prod.cfop, prod.unit,
                prod.unit_price, prod.quantity, prod.total_price, 
                prod.discount, prod.discount_percentage
            ])
    
    for ws in [ws_purchases, ws_products]:
        for column in ws.columns:
            max_length = 0
            column_letter = column[0].column_letter
            for cell in column:
                try:
                    if len(str(cell.value)) > max_length:
                        max_length = len(str(cell.value))
                except:
                    pass
            adjusted_width = min(max_length + 2, 50)
            ws.column_dimensions[column_letter].width = adjusted_width
    
    output = io.BytesIO()
    wb.save(output)
    output.seek(0)
    
    filename = f"nfe_export_{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx"
    
    return StreamingResponse(
        output,
        media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        headers={"Content-Disposition": f"attachment; filename={filename}"}
    )

@app.delete("/api/reset")
async def reset_data():
    storage["certificate_pem"] = None
    storage["key_pem"] = None
    storage["cnpj"] = None
    storage["company_name"] = None
    storage["valid_until"] = None
    storage["purchases"] = []
    storage["last_nsu"] = "0"
    storage["uf_code"] = None
    return {"success": True, "message": "Data reset successfully"}
