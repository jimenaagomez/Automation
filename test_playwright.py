from playwright.sync_api import sync_playwright
from dotenv import load_dotenv
import os
import requests
import re
import time
from datetime import datetime
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, PatternFill, Alignment

load_dotenv()

EMAIL = os.getenv("EMAIL")
PASSWORD = os.getenv("PASSWORD")
GEMINI_API_KEY = os.getenv("GEMINI_API_KEY")

LIMITE_POSTULACIONES = 15
MAX_PAGINAS = 1
PAUSA_GEMINI = 15  # segundos entre cada consulta a la IA, para respetar el límite de 10/min

PERFIL = """
Candidata: Agustina, 25 años, Montevideo, Uruguay.
Experiencia: atención al cliente, ventas, recepción, tareas administrativas, call center (apuestas en vivo con comunicación en inglés con operadores internacionales).
Formación: Bachiller en Administración de Empresas. Bachiller Tecnológico y Auxiliar Técnico en IT y Redes. Cursos de Testing QA Manual, Redes (CCNA), Desarrollo Web básico (HTML/CSS/JS).
Idiomas: Inglés intermedio-avanzado (B1 certificado PET), estudiando actualmente para subir de nivel.
Habilidades: atención al detalle, comunicación, organización, trabajo en equipo, adaptabilidad, manejo de Office y herramientas digitales.
"""

REGLAS = """
Reglas de evaluación:
- Compará SOLO los requisitos (no responsabilidades) de la oferta contra el perfil.
- Si la candidata cumple el 70% o más de los requisitos: POSTULAR.
- Si le falta solo 1 requisito de varios (ej: 4 de 5), usá tu criterio: si ese requisito faltante es menor o salvable (ej: inglés B2 en vez de B1, o 1 año de experiencia que no tiene pero el resto encaja bien), marcá POSTULAR. Si ese único requisito que falta es decisivo (ej: pide una profesión específica que no tiene, o un conocimiento técnico clave totalmente ajeno), marcá NO.
- Si faltan varios requisitos o el puesto pide un perfil claramente superior (senior, gerencial, técnico muy específico que no tiene), marcá NO.
- No seas muy estricta: el objetivo es no perder oportunidades válidas, pero tampoco postular a puestos que claramente no encajan.

Respondé EXACTAMENTE en este formato, sin nada más:
RESULTADO: SI o NO
RAZON: (explicación breve, una sola línea)
"""

def evaluar_oferta(titulo, requisitos):
    requisitos_texto = "\n".join(f"- {r}" for r in requisitos) if requisitos else "No especificados"
    
    prompt = f"""{PERFIL}

{REGLAS}

Oferta: {titulo}
Requisitos de la oferta:
{requisitos_texto}
"""
    
    url = f"https://generativelanguage.googleapis.com/v1beta/models/gemini-2.5-flash:generateContent?key={GEMINI_API_KEY}"
    
    response = requests.post(
        url,
        json={
            "contents": [{"parts": [{"text": prompt}]}]
        }
    )
    
    data = response.json()
    
    if "candidates" not in data:
        print("ERROR DE LA API:", data)
        return "ERROR", str(data)
    
    texto = data["candidates"][0]["content"]["parts"][0]["text"]
    
    resultado = "DESCONOCIDO"
    razon = ""
    for linea in texto.split("\n"):
        if linea.startswith("RESULTADO:"):
            resultado = linea.replace("RESULTADO:", "").strip()
        elif linea.startswith("RAZON:"):
            razon = linea.replace("RAZON:", "").strip()
    
    return resultado, razon


def es_oferta_vieja(texto_fecha):
    """Devuelve True si la oferta supera el límite de 2 meses (60 días)."""
    if not texto_fecha:
        return False
    texto = texto_fecha.lower()
    
    if "más de 30 días" in texto:
        return True
    
    match = re.search(r"(\d+)\s*d[ií]as?", texto)
    if match:
        dias = int(match.group(1))
        return dias > 60
    
    return False


def crear_excel_con_estilo(path, hoja, headers, anchos):
    wb = Workbook()
    ws = wb.active
    ws.title = hoja
    ws.append(headers)
    for cell in ws[1]:
        cell.fill = PatternFill(start_color="0D3878", end_color="0D3878", fill_type="solid")
        cell.font = Font(bold=True, color="FFFFFF")
        cell.alignment = Alignment(horizontal="center")
    for i, ancho in enumerate(anchos, 1):
        if ancho > 0:
            ws.column_dimensions[chr(64 + i)].width = ancho
    return wb, ws


with sync_playwright() as p:
    browser = p.chromium.launch(headless=False)
    context = browser.new_context()
    page = context.new_page()
    
    # Abrir CompuTrabajo
    page.goto("https://uy.computrabajo.com")
    page.wait_for_load_state("networkidle")
    page.wait_for_timeout(2000)
    
    # Login
    page.click("span.b_primary_inv[data-login-button-desktop]")
    page.wait_for_timeout(2000)
    page.click("span.b_primary_inv.js_login")
    page.wait_for_load_state("networkidle")
    page.wait_for_timeout(2000)
    page.fill("input#Email", EMAIL)
    page.wait_for_timeout(1000)
    page.click("button#continueWithMailButton")
    page.wait_for_load_state("networkidle")
    page.wait_for_timeout(2000)
    page.fill("input#password", PASSWORD)
    page.wait_for_timeout(1000)
    page.click("a#btnSubmitPass")
    page.wait_for_load_state("networkidle")
    page.wait_for_timeout(2000)
    
    print("Login realizado correctamente\n")
    
    # ===== Recorrer páginas de ofertas =====
    ofertas_info = []
    detener = False
    
    for num_pagina in range(1, MAX_PAGINAS + 1):
        if detener:
            break
        
        if num_pagina == 1:
            url_pagina = "https://uy.computrabajo.com/empleos-en-montevideo"
        else:
            url_pagina = f"https://uy.computrabajo.com/empleos-en-montevideo?p={num_pagina}"
        
        print(f"=== Página {num_pagina} ===")
        page.goto(url_pagina)
        page.wait_for_load_state("networkidle")
        page.wait_for_timeout(2000)
        
        ofertas_raw = page.query_selector_all("article.box_offer")
        if not ofertas_raw:
            print("No hay más ofertas, fin del recorrido.")
            break
        
        for oferta in ofertas_raw:
            oi = oferta.get_attribute("data-id")
            if not oi:
                continue
            
            tag_postulado = oferta.query_selector("span.tag.postulated:not(.hide)")
            if tag_postulado:
                continue
            
            fecha_el = oferta.query_selector("p.fs13.fc_aux.mt15")
            fecha_texto = fecha_el.inner_text().strip() if fecha_el else ""
            
            if es_oferta_vieja(fecha_texto):
                print(f"Oferta vieja encontrada ({fecha_texto}), se detiene el recorrido.")
                detener = True
                break
            
            titulo_el = oferta.query_selector("h2.fs18 a")
            titulo = titulo_el.inner_text().strip() if titulo_el else ""
            link = titulo_el.get_attribute("href") if titulo_el else ""
            if link and link.startswith("/"):
                link = "https://uy.computrabajo.com" + link
            
            empresa_el = oferta.query_selector("p.dFlex.vm_fx.fs16.fc_base a")
            empresa = empresa_el.inner_text().strip() if empresa_el else "No especificada"
            
            ubicacion_el = oferta.query_selector("p.fs16.fc_base.mt5 span")
            ubicacion = ubicacion_el.inner_text().strip() if ubicacion_el else ""
            
            link_postular = f"https://candidato.uy.computrabajo.com/candidate/apply/?oi={oi}&p=280&idb=1&d=32"
            
            ofertas_info.append({
                "oi": oi,
                "titulo": titulo,
                "empresa": empresa,
                "ubicacion": ubicacion,
                "link_oferta": link,
                "link_postular": link_postular,
                "fecha": fecha_texto
            })
    
    ofertas_info = ofertas_info[:3]
    print(f"Procesando solo {len(ofertas_info)} ofertas para evitar límites de cuota\n")
    
    # ===== Evaluar cada oferta con la IA =====
    resultados = []
    for i, info in enumerate(ofertas_info, 1):
        print(f"[{i}/{len(ofertas_info)}] {info['titulo']}")
        
        page.goto(info["link_oferta"])
        page.wait_for_load_state("networkidle")
        page.wait_for_timeout(1500)
        
        requisitos = page.locator("p:has-text('Requerimientos') + ul li").all_text_contents()
        requisitos = [r.strip() for r in requisitos]
        
        time.sleep(PAUSA_GEMINI)
        resultado, razon = evaluar_oferta(info["titulo"], requisitos)
        print(f"  -> {resultado}: {razon}\n")
        
        info["resultado_ia"] = resultado
        info["razon_ia"] = razon
        resultados.append(info)
    
    # ===== Generar ofertas.xlsx (vista de la corrida actual) =====
    wb, ws = crear_excel_con_estilo(
        "ofertas.xlsx", "Ofertas",
        ["Título", "Empresa", "Ubicación", "Fecha", "Resultado IA", "Razón", "Ver oferta", "Postularme"],
        [45, 30, 25, 15, 13, 60, 12, 12]
    )
    
    verde = PatternFill(start_color="C6EFCE", end_color="C6EFCE", fill_type="solid")
    rojo = PatternFill(start_color="FFC7CE", end_color="FFC7CE", fill_type="solid")
    
    for r in resultados:
        row = [r["titulo"], r["empresa"], r["ubicacion"], r["fecha"], r["resultado_ia"], r["razon_ia"], "Ver oferta", "Postularme"]
        ws.append(row)
        fila = ws.max_row
        
        if r["resultado_ia"].upper() == "SI":
            ws.cell(row=fila, column=5).fill = verde
        elif r["resultado_ia"].upper() == "NO":
            ws.cell(row=fila, column=5).fill = rojo
        
        celda_oferta = ws.cell(row=fila, column=7)
        celda_oferta.hyperlink = r["link_oferta"]
        celda_oferta.font = Font(color="0563C1", underline="single")
        
        celda_postular = ws.cell(row=fila, column=8)
        celda_postular.hyperlink = r["link_postular"]
        celda_postular.font = Font(color="0563C1", underline="single")
    
    wb.save("ofertas.xlsx")
    print("Guardado en ofertas.xlsx")
    
    # ===== postulaciones.xlsx (acumulado) =====
    archivo_postulaciones = "postulaciones.xlsx"
    if os.path.exists(archivo_postulaciones):
        wb_post = load_workbook(archivo_postulaciones)
        ws_post = wb_post.active
        ids_postuladas = set()
        for row in ws_post.iter_rows(min_row=2, values_only=True):
            if row[7]:
                ids_postuladas.add(str(row[7]))
    else:
        wb_post, ws_post = crear_excel_con_estilo(
            archivo_postulaciones, "Postulaciones",
            ["Fecha", "Título", "Empresa", "Ubicación", "Resultado IA", "Razón", "Ver oferta", "ID oferta", "Postularme"],
            [12, 45, 30, 25, 13, 60, 12, 0, 12]
        )
        ids_postuladas = set()
    
    # ===== preguntas_pendientes.xlsx =====
    archivo_preguntas = "preguntas_pendientes.xlsx"
    if os.path.exists(archivo_preguntas):
        wb_preg = load_workbook(archivo_preguntas)
        ws_preg = wb_preg.active
        ids_con_preguntas = set()
        for row in ws_preg.iter_rows(min_row=2, values_only=True):
            if row[6]:
                ids_con_preguntas.add(str(row[6]))
    else:
        wb_preg, ws_preg = crear_excel_con_estilo(
            archivo_preguntas, "Preguntas pendientes",
            ["Fecha", "Título", "Empresa", "Preguntas", "Ver oferta", "Ir a postular", "ID oferta"],
            [40, 30, 25, 80, 12, 14, 0]
        )
        ids_con_preguntas = set()
    
    fecha_hoy = datetime.now().strftime("%d/%m/%Y")
    
    # ===== Procesar las "SI" para detectar preguntas / postulación directa =====
    candidatas_si = [r for r in resultados if r["resultado_ia"].upper() == "SI" and r["oi"] not in ids_postuladas and r["oi"] not in ids_con_preguntas]
    candidatas_si = candidatas_si[:LIMITE_POSTULACIONES]
    
    print(f"\nRevisando postulación para {len(candidatas_si)} ofertas (límite {LIMITE_POSTULACIONES})...\n")
    
    nuevas_postuladas = 0
    nuevas_preguntas = 0
    
    for r in candidatas_si:
        print(f"-> {r['titulo']}")
        page.goto(r["link_postular"])
        page.wait_for_load_state("networkidle")
        page.wait_for_timeout(2000)
        
        form_kq = page.query_selector("form[form-apply-kq]")
        
        if form_kq:
            labels = page.query_selector_all("div[div-kq] label")
            preguntas = [l.inner_text().strip() for l in labels]
            preguntas_texto = "\n".join(f"- {q}" for q in preguntas)
            
            row = [fecha_hoy, r["titulo"], r["empresa"], preguntas_texto, "Ver oferta", "Ir a postular", r["oi"]]
            ws_preg.append(row)
            fila = ws_preg.max_row
            ws_preg.cell(row=fila, column=4).alignment = Alignment(wrap_text=True, vertical="top")
            
            celda_oferta = ws_preg.cell(row=fila, column=5)
            celda_oferta.hyperlink = r["link_oferta"]
            celda_oferta.font = Font(color="0563C1", underline="single")
            
            celda_postular = ws_preg.cell(row=fila, column=6)
            celda_postular.hyperlink = r["link_postular"]
            celda_postular.font = Font(color="0563C1", underline="single")
            
            print(f"   -> Tiene {len(preguntas)} preguntas de selección. Guardado en preguntas_pendientes.xlsx\n")
            nuevas_preguntas += 1
        else:
            row = [fecha_hoy, r["titulo"], r["empresa"], r["ubicacion"], r["resultado_ia"], r["razon_ia"], "Ver oferta", r["oi"], "Postularme"]
            ws_post.append(row)
            fila = ws_post.max_row
            ws_post.cell(row=fila, column=5).fill = verde
            
            celda_oferta = ws_post.cell(row=fila, column=7)
            celda_oferta.hyperlink = r["link_oferta"]
            celda_oferta.font = Font(color="0563C1", underline="single")
            
            celda_postular = ws_post.cell(row=fila, column=9)
            celda_postular.hyperlink = r["link_postular"]
            celda_postular.font = Font(color="0563C1", underline="single")
            
            print("   -> Postulación directa (sin preguntas). Guardado en postulaciones.xlsx\n")
            nuevas_postuladas += 1
    
    ws_post.column_dimensions["H"].hidden = True
    ws_preg.column_dimensions["G"].hidden = True
    
    wb_post.save(archivo_postulaciones)
    wb_preg.save(archivo_preguntas)
    
    print(f"\nResumen: {nuevas_postuladas} directas registradas, {nuevas_preguntas} con preguntas pendientes.")
    
    input("\nPresiona Enter para cerrar...")
    browser.close()