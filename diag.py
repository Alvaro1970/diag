import io
import os
import re
import socket
import ssl
import subprocess
import sys
import threading
import time
import webbrowser
from datetime import datetime
from urllib.parse import urljoin, urlparse

import dns.resolver
import openpyxl
import requests
from bs4 import BeautifulSoup
from docx import Document
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn
from docx.shared import Inches, Pt, RGBColor
from flask import Flask, jsonify, request, send_from_directory, send_file
from flask_cors import CORS
from openpyxl.styles import Alignment, Font, PatternFill


def obtener_carpeta_base() -> str:
    if getattr(sys, "frozen", False):
        return os.path.dirname(os.path.abspath(sys.executable))
    return os.path.dirname(os.path.abspath(__file__))


CARPETA_BASE = obtener_carpeta_base()
CARPETA_INFORMES = os.path.join(CARPETA_BASE, "informes")
os.makedirs(CARPETA_INFORMES, exist_ok=True)
ARCHIVO_CORREOS_EXCEL = os.path.join(CARPETA_INFORMES, "correos.xlsx")
URL_LOCAL = "http://127.0.0.1:5000"

app = Flask(__name__, static_folder=CARPETA_BASE, static_url_path="")
app.config["JSON_AS_ASCII"] = False
CORS(app)

HEADERS_NAVEGADOR = {
    "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) DiagnosticoLey21719/1.0",
    "Accept-Charset": "utf-8",
}

_navegador_lock = threading.Lock()
_navegador_abierto = False


def limpiar_dominio(entrada: str) -> str:
    dominio = entrada.strip().lower()
    dominio = re.sub(r"^https?://", "", dominio)
    dominio = dominio.split("/")[0].split(":")[0]
    if dominio.startswith("www."):
        dominio = dominio[4:]
    return dominio


def extraer_correo_contacto(soup: BeautifulSoup, texto_politica: str = "") -> str:
    for enlace in soup.find_all("a", href=True):
        href = enlace["href"].strip()
        if href.lower().startswith("mailto:"):
            correo = href.split(":", 1)[1].split("?")[0].strip()
            if re.match(r"^[a-zA-Z0-9._%+-]+@[a-zA-Z0-9.-]+\.[a-zA-Z]{2,}$", correo):
                return correo

    patrones_correo = re.findall(
        r"[a-zA-Z0-9._%+-]+@[a-zA-Z0-9.-]+\.[a-zA-Z]{2,}",
        " ".join([soup.get_text(" ", strip=True), texto_politica]),
    )
    for candidato in patrones_correo:
        limpio = candidato.strip().rstrip(".,;:")
        if not limpio.lower().endswith((".png", ".jpg", ".jpeg", ".gif", ".webp", ".svg")):
            return limpio
    return ""


def extraer_encargado_contacto(soup: BeautifulSoup, texto_politica: str = "") -> str:
    texto_total = " ".join([soup.get_text(" ", strip=True), texto_politica])
    patrones = [
        r"(?:encargado(?:\s+de\s+datos)?|delegado(?:\s+de\s+protecci[oó]n\s+de\s+datos)?|responsable|contacto)\s*[:\-]\s*([A-ZÁÉÍÓÚÑ][a-záéíóúñ]+(?:\s+[A-ZÁÉÍÓÚÑ][a-záéíóúñ]+){1,3})",
    ]
    for patron in patrones:
        m = re.search(patron, texto_total)
        if m:
            return m.group(1).strip()
    return ""


def detectar_plataforma_web(soup: BeautifulSoup, html_raw: str, headers_resp: dict) -> str:
    if (
        "wp-content/themes/" in html_raw
        or "/wp-content/" in html_raw
        or "/wp-includes/" in html_raw
        or "/wp-json/" in html_raw
        or "wordpress" in html_raw.lower()
    ):
        return "WordPress"

    meta_gen = soup.find("meta", attrs={"name": re.compile(r"^generator$", re.IGNORECASE)})
    if meta_gen and meta_gen.get("content"):
        gen = meta_gen["content"].strip().lower()
        if "wordpress" in gen:
            return "WordPress"
        if "shopify" in gen:
            return "Shopify"
        if "wix" in gen:
            return "Wix"
        if "joomla" in gen:
            return "Joomla"
        if "drupal" in gen:
            return "Drupal"
        if "site kit" not in gen and "google" not in gen:
            return meta_gen["content"].strip()

    if "cdn.shopify.com" in html_raw or "Shopify.theme" in html_raw:
        return "Shopify"
    if "wix.com" in html_raw.lower() or "wixstatic.com" in html_raw.lower():
        return "Wix"
    if "jumpseller" in html_raw.lower():
        return "Jumpseller"
    if "squarespace" in html_raw.lower():
        return "Squarespace"
    if "odoo" in html_raw.lower():
        return "Odoo"

    x_powered = headers_resp.get("x-powered-by", "").strip()
    if x_powered:
        return x_powered

    return "No identificada"


def detectar_hosting_servidor(dominio: str, headers_resp: dict) -> str:
    try:
        ns_resp = dns.resolver.resolve(dominio, "NS", lifetime=5)
        for rdata in ns_resp:
            ns_target = str(rdata.target).rstrip(".").lower()
            partes = ns_target.split(".")
            if len(partes) >= 2:
                dominio_ns = f"{partes[-2]}.{partes[-1]}"
                if "powerhost" in dominio_ns:
                    return "powerhost.cl"
                return dominio_ns
    except Exception:
        pass

    servidor_http = headers_resp.get("server", "").strip()
    if servidor_http:
        return servidor_http.split()[0]

    return "No identificado"


def verificar_certificado_tls(dominio: str) -> dict:
    try:
        contexto = ssl.create_default_context()
        with socket.create_connection((dominio, 443), timeout=8) as sock:
            with contexto.wrap_socket(sock, server_hostname=dominio) as ssock:
                cert = ssock.getpeercert()
                protocolo = ssock.version()
                expira_str = cert.get("notAfter", "")
                dias_restantes = None
                if expira_str:
                    fecha_exp = datetime.strptime(expira_str, "%b %d %H:%M:%S %Y %Z")
                    dias_restantes = (fecha_exp - datetime.utcnow()).days

                if dias_restantes is not None and dias_restantes < 15:
                    return {
                        "estado": "MEJORAR",
                        "detalle": f"Certificado TLS válido ({protocolo}), pero próximo a vencer en {dias_restantes} días.",
                    }
                return {
                    "estado": "CUMPLE",
                    "detalle": f"Certificado TLS válido ({protocolo}) con {dias_restantes} días de vigencia.",
                }
    except Exception as e:
        return {
            "estado": "FALTA",
            "detalle": f"No se pudo validar certificado SSL/TLS en puerto 443 ({str(e)}).",
        }


def verificar_dns_txt(nombre: str, prefijo: str) -> list:
    registros = []
    try:
        respuestas = dns.resolver.resolve(nombre, "TXT", lifetime=6)
        for rdata in respuestas:
            texto = "".join(
                parte.decode("utf-8", errors="ignore") if isinstance(parte, bytes) else str(parte)
                for parte in rdata.strings
            )
            if texto.lower().startswith(prefijo.lower()):
                registros.append(texto)
    except Exception:
        pass
    return registros


def buscar_url_privacidad(url_base: str, soup: BeautifulSoup) -> str | None:
    patrones_url = re.compile(
        r"(privacidad|privacy|datos-personales|proteccion-datos|politica)", re.IGNORECASE
    )
    for enlace in soup.find_all("a", href=True):
        href = enlace["href"].strip()
        texto = enlace.get_text(" ", strip=True)
        if patrones_url.search(href) or patrones_url.search(texto):
            url_completa = urljoin(url_base, href)
            if urlparse(url_completa).netloc.endswith(urlparse(url_base).netloc):
                return url_completa

    rutas_comunes = [
        "/politica.html",
        "/politica-de-privacidad",
        "/privacidad",
        "/privacy-policy",
        "/politica-privacidad.html",
    ]
    for ruta in rutas_comunes:
        candidata = urljoin(url_base, ruta)
        try:
            r = requests.get(candidata, headers=HEADERS_NAVEGADOR, timeout=6)
            r.encoding = "utf-8"
            if r.status_code == 200 and len(r.text) > 500:
                return candidata
        except Exception:
            continue
    return None


def evaluar_clausula(texto: str, patrones: list[str]) -> bool:
    for patron in patrones:
        if re.search(patron, texto, re.IGNORECASE):
            return True
    return False


def auditar_sitio(dominio: str) -> dict:
    items = []
    url_https = f"https://{dominio}"
    url_http = f"http://{dominio}"

    resp_https = None
    try:
        resp_https = requests.get(
            url_https, headers=HEADERS_NAVEGADOR, timeout=10, allow_redirects=True
        )
        resp_https.encoding = "utf-8"
        items.append({
            "categoria": "1. Seguridad del Sitio Web",
            "titulo": "Sitio cifrado con HTTPS",
            "estado": "CUMPLE" if resp_https.url.startswith("https://") else "FALTA",
            "detalle": f"Respuesta obtenida vía {resp_https.url} (HTTP {resp_https.status_code}).",
            "impacto": "Respalda la confidencialidad básica de las consultas realizadas por clientes o proveedores y proyecta seriedad institucional.",
            "referencia": "Ley N° 21.719, Art. 14 quinquies (Deber de adoptar medidas de seguridad)",
        })
    except Exception as e:
        items.append({
            "categoria": "1. Seguridad del Sitio Web",
            "titulo": "Sitio cifrado con HTTPS",
            "estado": "FALTA",
            "detalle": f"No fue posible conectar por HTTPS a {url_https}: {str(e)}",
            "impacto": "Expone la transmisión de datos de contacto y consultas a intercepciones y alertas de inseguridad en navegadores.",
            "referencia": "Ley N° 21.719, Art. 14 quinquies (Deber de adoptar medidas de seguridad)",
        })

    try:
        resp_http = requests.get(
            url_http, headers=HEADERS_NAVEGADOR, timeout=8, allow_redirects=True
        )
        resp_http.encoding = "utf-8"
        if resp_http.url.startswith("https://"):
            items.append({
                "categoria": "1. Seguridad del Sitio Web",
                "titulo": "Redirección automática de HTTP a HTTPS",
                "estado": "CUMPLE",
                "detalle": "El tráfico entrante por HTTP es redirigido automáticamente a HTTPS.",
                "impacto": "Evita que los visitantes naveguen accidentalmente por canales sin cifrado, manteniendo una experiencia segura y consistente.",
                "referencia": "Ley N° 21.719, Art. 14 quinquies (Deber de adoptar medidas de seguridad)",
            })
        else:
            items.append({
                "categoria": "1. Seguridad del Sitio Web",
                "titulo": "Redirección automática de HTTP a HTTPS",
                "estado": "FALTA",
                "detalle": "El sitio permanece accesible sin cifrado en HTTP sin redirigir a HTTPS.",
                "impacto": "Permite conexiones sin cifrado si el usuario omite escribir https:// en su navegador.",
                "referencia": "Ley N° 21.719, Art. 14 quinquies (Deber de adoptar medidas de seguridad)",
            })
    except Exception:
        items.append({
            "categoria": "1. Seguridad del Sitio Web",
            "titulo": "Redirección automática de HTTP a HTTPS",
            "estado": "MEJORAR",
            "detalle": "Puerto 80 (HTTP) cerrado o sin respuesta; verifique redirección si recibe tráfico web estándar.",
            "impacto": "Usuarios que ingresen manualmente por HTTP podrían recibir un error de conexión en lugar de ser redirigidos a HTTPS.",
            "referencia": "Ley N° 21.719, Art. 14 quinquies (Deber de adoptar medidas de seguridad)",
        })

    tls_res = verificar_certificado_tls(dominio)
    items.append({
        "categoria": "1. Seguridad del Sitio Web",
        "titulo": "Certificado digital y protocolo TLS",
        "estado": tls_res["estado"],
        "detalle": tls_res["detalle"],
        "impacto": "Garantiza la autenticidad del dominio frente a los navegadores web y previene alertas de sitio no seguro que afectan la credibilidad comercial.",
        "referencia": "Ley N° 21.719, Art. 14 quinquies (Deber de adoptar medidas de seguridad)",
    })

    headers_resp = {k.lower(): v for k, v in resp_https.headers.items()} if resp_https else {}

    if "strict-transport-security" in headers_resp:
        items.append({
            "categoria": "1. Seguridad del Sitio Web",
            "titulo": "HSTS (Strict-Transport-Security) activado",
            "estado": "CUMPLE",
            "detalle": f"Cabecera presente: {headers_resp['strict-transport-security']}",
            "impacto": "Fuerza permanentemente en el navegador del visitante el uso exclusivo de conexiones cifradas HTTPS.",
            "referencia": "Ley N° 21.719, Art. 14 quinquies (Deber de adoptar medidas de seguridad)",
        })
    else:
        items.append({
            "categoria": "1. Seguridad del Sitio Web",
            "titulo": "HSTS (Strict-Transport-Security) activado",
            "estado": "FALTA",
            "detalle": "No se detectó la cabecera Strict-Transport-Security en la respuesta del servidor.",
            "impacto": "Permite que, ante redes públicas o inseguras, un tercero intente interceptar la comunicación inicial del visitante antes de activar HTTPS.",
            "referencia": "Ley N° 21.719, Art. 14 quinquies (Infracción grave hasta 10.000 UTM)",
        })

    cabeceras_clave = [
        "x-content-type-options",
        "x-frame-options",
        "content-security-policy",
        "referrer-policy",
    ]
    presentes = [c for c in cabeceras_clave if c in headers_resp]
    faltantes = [c for c in cabeceras_clave if c not in headers_resp]

    if len(presentes) >= 3:
        estado_cab = "CUMPLE"
        detalle_cab = f"Cabeceras activas: {', '.join(presentes)}."
    elif len(presentes) >= 1:
        estado_cab = "MEJORAR"
        detalle_cab = f"Presentes: {', '.join(presentes)}. Faltan: {', '.join(faltantes)}."
    else:
        estado_cab = "FALTA"
        detalle_cab = "No se detectaron cabeceras de endurecimiento (CSP, X-Frame-Options, X-Content-Type-Options, Referrer-Policy)."

    items.append({
        "categoria": "1. Seguridad del Sitio Web",
        "titulo": "Cabeceras de seguridad HTTP",
        "estado": estado_cab,
        "detalle": detalle_cab,
        "impacto": "Restringe comportamientos maliciosos en el navegador del visitante, evitando riesgos de suplantación visual (clickjacking) o inyección de scripts.",
        "referencia": "Ley N° 21.719, Art. 14 quinquies (Infracción grave hasta 10.000 UTM)",
    })

    html_raw = resp_https.text if resp_https else ""
    soup_inicio = BeautifulSoup(html_raw, "html.parser") if resp_https else BeautifulSoup("", "html.parser")
    plataforma = detectar_plataforma_web(soup_inicio, html_raw, headers_resp)
    hosting = detectar_hosting_servidor(dominio, headers_resp)

    recursos_http = []
    for tag in soup_inicio.find_all(["script", "img", "link", "iframe"]):
        src = tag.get("src") or tag.get("href") or ""
        if src.strip().lower().startswith("http://"):
            recursos_http.append(src.strip())

    items.append({
        "categoria": "1. Seguridad del Sitio Web",
        "titulo": "Sin contenido mixto (HTTP dentro de HTTPS)",
        "estado": "CUMPLE" if len(recursos_http) == 0 else "FALTA",
        "detalle": "Todos los recursos estáticos se cargan de forma segura."
        if len(recursos_http) == 0
        else f"Se detectaron {len(recursos_http)} recursos cargados vía HTTP inseguro.",
        "impacto": "Mantiene intacta la visualización del candado de seguridad en el navegador del visitante, fortaleciendo la imagen profesional.",
        "referencia": "Ley N° 21.719, Art. 14 quinquies (Deber de adoptar medidas de seguridad)",
    })

    spf_regs = verificar_dns_txt(dominio, "v=spf1")
    if spf_regs:
        spf_val = spf_regs[0]
        if "-all" in spf_val or "~all" in spf_val:
            estado_spf = "CUMPLE"
            detalle_spf = f"Registro SPF configurado correctamente: {spf_val}"
        else:
            estado_spf = "MEJORAR"
            detalle_spf = f"Registro SPF encontrado sin política restrictiva (-all / ~all): {spf_val}"
    else:
        estado_spf = "FALTA"
        detalle_spf = "No se encontró registro DNS TXT SPF (v=spf1) en el dominio."

    items.append({
        "categoria": "2. Seguridad del Correo Corporativo",
        "titulo": "Registro SPF configurado",
        "estado": estado_spf,
        "detalle": detalle_spf,
        "impacto": "Contribuye a que los correos legítimos enviados a clientes y proveedores lleguen a la bandeja de entrada sin ser marcados como spam.",
        "referencia": "Ley N° 21.719, Art. 14 quinquies (Medidas técnicas contra suplantación y phishing)",
    })

    dmarc_regs = verificar_dns_txt(f"_dmarc.{dominio}", "v=DMARC1")
    if dmarc_regs:
        dmarc_val = dmarc_regs[0]
        if re.search(r"p=(reject|quarantine)", dmarc_val, re.IGNORECASE):
            estado_dmarc = "CUMPLE"
            detalle_dmarc = f"Registro DMARC activo con política de protección: {dmarc_val}"
        else:
            estado_dmarc = "MEJORAR"
            detalle_dmarc = f"Registro DMARC en modo monitoreo (p=none); se recomienda p=quarantine o p=reject: {dmarc_val}"
    else:
        estado_dmarc = "FALTA"
        detalle_dmarc = f"No se encontró registro DNS TXT en _dmarc.{dominio}."

    items.append({
        "categoria": "2. Seguridad del Correo Corporativo",
        "titulo": "Registro DMARC contra suplantación",
        "estado": estado_dmarc,
        "detalle": detalle_dmarc,
        "impacto": "Sin bloqueo activo (quarantine/reject), terceros malintencionados pueden enviar correos fraudulentos suplantando la identidad de la empresa.",
        "referencia": "Ley N° 21.719, Art. 14 quinquies (Infracción grave hasta 10.000 UTM por brechas de seguridad)",
    })

    url_politica = buscar_url_privacidad(url_https, soup_inicio) if resp_https else None
    texto_politica = ""
    if url_politica:
        try:
            r_pol = requests.get(url_politica, headers=HEADERS_NAVEGADOR, timeout=10)
            r_pol.encoding = "utf-8"
            if r_pol.status_code == 200:
                soup_pol = BeautifulSoup(r_pol.text, "html.parser")
                texto_politica = soup_pol.get_text(" ", strip=True)
        except Exception:
            texto_politica = ""

    correo_contacto = extraer_correo_contacto(soup_inicio, texto_politica)
    encargado_contacto = extraer_encargado_contacto(soup_inicio, texto_politica)

    tiene_politica = bool(url_politica and len(texto_politica) > 300)
    items.append({
        "categoria": "3. Política de Privacidad y Deber de Información",
        "titulo": "Política de privacidad publicada y accesible",
        "estado": "CUMPLE" if tiene_politica else "FALTA",
        "detalle": f"Política detectada en: {url_politica}"
        if tiene_politica
        else "No se encontró una página de Política de Privacidad accesible desde el sitio.",
        "impacto": "Expone directamente a la empresa ante reclamos de titulares y fiscalizaciones por operar un canal digital sin informar las reglas de tratamiento.",
        "referencia": "Ley N° 21.719, Art. 14 ter, letra a (Deber de información - infracción leve hasta 5.000 UTM)",
    })

    verificaciones_legales = [
        (
            "Actualizada a la Ley N° 21.719",
            [r"21\.?719"],
            "La política hace referencia expresa a la Ley N° 21.719.",
            "No se menciona la Ley N° 21.719 (puede estar desactualizada respecto a la Ley N° 19.628).",
            "Ley N° 21.719, Art. 14 ter (Transparencia y deber de información)",
        ),
        (
            "Fecha o versión de la política",
            [r"(actualizaci[oó]n|vigencia|versi[oó]n|202[4-9])"],
            "La política indica su fecha de actualización o versión vigente.",
            "No se indica fecha de última actualización ni versión del documento.",
            "Ley N° 21.719, Art. 14 ter (Principio de transparencia)",
        ),
        (
            "Identificación del responsable del tratamiento",
            [r"(responsable del tratamiento|raz[oó]n social|rut|domicilio)"],
            "Identifica claramente al responsable del tratamiento, RUT y domicilio.",
            "Falta identificar al responsable del tratamiento con su razón social, RUT o domicilio.",
            "Ley N° 21.719, Art. 14 ter, letra b (Identificación del responsable)",
        ),
        (
            "Canal oficial de contacto para titulares",
            [r"([a-zA-Z0-9._%+-]+@[a-zA-Z0-9.-]+\.[a-zA-Z]{2,}|canal.*contacto|formulario)"],
            "Dispone de correo electrónico o canal directo para ejercer derechos.",
            "No se informa un correo electrónico o canal formal para solicitudes de privacidad.",
            "Ley N° 21.719, Art. 14 ter, letra c (Vías de contacto del responsable)",
        ),
        (
            "Finalidades y bases de licitud del tratamiento",
            [r"(finalidad|bases? de licitud|ejecuci[oó]n de.*contrato|obligaci[oó]n legal|consentimiento)"],
            "Detalla las finalidades específicas y las bases legales (Art. 12 y 13).",
            "Falta especificar las finalidades determinadas y las bases de licitud del tratamiento.",
            "Ley N° 21.719, Art. 12, Art. 13 y Art. 14 ter, letra d",
        ),
        (
            "Medidas de seguridad informadas",
            [r"(medidas.*seguridad|cifrado|confidencialidad|integridad|control de acceso)"],
            "Informa las medidas técnicas y organizativas de seguridad adoptadas.",
            "No describe las medidas de seguridad implementadas para proteger los datos.",
            "Ley N° 21.719, Art. 14 ter, letra e y Art. 14 quinquies",
        ),
        (
            "Derechos de los titulares (Acceso, Rectificación, Supresión, Oposición, Portabilidad y Bloqueo)",
            [r"(acceso.*rectificaci[oó]n|supresi[oó]n|oposici[oó]n|portabilidad|bloqueo)"],
            "Informa los derechos ARCO-POL y bloqueo temporal consagrados en la ley.",
            "Falta detallar los derechos de acceso, rectificación, supresión, oposición, portabilidad o bloqueo.",
            "Ley N° 21.719, Arts. 4 al 8 bis y Art. 14 ter, letra f",
        ),
        (
            "Derecho a reclamar ante la Agencia de Protección de Datos Personales",
            [r"(agencia de protecci[oó]n de datos personales|autoridad de control|reclam)"],
            "Informa el derecho a recurrir ante la Agencia de Protección de Datos Personales.",
            "No menciona el derecho a presentar reclamos ante la Agencia de Protección de Datos Personales.",
            "Ley N° 21.719, Art. 14 ter, letra g y Art. 30",
        ),
        (
            "Transferencias internacionales de datos",
            [r"(transferencias? internacionales?|servidores.*fuera de chile|alojamiento|cloud|nube)"],
            "Informa sobre alojamiento o transferencias internacionales de datos y sus garantías.",
            "No aclara si existen transferencias internacionales de datos o proveedores cloud en el extranjero.",
            "Ley N° 21.719, Art. 14 ter, letra h y Arts. 27-28",
        ),
        (
            "Plazos de conservación de los datos",
            [r"(plazos? de conservaci[oó]n|tiempo necesario|a[nñ]os|meses|retenci[oó]n)"],
            "Establece los plazos o criterios de conservación de los datos personales.",
            "No especifica por cuánto tiempo se conservarán los datos recolectados.",
            "Ley N° 21.719, Art. 14 ter, letra i (Principio de proporcionalidad y limitación del plazo)",
        ),
        (
            "Derecho a retirar/revocar el consentimiento",
            [r"(retirar.*consentimiento|revocar.*consentimiento|revocaci[oó]n del consentimiento)"],
            "Informa que el consentimiento puede retirarse en cualquier momento y sin efecto retroactivo.",
            "Falta cláusula sobre cómo retirar el consentimiento y que ello no afecta el tratamiento previo.",
            "Ley N° 21.719, Art. 14 ter, letra k, Art. 34 bis y Art. 35",
        ),
    ]

    for titulo, patrones, msg_ok, msg_fail, ref in verificaciones_legales:
        if not tiene_politica:
            estado = "FALTA"
            detalle = "Requiere publicar primero la Política de Privacidad."
        elif evaluar_clausula(texto_politica, patrones):
            estado = "CUMPLE"
            detalle = msg_ok
        else:
            estado = "FALTA"
            detalle = msg_fail

        items.append({
            "categoria": "3. Política de Privacidad y Deber de Información",
            "titulo": titulo,
            "estado": estado,
            "detalle": detalle,
            "impacto": "Impide demostrar cumplimiento del deber de transparencia frente a clientes o ante fiscalizaciones de la Agencia de Protección de Datos.",
            "referencia": ref,
        })

    rastreadores_conocidos = [
        "google-analytics.com",
        "googletagmanager.com",
        "connect.facebook.net",
        "doubleclick.net",
        "hotjar.com",
        "tiktok.com",
        "clarity.ms",
    ]
    scripts_externos = []
    rastreadores_detectados = []

    for sc in soup_inicio.find_all("script", src=True):
        src = sc["src"].strip()
        if src.startswith("http"):
            netloc = urlparse(src).netloc
            if netloc and not netloc.endswith(dominio):
                scripts_externos.append(netloc)
                for r in rastreadores_conocidos:
                    if r in netloc.lower():
                        rastreadores_detectados.append(netloc)

    cookies_seteadas = list(resp_https.cookies.keys()) if resp_https else []

    if len(rastreadores_detectados) == 0 and len(cookies_seteadas) == 0:
        estado_rast = "CUMPLE"
        detalle_rast = (
            f"No se detectaron rastreadores publicitarios ni cookies cargadas antes del consentimiento "
            f"({len(set(scripts_externos))} dominios externos técnicos)."
        )
    else:
        estado_rast = "MEJORAR"
        detalle_rast = (
            f"Se detectaron rastreadores ({', '.join(set(rastreadores_detectados)) or 'ninguno'}) "
            f"y cookies iniciales ({', '.join(cookies_seteadas) or 'ninguna'}). "
            f"Verifique que se bloqueen hasta obtener consentimiento previo e informado."
        )

    items.append({
        "categoria": "4. Consentimiento, Cookies y Formularios",
        "titulo": "Control de cookies y rastreadores de terceros",
        "estado": estado_rast,
        "detalle": detalle_rast,
        "impacto": "Evita riesgos de recolección no autorizada de hábitos de navegación sin autorización previa y verificable del usuario.",
        "referencia": "Ley N° 21.719, Art. 12 (Consentimiento previo, libre, informado y específico)",
    })

    formularios = soup_inicio.find_all("form")
    if len(formularios) == 0:
        items.append({
            "categoria": "4. Consentimiento, Cookies y Formularios",
            "titulo": "Formularios web con aviso y casilla de consentimiento",
            "estado": "CUMPLE",
            "detalle": "No se detectaron formularios de captura de datos abiertos en la página principal.",
            "impacto": "Reduce la superficie de captura directa de datos personales sin trazabilidad de consentimiento.",
            "referencia": "Ley N° 21.719, Art. 12 y Art. 14 ter",
        })
    else:
        tiene_checkbox_priv = False
        for form in formularios:
            txt_form = form.get_text(" ", strip=True)
            if form.find("input", {"type": "checkbox"}) and re.search(
                r"(privacidad|datos|acepto|pol[ií]tica)", txt_form, re.IGNORECASE
            ):
                tiene_checkbox_priv = True
                break

        items.append({
            "categoria": "4. Consentimiento, Cookies y Formularios",
            "titulo": "Formularios web con aviso y casilla de consentimiento",
            "estado": "CUMPLE" if tiene_checkbox_priv else "FALTA",
            "detalle": "Los formularios incluyen casilla de aceptación vinculada a la política de privacidad."
            if tiene_checkbox_priv
            else f"Se detectaron {len(formularios)} formulario(s) sin casilla explícita (no premarcada) de aceptación de Política de Privacidad.",
            "impacto": "Capturar datos en formularios sin aceptación expresa impide acreditar la base de licitud del tratamiento.",
            "referencia": "Ley N° 21.719, Art. 12 (Consentimiento expreso e inequívoco)",
        })

    total_checks = len(items)
    puntos = 0.0
    for it in items:
        if it["estado"] == "CUMPLE":
            puntos += 1.0
        elif it["estado"] == "MEJORAR":
            puntos += 0.5

    puntaje_final = round((puntos / total_checks) * 100) if total_checks > 0 else 0

    titulo_sitio = ""
    if soup_inicio and soup_inicio.title and soup_inicio.title.string:
        titulo_sitio = soup_inicio.title.string.strip()

    return {
        "dominio": dominio,
        "titulo_sitio": titulo_sitio,
        "plataforma": plataforma,
        "hosting": hosting,
        "correo_contacto": correo_contacto,
        "encargado": encargado_contacto,
        "fecha": datetime.now().strftime("%d-%m-%Y %H:%M"),
        "puntaje": puntaje_final,
        "items": items,
    }


def _set_cell_background(cell, hex_color: str):
    shading = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{hex_color}"/>')
    cell._tc.get_or_add_tcPr().append(shading)


def _set_cell_margins(cell, top=100, bottom=100, left=140, right=140):
    tcPr = cell._tc.get_or_add_tcPr()
    tcMar = OxmlElement("w:tcMar")
    for m, val in [("top", top), ("bottom", bottom), ("left", left), ("right", right)]:
        node = OxmlElement(f"w:{m}")
        node.set(qn("w:w"), str(val))
        node.set(qn("w:type"), "dxa")
        tcMar.append(node)
    tcPr.append(tcMar)


def abrir_archivo_local(ruta_archivo: str):
    try:
        if os.path.exists(ruta_archivo):
            if sys.platform.startswith("win"):
                os.startfile(ruta_archivo)
            elif sys.platform == "darwin":
                subprocess.Popen(["open", ruta_archivo])
            else:
                subprocess.Popen(["xdg-open", ruta_archivo])
    except Exception:
        pass


def generar_docx_informe(resultado: dict, institucion: str = "", ruta_guardado: str | None = None) -> io.BytesIO:
    dominio = resultado.get("dominio", "")
    titulo_sitio = resultado.get("titulo_sitio", "")
    plataforma = resultado.get("plataforma", "No identificada")
    hosting = resultado.get("hosting", "No identificado")
    puntaje = resultado.get("puntaje", 0)
    fecha_str = resultado.get("fecha", datetime.now().strftime("%d-%m-%Y %H:%M"))
    items = resultado.get("items", [])

    nombre_cliente = institucion.strip() if institucion and institucion.strip() else (titulo_sitio or dominio)
    es_alto_cumplimiento = puntaje >= 98

    if puntaje >= 80:
        nivel_riesgo = "Riesgo Bajo"
        color_riesgo = RGBColor(39, 174, 96)
    elif puntaje >= 50:
        nivel_riesgo = "Riesgo Moderado"
        color_riesgo = RGBColor(211, 84, 0)
    else:
        nivel_riesgo = "Riesgo Alto"
        color_riesgo = RGBColor(192, 57, 43)

    doc = Document()

    for section in doc.sections:
        section.top_margin = Inches(0.75)
        section.bottom_margin = Inches(0.75)
        section.left_margin = Inches(0.8)
        section.right_margin = Inches(0.8)

    style_normal = doc.styles["Normal"]
    style_normal.font.name = "Calibri"
    style_normal.font.size = Pt(10.5)
    style_normal.font.color.rgb = RGBColor(44, 62, 80)

    AZUL_OSCURO = RGBColor(15, 61, 94)
    AZUL_MEDIO = RGBColor(41, 128, 185)
    ROJO_ALERTA = RGBColor(192, 57, 43)
    VERDE_OK = RGBColor(39, 174, 96)
    AMBAR_MEJ = RGBColor(211, 84, 0)

    p_titulo = doc.add_paragraph()
    r_tit = p_titulo.add_run("Informe Ejecutivo de Diagnóstico y Cumplimiento Ley N° 21.719")
    r_tit.bold = True
    r_tit.font.size = Pt(18)
    r_tit.font.color.rgb = AZUL_OSCURO

    p_sub = doc.add_paragraph()
    r_sub = p_sub.add_run("Evaluación de Seguridad Digital, Correo Corporativo y Protección de Datos Personales")
    r_sub.font.size = Pt(11)
    r_sub.font.color.rgb = AZUL_MEDIO

    tbl_ficha = doc.add_table(rows=7, cols=2)
    tbl_ficha.alignment = WD_TABLE_ALIGNMENT.CENTER
    tbl_ficha.style = "Table Grid"

    filas_ficha = [
        ("Ficha del Informe", "Detalle"),
        ("Cliente / Sitio evaluado", f"{nombre_cliente} ({dominio})"),
        ("Dominio analizado", dominio),
        ("Plataforma web", plataforma),
        ("Servidor de hosting", hosting),
        ("Elaborado por", "Adares Consultores - Consultoría Tecnológica y Cumplimiento Normativo"),
        ("Fecha de emisión", fecha_str),
    ]
    for idx, (col1, col2) in enumerate(filas_ficha):
        row = tbl_ficha.rows[idx]
        c0, c1 = row.cells[0], row.cells[1]
        c0.width = Inches(2.3)
        c1.width = Inches(4.5)
        _set_cell_margins(c0, 80, 80, 120, 120)
        _set_cell_margins(c1, 80, 80, 120, 120)
        p0 = c0.paragraphs[0]
        p1 = c1.paragraphs[0]
        r0 = p0.add_run(col1)
        r1 = p1.add_run(col2)
        if idx == 0:
            _set_cell_background(c0, "0F3D5E")
            _set_cell_background(c1, "0F3D5E")
            r0.bold = True
            r1.bold = True
            r0.font.color.rgb = RGBColor(255, 255, 255)
            r1.font.color.rgb = RGBColor(255, 255, 255)
        else:
            _set_cell_background(c0, "EEF4F9")
            r0.bold = True
            r0.font.color.rgb = AZUL_OSCURO

    doc.add_paragraph()

    tbl_adv = doc.add_table(rows=1, cols=1)
    tbl_adv.alignment = WD_TABLE_ALIGNMENT.CENTER
    tbl_adv.style = "Table Grid"
    cell_adv = tbl_adv.rows[0].cells[0]
    cell_adv.width = Inches(6.8)
    _set_cell_background(cell_adv, "FDEDEC")
    _set_cell_margins(cell_adv, 120, 120, 150, 150)
    p_adv_tit = cell_adv.paragraphs[0]
    r_adv_tit = p_adv_tit.add_run("ADVERTENCIA NORMATIVA — RÉGIMEN SANCIONATORIO LEY N° 21.719\n")
    r_adv_tit.bold = True
    r_adv_tit.font.color.rgb = ROJO_ALERTA
    r_adv_txt = p_adv_tit.add_run(
        "El incumplimiento o falta de adecuación del sitio web a la Ley N° 21.719 sobre Protección de Datos Personales "
        "expone a la empresa a sanciones administrativas por parte de la autoridad competente, catalogadas como "
        "infracciones leves (multas de hasta 5.000 UTM) e infracciones graves (multas de hasta 10.000 UTM), "
        "además de sanciones accesorias por reincidencia."
    )
    r_adv_txt.font.size = Pt(9.5)

    doc.add_paragraph()

    h1 = doc.add_paragraph()
    rh1 = h1.add_run("1. Resumen Ejecutivo y Ficha General del Sitio")
    rh1.bold = True
    rh1.font.size = Pt(14)
    rh1.font.color.rgb = AZUL_OSCURO

    h1_1 = doc.add_paragraph()
    rh1_1 = h1_1.add_run("1.1 Indicadores Clave del Diagnóstico")
    rh1_1.bold = True
    rh1_1.font.size = Pt(11.5)
    rh1_1.font.color.rgb = AZUL_MEDIO

    tbl_kpi = doc.add_table(rows=2, cols=3)
    tbl_kpi.alignment = WD_TABLE_ALIGNMENT.CENTER
    tbl_kpi.style = "Table Grid"
    headers_kpi = ["Puntaje General Obtenido", "Nivel de Riesgo Normativo", "Alcance de la Revisión"]
    vals_kpi = [f"{puntaje} de 100 puntos", nivel_riesgo, f"{len(items)} verificaciones técnicas y legales"]

    for c_idx in range(3):
        ch = tbl_kpi.rows[0].cells[c_idx]
        cv = tbl_kpi.rows[1].cells[c_idx]
        ch.width = Inches(2.26)
        cv.width = Inches(2.26)
        _set_cell_background(ch, "D9E8F5")
        _set_cell_margins(ch, 80, 80, 100, 100)
        _set_cell_margins(cv, 100, 100, 100, 100)
        ph = ch.paragraphs[0]
        ph.alignment = WD_ALIGN_PARAGRAPH.CENTER
        rh = ph.add_run(headers_kpi[c_idx])
        rh.bold = True
        rh.font.color.rgb = AZUL_OSCURO

        pv = cv.paragraphs[0]
        pv.alignment = WD_ALIGN_PARAGRAPH.CENTER
        rv = pv.add_run(vals_kpi[c_idx])
        rv.bold = True
        rv.font.size = Pt(12)
        if c_idx == 1:
            rv.font.color.rgb = color_riesgo
        else:
            rv.font.color.rgb = AZUL_OSCURO

    doc.add_paragraph()

    h1_2 = doc.add_paragraph()
    rh1_2 = h1_2.add_run("1.2 Desglose por Áreas Evaluadas")
    rh1_2.bold = True
    rh1_2.font.size = Pt(11.5)
    rh1_2.font.color.rgb = AZUL_MEDIO

    areas_orden = [
        "1. Seguridad del Sitio Web",
        "2. Seguridad del Correo Corporativo",
        "3. Política de Privacidad y Deber de Información",
        "4. Consentimiento, Cookies y Formularios",
    ]
    for it in items:
        cat = it.get("categoria", "")
        if cat and cat not in areas_orden:
            areas_orden.append(cat)

    tbl_areas = doc.add_table(rows=len(areas_orden) + 1, cols=5)
    tbl_areas.alignment = WD_TABLE_ALIGNMENT.CENTER
    tbl_areas.style = "Table Grid"
    anchos_area = [Inches(2.7), Inches(0.8), Inches(0.95), Inches(0.8), Inches(1.55)]
    titulos_area = ["Área Evaluada", "Cumple", "Por mejorar", "Falta", "Avance"]

    for c_idx, tit in enumerate(titulos_area):
        cell = tbl_areas.rows[0].cells[c_idx]
        cell.width = anchos_area[c_idx]
        _set_cell_background(cell, "0F3D5E")
        _set_cell_margins(cell, 80, 80, 80, 80)
        p = cell.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.LEFT if c_idx == 0 else WD_ALIGN_PARAGRAPH.CENTER
        r = p.add_run(tit)
        r.bold = True
        r.font.color.rgb = RGBColor(255, 255, 255)

    for r_idx, area in enumerate(areas_orden, start=1):
        sub = [it for it in items if it.get("categoria") == area]
        tot_a = len(sub)
        cum_a = sum(1 for it in sub if it.get("estado") == "CUMPLE")
        mej_a = sum(1 for it in sub if it.get("estado") == "MEJORAR")
        fal_a = sum(1 for it in sub if it.get("estado") == "FALTA")
        avance_txt = f"{cum_a} de {tot_a}"

        valores_fila = [area, str(cum_a), str(mej_a), str(fal_a), avance_txt]
        for c_idx, val in enumerate(valores_fila):
            cell = tbl_areas.rows[r_idx].cells[c_idx]
            cell.width = anchos_area[c_idx]
            _set_cell_margins(cell, 70, 70, 80, 80)
            p = cell.paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.LEFT if c_idx == 0 else WD_ALIGN_PARAGRAPH.CENTER
            r = p.add_run(val)
            if c_idx == 0:
                r.bold = True
            elif c_idx == 1:
                r.bold = True
                r.font.color.rgb = VERDE_OK
            elif c_idx == 2:
                r.bold = True
                r.font.color.rgb = AMBAR_MEJ
            elif c_idx == 3:
                r.bold = True
                r.font.color.rgb = ROJO_ALERTA
            elif c_idx == 4:
                r.bold = True
                r.font.size = Pt(10)
                r.font.color.rgb = AZUL_OSCURO

    doc.add_paragraph()

    h1_3 = doc.add_paragraph()
    rh1_3 = h1_3.add_run("1.3 Síntesis Ejecutiva para la Gerencia")
    rh1_3.bold = True
    rh1_3.font.size = Pt(11.5)
    rh1_3.font.color.rgb = AZUL_MEDIO

    cumple_tot = sum(1 for it in items if it.get("estado") == "CUMPLE")
    mej_tot = sum(1 for it in items if it.get("estado") == "MEJORAR")
    falta_tot = sum(1 for it in items if it.get("estado") == "FALTA")

    p_sint = doc.add_paragraph(
        f"El puntaje general de {puntaje} sobre 100 puntos ubica a {dominio} en un nivel de {nivel_riesgo} "
        f"frente a las exigencias de la Ley N° 21.719 sobre Protección de Datos Personales. De un total de "
        f"{len(items)} verificaciones realizadas, el sitio registra {cumple_tot} controles en cumplimiento, "
        f"{mej_tot} controles por mejorar y {falta_tot} brechas pendientes de implementación. "
        f"Subsanar los hallazgos críticos y preventivos permite mitigar riesgos reputacionales y evitar "
        f"sanciones administrativas que alcanzan hasta 5.000 UTM para infracciones leves y hasta 10.000 UTM "
        f"para infracciones graves."
    )
    p_sint.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY

    h2 = doc.add_paragraph()
    rh2 = h2.add_run("2. Diagnóstico Completo por Categoría")
    rh2.bold = True
    rh2.font.size = Pt(14)
    rh2.font.color.rgb = AZUL_OSCURO

    for area in areas_orden:
        sub = [it for it in items if it.get("categoria") == area]
        if not sub:
            continue
        cum_a = sum(1 for it in sub if it.get("estado") == "CUMPLE")

        p_cat = doc.add_paragraph()
        r_cat = p_cat.add_run(f"{area} ({cum_a} de {len(sub)} controles cumplidos)")
        r_cat.bold = True
        r_cat.font.size = Pt(11)
        r_cat.font.color.rgb = AZUL_OSCURO

        for it in sub:
            estado = it.get("estado", "")
            tbl_it = doc.add_table(rows=4, cols=2)
            tbl_it.alignment = WD_TABLE_ALIGNMENT.CENTER
            tbl_it.style = "Table Grid"

            c0, c1 = tbl_it.rows[0].cells[0], tbl_it.rows[0].cells[1]
            c0.width = Inches(5.4)
            c1.width = Inches(1.4)
            _set_cell_background(c0, "D9E8F5")
            _set_cell_background(c1, "D9E8F5")
            _set_cell_margins(c0, 60, 60, 100, 100)
            _set_cell_margins(c1, 60, 60, 100, 100)

            rt = c0.paragraphs[0].add_run(it.get("titulo", ""))
            rt.bold = True
            rt.font.color.rgb = AZUL_OSCURO

            p_est = c1.paragraphs[0]
            p_est.alignment = WD_ALIGN_PARAGRAPH.CENTER
            re_run = p_est.add_run(f"[{estado}]")
            re_run.bold = True
            if estado == "CUMPLE":
                re_run.font.color.rgb = VERDE_OK
            elif estado == "MEJORAR":
                re_run.font.color.rgb = AMBAR_MEJ
            else:
                re_run.font.color.rgb = ROJO_ALERTA

            filas_detalle = [
                ("Hallazgo", it.get("detalle", "")),
                ("Impacto comercial", it.get("impacto", "Impacto directo en seguridad y cumplimiento normativo.")),
                ("Referencia legal", it.get("referencia", "")),
            ]
            for f_idx, (lbl, txt) in enumerate(filas_detalle, start=1):
                dc0, dc1 = tbl_it.rows[f_idx].cells[0], tbl_it.rows[f_idx].cells[1]
                dc0.width = Inches(1.6)
                dc1.width = Inches(5.2)
                _set_cell_background(dc0, "F8FAFC")
                _set_cell_margins(dc0, 55, 55, 100, 100)
                _set_cell_margins(dc1, 55, 55, 100, 100)
                rl = dc0.paragraphs[0].add_run(lbl)
                rl.bold = True
                rl.font.size = Pt(9.5)
                rx = dc1.paragraphs[0].add_run(txt)
                rx.font.size = Pt(9.5)

            p_sp = doc.add_paragraph()
            p_sp.paragraph_format.space_after = Pt(4)

    if es_alto_cumplimiento:
        tbl_fel = doc.add_table(rows=1, cols=1)
        tbl_fel.alignment = WD_TABLE_ALIGNMENT.CENTER
        tbl_fel.style = "Table Grid"
        cell_fel = tbl_fel.rows[0].cells[0]
        cell_fel.width = Inches(6.8)
        _set_cell_background(cell_fel, "EAFAF1")
        _set_cell_margins(cell_fel, 140, 140, 160, 160)
        p_fel = cell_fel.paragraphs[0]
        rf_tit = p_fel.add_run("¡Felicitaciones!\n")
        rf_tit.bold = True
        rf_tit.font.size = Pt(13)
        rf_tit.font.color.rgb = VERDE_OK
        rf_txt = p_fel.add_run(
            f"Has logrado un puntaje de {puntaje} sobre 100 en el diagnóstico de {dominio} conforme a la Ley N° 21.719, "
            "evidenciando un sólido nivel de cumplimiento técnico y de transparencia en la plataforma evaluada."
        )
        rf_txt.font.size = Pt(10)
    else:
        h2_b = doc.add_paragraph()
        rh2_b = h2_b.add_run("Hoja de Ruta Priorizada (Plan de Trabajo)")
        rh2_b.bold = True
        rh2_b.font.size = Pt(11.5)
        rh2_b.font.color.rgb = AZUL_MEDIO

        fases = [
            (
                "Fase 1 — Protección del Sitio y Correo Corporativo (Prioridad Alta)",
                "Blindaje preventivo de la plataforma web (HTTPS, HSTS y cabeceras de seguridad) y evolución "
                "de la política de correo corporativo (SPF y DMARC) hacia bloqueo activo frente a intentos de suplantación o fraude.",
            ),
            (
                "Fase 2 — Transparencia Legal y Documental (Prioridad Normativa)",
                "Redacción, validación e incorporación visible y permanente en el sitio web de la Política de Privacidad "
                "integral conforme a los literales a) al l) del Artículo 14 ter de la Ley N° 21.719.",
            ),
            (
                "Fase 3 — Gestión de Consentimiento y Terceros (Prioridad de Rastreo)",
                "Consolidación de protocolos de control documental, casillas explícitas en formularios web y bloqueo "
                "previo de cookies o herramientas de analítica para acreditar el consentimiento exigido por el Artículo 12.",
            ),
        ]
        for f_tit, f_desc in fases:
            pf = doc.add_paragraph()
            rft = pf.add_run(f_tit + "\n")
            rft.bold = True
            rft.font.color.rgb = AZUL_OSCURO
            pf.add_run(f_desc)

        h3 = doc.add_paragraph()
        rh3 = h3.add_run("3. Cierre Estratégico e Invitación a Reunión")
        rh3.bold = True
        rh3.font.size = Pt(14)
        rh3.font.color.rgb = AZUL_OSCURO

        doc.add_paragraph(
            "En Adares Consultores acompañamos a empresas en la transición ordenada y efectiva hacia el pleno cumplimiento "
            "de la Ley N° 21.719, transformando una exigencia regulatoria en un activo de confianza y respaldo comercial "
            "frente a sus clientes. Ponemos a su disposición nuestra experiencia para formalizar una reunión de trabajo "
            "—presencial o por videollamada— con el propósito de:"
        )

        p_prop1 = doc.add_paragraph()
        p_prop1.add_run(
            f"1. Revisar en detalle los hallazgos detectados en {dominio} y evaluar su impacto directo "
            "en la atención digital, formularios y resguardo institucional."
        )

        p_prop2 = doc.add_paragraph()
        p_prop2.add_run(
            "2. Definir el plan de trabajo llave en mano para actualizar las políticas de privacidad, "
            "los mecanismos de consentimiento y las medidas de seguridad de la web y de correo."
        )

        tbl_contacto = doc.add_table(rows=6, cols=2)
        tbl_contacto.alignment = WD_TABLE_ALIGNMENT.CENTER
        tbl_contacto.style = "Table Grid"
        datos_contacto = [
            ("Información de Contacto", "Detalle Directo"),
            ("Consultora", "Adares Consultores"),
            ("Consultor", "Álvaro Cárdenas Chamorro"),
            ("Teléfono / WhatsApp", "+56 9 8502 0079"),
            ("Correo electrónico", "adares.consultores@hotmail.com"),
            ("Sitio web", "adares.cl"),
        ]
        for idx, (c_lbl, c_val) in enumerate(datos_contacto):
            c0, c1 = tbl_contacto.rows[idx].cells[0], tbl_contacto.rows[idx].cells[1]
            c0.width = Inches(2.3)
            c1.width = Inches(4.5)
            _set_cell_margins(c0, 65, 65, 110, 110)
            _set_cell_margins(c1, 65, 65, 110, 110)
            r0 = c0.paragraphs[0].add_run(c_lbl)
            r1 = c1.paragraphs[0].add_run(c_val)
            if idx == 0:
                _set_cell_background(c0, "0F3D5E")
                _set_cell_background(c1, "0F3D5E")
                r0.bold = True
                r1.bold = True
                r0.font.color.rgb = RGBColor(255, 255, 255)
                r1.font.color.rgb = RGBColor(255, 255, 255)
            else:
                _set_cell_background(c0, "EEF4F9")
                r0.bold = True
                r0.font.color.rgb = AZUL_OSCURO

        doc.add_paragraph()

        h4 = doc.add_paragraph()
        rh4 = h4.add_run("4. Glosario Ejecutivo y Definiciones Normativas")
        rh4.bold = True
        rh4.font.size = Pt(14)
        rh4.font.color.rgb = AZUL_OSCURO

        glosario = [
            ("Certificado SSL / HTTPS", "Sello digital que cifra la comunicación entre el navegador del visitante y el sitio web, evitando que terceros intercepten datos ingresados por los clientes."),
            ("Cabeceras de seguridad web", "Reglas de protección que el sitio entrega al navegador del usuario para restringir acciones no autorizadas, clonación visual o robo de sesión."),
            ("SPF y DMARC", "Mecanismos de autenticación que certifican qué servidores tienen permiso para enviar correos en nombre de la empresa y ordenan bloquear los correos falsos."),
            ("Cookies y rastreadores", "Pequeños archivos o etiquetas que el sitio instala en el dispositivo del visitante para medir visitas o mostrar publicidad, sujetos a autorización previa."),
            ("UTM (Unidad Tributaria Mensual)", "Unidad de cuenta reajustable utilizada en Chile para fijar el monto de multas legales y tributarias."),
            ("Artículo 12 (Consentimiento previo e informado)", "Establece que toda autorización para tratar datos personales debe ser libre, informada, específica e inequívoca antes de capturar la información."),
            ("Artículo 14 ter, letras a) a l) (Deber de información)", "Exige informar de manera clara y accesible quién es el responsable de los datos, para qué los utiliza, cuánto tiempo los conserva y cómo ejercer derechos."),
            ("Artículo 14 quinquies (Deber de seguridad)", "Obliga a adoptar medidas técnicas y organizativas proporcionales al riesgo para evitar la pérdida, filtración o acceso no autorizado a los datos personales."),
            ("Derechos ARSOP", "Facultades legales de Acceso, Rectificación, Supresión, Oposición y Portabilidad que permiten a cualquier persona controlar sus datos personales."),
        ]
        for termino, definicion in glosario:
            pg = doc.add_paragraph()
            pg.paragraph_format.space_after = Pt(4)
            rt = pg.add_run(f"{termino}: ")
            rt.bold = True
            rt.font.color.rgb = AZUL_OSCURO
            pg.add_run(definicion)

    if ruta_guardado:
        os.makedirs(os.path.dirname(ruta_guardado), exist_ok=True)
        doc.save(ruta_guardado)

    buffer_docx = io.BytesIO()
    doc.save(buffer_docx)
    buffer_docx.seek(0)

    return buffer_docx


def generar_correo_diagnostico(resultado: dict, institucion: str = "") -> dict:
    dominio = resultado.get("dominio", "")
    puntaje = resultado.get("puntaje", 0)
    correo_raw = resultado.get("correo_contacto")
    correo_destino = correo_raw.strip() if isinstance(correo_raw, str) else ""
    items = resultado.get("items", [])

    cumple = sum(1 for it in items if it.get("estado") == "CUMPLE")
    parciales = sum(1 for it in items if it.get("estado") == "MEJORAR")
    brechas = sum(1 for it in items if it.get("estado") == "FALTA")

    if puntaje >= 80:
        nivel_riesgo = "Riesgo Bajo (Cumplimiento avanzado)"
    elif puntaje >= 50:
        nivel_riesgo = "Riesgo Moderado (Brechas por corregir)"
    else:
        nivel_riesgo = "Riesgo Alto (Brechas importantes)"

    nombre_org = institucion.strip() if institucion and institucion.strip() else dominio
    asunto = f"Revisión de seguridad digital y Ley N° 21.719 — {nombre_org} ({dominio})"

    hallazgos_prioritarios = [
        it for it in items if it.get("estado") in ("FALTA", "MEJORAR")
    ][:4]

    if not hallazgos_prioritarios:
        hallazgos_prioritarios = items[:4]

    lineas_hallazgos = []
    for idx, h in enumerate(hallazgos_prioritarios, start=1):
        titulo = h.get("titulo", "Hallazgo")
        estado = h.get("estado", "")
        detalle = h.get("detalle", "")
        etiqueta = "Brecha detectada" if estado == "FALTA" else "Aspecto a reforzar"
        lineas_hallazgos.append(
            f"{idx}. {titulo} ({etiqueta}): {detalle} En la práctica, esto requiere revisión para resguardar el cumplimiento de la Ley N° 21.719 y la confianza de quienes interactúan con el sitio."
        )

    cuerpo = (
        "Hola, espero que estén muy bien.\n\n"
        f"Les comparto una revisión de seguridad digital y cumplimiento normativo realizada sobre el sitio web institucional de {nombre_org} ({dominio}) y su correo corporativo, en el marco de las exigencias de la Ley N° 21.719 sobre Protección de Datos Personales en Chile.\n\n"
        "Resumen de la evaluación:\n"
        f"- Empresa / Institución: {nombre_org}\n"
        f"- Dominio analizado: {dominio}\n"
        f"- Nivel de riesgo: {nivel_riesgo}\n"
        f"- Puntaje de preparación: {puntaje}% ({cumple} señales en orden, {parciales} parciales y {brechas} brechas)\n\n"
        "Principales hallazgos e impacto práctico:\n"
        + "\n".join(lineas_hallazgos)
        + "\n\n"
        "Marco sancionatorio (Ley N° 21.719):\n"
        "Mantener brechas normativas o técnicas expone a la institución a sanciones administrativas contempladas en la Ley N° 21.719, que alcanzan hasta 5.000 UTM en infracciones leves (como deberes de información y transparencia) y hasta 10.000 UTM en infracciones graves (como medidas técnicas de seguridad o tratamiento indebido), además de eventuales sanciones accesorias contempladas en la ley.\n\n"
        "Quedo a su entera disposición para coordinar una breve reunión —presencial en Olmué o por videollamada— donde podamos revisar estos puntos en detalle y mostrarles cómo resolver cada brecha de forma rápida y sencilla.\n\n"
        "Un saludo,"
    )

    return {"correo": correo_destino, "asunto": asunto, "cuerpo": cuerpo}


def _normalizar_clave_web(valor: str) -> str:
    return limpiar_dominio(valor or "")


def registrar_en_excel_correo(
    empresa: str,
    web: str,
    encargado: str,
    correo: str,
    fecha: str | None = None,
) -> dict:
    os.makedirs(CARPETA_INFORMES, exist_ok=True)
    fecha_valor = fecha.strip() if fecha and fecha.strip() else datetime.now().strftime("%d-%m-%Y")
    empresa_valor = (empresa or "").strip()
    web_valor = (web or "").strip()
    encargado_valor = (encargado or "").strip()
    correo_valor = correo.strip() if isinstance(correo, str) else ""

    if os.path.exists(ARCHIVO_CORREOS_EXCEL):
        wb = openpyxl.load_workbook(ARCHIVO_CORREOS_EXCEL)
        ws = wb.active
    else:
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "Hoja1"
        ws.merge_cells("A1:F1")
        ws["A1"] = "Envío Correo Ley 21.719"
        ws["A1"].font = Font(name="Calibri", size=14, bold=True, color="0F3D5E")
        ws["A1"].alignment = Alignment(horizontal="center", vertical="center")
        ws.row_dimensions[1].height = 26

        encabezados = ["N°", "Empresa", "Web", "Encargado", "Correo", "Fecha"]
        header_fill = PatternFill(start_color="0F3D5E", end_color="0F3D5E", fill_type="solid")
        header_font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
        for col_idx, titulo in enumerate(encabezados, start=1):
            celda = ws.cell(row=2, column=col_idx, value=titulo)
            celda.fill = header_fill
            celda.font = header_font
            celda.alignment = Alignment(horizontal="center", vertical="center")
        ws.row_dimensions[2].height = 22

    fila_inicio = 3
    ultimo_correlativo = 0
    ultima_fila_ocupada = fila_inicio - 1
    fila_existente = None

    clave_web_nueva = _normalizar_clave_web(web_valor)
    clave_empresa_nueva = empresa_valor.lower()
    clave_correo_nueva = correo_valor.lower()

    for r in range(fila_inicio, ws.max_row + 1):
        val_n = ws.cell(row=r, column=1).value
        val_emp = ws.cell(row=r, column=2).value
        val_web = ws.cell(row=r, column=3).value
        val_enc = ws.cell(row=r, column=4).value
        val_cor = ws.cell(row=r, column=5).value

        if any(v is not None and str(v).strip() != "" for v in (val_n, val_emp, val_web, val_enc, val_cor)):
            ultima_fila_ocupada = r
            if isinstance(val_n, (int, float)):
                ultimo_correlativo = max(ultimo_correlativo, int(val_n))
            elif val_n is not None and str(val_n).strip().isdigit():
                ultimo_correlativo = max(ultimo_correlativo, int(str(val_n).strip()))

            emp_actual = str(val_emp or "").strip().lower()
            web_actual = _normalizar_clave_web(str(val_web or ""))
            cor_actual = str(val_cor or "").strip().lower()

            coincide_web = bool(clave_web_nueva and web_actual and web_actual == clave_web_nueva)
            coincide_correo = bool(clave_correo_nueva and cor_actual and cor_actual == clave_correo_nueva)
            coincide_empresa = bool(
                not clave_web_nueva and not clave_correo_nueva and clave_empresa_nueva and emp_actual == clave_empresa_nueva
            )

            if fila_existente is None and (coincide_web or coincide_correo or coincide_empresa):
                fila_existente = r

    if fila_existente is not None:
        val_n_act = ws.cell(row=fila_existente, column=1).value
        if isinstance(val_n_act, (int, float)):
            correlativo_final = int(val_n_act)
        elif val_n_act is not None and str(val_n_act).strip().isdigit():
            correlativo_final = int(str(val_n_act).strip())
        else:
            correlativo_final = ultimo_correlativo + 1

        ws.cell(row=fila_existente, column=1, value=correlativo_final).alignment = Alignment(horizontal="center")
        ws.cell(row=fila_existente, column=2, value=empresa_valor)
        ws.cell(row=fila_existente, column=3, value=web_valor)
        ws.cell(row=fila_existente, column=4, value=encargado_valor)
        ws.cell(row=fila_existente, column=5, value=correo_valor)
        ws.cell(row=fila_existente, column=6, value=fecha_valor).alignment = Alignment(horizontal="center")

        wb.save(ARCHIVO_CORREOS_EXCEL)
        return {
            "ok": True,
            "actualizado": True,
            "archivo": ARCHIVO_CORREOS_EXCEL,
            "correlativo": correlativo_final,
            "fila": fila_existente,
        }

    nuevo_correlativo = ultimo_correlativo + 1
    nueva_fila = ultima_fila_ocupada + 1

    ws.cell(row=nueva_fila, column=1, value=nuevo_correlativo).alignment = Alignment(horizontal="center")
    ws.cell(row=nueva_fila, column=2, value=empresa_valor)
    ws.cell(row=nueva_fila, column=3, value=web_valor)
    ws.cell(row=nueva_fila, column=4, value=encargado_valor)
    ws.cell(row=nueva_fila, column=5, value=correo_valor)
    ws.cell(row=nueva_fila, column=6, value=fecha_valor).alignment = Alignment(horizontal="center")

    wb.save(ARCHIVO_CORREOS_EXCEL)
    return {
        "ok": True,
        "actualizado": False,
        "archivo": ARCHIVO_CORREOS_EXCEL,
        "correlativo": nuevo_correlativo,
        "fila": nueva_fila,
    }


@app.route("/", methods=["GET"])
def inicio():
    return send_from_directory(CARPETA_BASE, "diagnostico.html")


@app.route("/api/diagnostico", methods=["POST"])
def api_diagnostico():
    datos = request.get_json(silent=True) or {}
    entrada = datos.get("dominio", "")
    dominio = limpiar_dominio(entrada)
    if not dominio:
        return jsonify({"error": "Dominio no válido"}), 400

    resultado = auditar_sitio(dominio)
    return jsonify(resultado)


@app.route("/api/exportar-word", methods=["POST"])
def api_exportar_word():
    datos = request.get_json(silent=True) or {}
    resultado = datos.get("resultado")
    institucion = datos.get("institucion", "")

    if not resultado or not resultado.get("dominio"):
        entrada = datos.get("dominio", "")
        dominio = limpiar_dominio(entrada)
        if not dominio:
            return jsonify({"error": "Datos de diagnóstico no válidos"}), 400
        resultado = auditar_sitio(dominio)

    dominio_limpio = limpiar_dominio(resultado["dominio"])
    nombre_archivo = f"Informe_Ejecutivo_{dominio_limpio.replace('.', '_')}_Ley_21719.docx"
    ruta_informe = os.path.join(CARPETA_INFORMES, nombre_archivo)

    generar_docx_informe(resultado, institucion=institucion, ruta_guardado=ruta_informe)
    threading.Thread(target=abrir_archivo_local, args=(ruta_informe,), daemon=True).start()

    return send_file(ruta_informe, mimetype='application/vnd.openxmlformats-officedocument.wordprocessingml.document', as_attachment=True, download_name='informe.docx')


@app.route("/api/correo", methods=["POST"])
def api_correo():
    datos = request.get_json(silent=True) or {}
    entrada = datos.get("dominio", "")
    institucion = datos.get("institucion", "")
    resultado_previo = datos.get("resultado")

    if resultado_previo and resultado_previo.get("dominio"):
        resultado = resultado_previo
    else:
        dominio = limpiar_dominio(entrada)
        if not dominio:
            return jsonify({"error": "Dominio no válido"}), 400
        resultado = auditar_sitio(dominio)

    correo = generar_correo_diagnostico(resultado, institucion=institucion)
    return jsonify({"resultado": resultado, "correo": correo})


@app.route("/api/registrar-correo-excel", methods=["POST"])
def api_registrar_correo_excel():
    datos = request.get_json(silent=True) or {}
    dominio = limpiar_dominio(datos.get("dominio", ""))
    empresa = (datos.get("empresa") or datos.get("titulo_sitio") or dominio).strip()
    web = (datos.get("web") or (f"https://{dominio}" if dominio else "")).strip()
    encargado = (datos.get("encargado") or "").strip()
    correo_raw = datos.get("correo")
    correo = correo_raw.strip() if isinstance(correo_raw, str) else ""
    fecha = (datos.get("fecha") or "").strip()

    if not empresa and not web and not correo:
        return jsonify({"error": "No hay datos suficientes para registrar en Excel"}), 400

    res = registrar_en_excel_correo(
        empresa=empresa,
        web=web,
        encargado=encargado,
        correo=correo,
        fecha=fecha,
    )
    return jsonify(res)


@app.route("/api/abrir-excel", methods=["POST"])
def api_abrir_excel():
    os.makedirs(CARPETA_INFORMES, exist_ok=True)
    if not os.path.exists(ARCHIVO_CORREOS_EXCEL):
        registrar_en_excel_correo(empresa="", web="", encargado="", correo="")
    threading.Thread(target=abrir_archivo_local, args=(ARCHIVO_CORREOS_EXCEL,), daemon=True).start()
    return jsonify({"ok": True, "archivo": ARCHIVO_CORREOS_EXCEL})


@app.route("/api/abrir-sitio", methods=["POST"])
def api_abrir_sitio():
    datos = request.get_json(silent=True) or {}
    entrada = (datos.get("dominio") or datos.get("url") or "").strip()
    dominio = limpiar_dominio(entrada)
    if not dominio:
        return jsonify({"error": "Dominio no válido"}), 400

    url_destino = entrada if re.match(r"^https?://", entrada, re.IGNORECASE) else f"https://{dominio}"
    threading.Thread(target=webbrowser.open, args=(url_destino,), kwargs={"new": 2}, daemon=True).start()
    return jsonify({"ok": True, "url": url_destino})


def _apagar_proceso():
    time.sleep(0.3)
    os._exit(0)


@app.route("/api/salir", methods=["POST"])
def api_salir():
    threading.Thread(target=_apagar_proceso, daemon=True).start()
    return jsonify({"status": "cerrando"})


def abrir_navegador():
    global _navegador_abierto
    time.sleep(1.2)
    with _navegador_lock:
        if not _navegador_abierto:
            _navegador_abierto = True
            webbrowser.open(URL_LOCAL)


if __name__ == "__main__":
    print(f"Servidor local Sistema Diagnóstico Ley 21.719 iniciado en {URL_LOCAL}")
    print(f"Carpeta de informes configurada en: {CARPETA_INFORMES}")
    print(f"Archivo Excel de correos configurado en: {ARCHIVO_CORREOS_EXCEL}")
    threading.Thread(target=abrir_navegador, daemon=True).start()
    app.run(host="127.0.0.1", port=5000, debug=False)
