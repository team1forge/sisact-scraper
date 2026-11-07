"""
sisactscraper.py
Entra solo al portal de distribuidores, espera a que aparezca la opción "SISACT Integrado", le hace
clic, pasa a la ventana de SISACT que se abre, hace clic en la imagen Ingresar y abre Reportes > Tabla
Planes. Por cada RUC de rucs_vacios.csv: elige Nro. RUC, lo busca, marca la primera fila de la ventana
de clientes, pulsa Seleccionar y guarda los datos del cliente en resultados_sisact.csv; si no hay datos
o SISACT da error, guarda el motivo en vacios_sisact.csv. Al terminar se queda ahí con el navegador
abierto. Si se vuelve a ejecutar, salta los RUC que ya están en cualquiera de los dos archivos.
Si SISACT responde con su página de error en un RUC, lo guarda como ERROR_SISACT y sigue con el siguiente.
Si el proceso cae sin poder hacer un RUC, cierra el navegador y lo repite todo desde ese RUC hasta 3 veces;
si en esas 3 no avanza, se detiene.
La pantalla de carga muestra el avance y su X detiene el proceso, que se retoma al volver a ejecutarlo.
Lo que muestra la consola queda también en sisactscraper.log.

Antes de ejecutarlo hay que conectar la VPN a mano. El script usa Edge en modo IE. El inicio de
sesión lo hace Windows con la credencial de su Administrador de credenciales: la contraseña NUNCA
va en este archivo.

Uso:
  python sisactscraper.py --guardar-password   # la primera vez y cada vez que cambie la contraseña
  python sisactscraper.py                      # al terminar, queda abierto hasta cerrar la pantalla de carga
  python sisactscraper.py --limite 3           # procesa solo los 3 siguientes RUC pendientes
"""
import argparse
import base64
import csv
import getpass
import http.client
import logging
import time
from collections import Counter
from pathlib import Path
from urllib.parse import urlparse

import sspi
import win32api
import win32com.client
import win32con
import win32cred
import win32event
import win32gui
import win32process
import winerror
from selenium import webdriver
from selenium.common.exceptions import WebDriverException
from selenium.webdriver.common.keys import Keys
from urllib3.exceptions import ReadTimeoutError

from pantalla_carga import HandlerPantalla, PantallaCarga, formato_miles, formato_tiempo

# ============================ CONFIG ============================
# IE solo usa la credencial guardada sin preguntar en la zona Intranet, y el driver solo controla
# ventanas de una misma zona. Los nombres cortos ya son Intranet. Ingresar salta a un servidor
# limwebsisactvNN.tim.com.pe, y por eso *.tim.com.pe tiene que estar en la zona Intranet de IE.
URL_PORTAL = "http://portaldistribuidores:1616/SitePages/inicio.aspx"
URL_SISACT = "http://intranetsisact/sisact/Index.aspx"   # a donde lleva la opción
URL_INICIO = "http://intranetsisact/sisact/Inicio.aspx"  # el menú de SISACT, a donde lleva Ingresar
TITULO_SISACT = "SISACT - Sistema de Activaciones"
# Dónde se comprueba la contraseña y para qué nombres de servidor la guarda Windows.
# limwebsisactv36 va aparte porque ya tenía su propia entrada, que tendría prioridad sobre *.tim.com.pe.
SITIOS = ((URL_PORTAL, ("portaldistribuidores.tim.com.pe", "portaldistribuidores")),
          (URL_SISACT, ("intranetsisact.tim.com.pe", "intranetsisact",
                        "limwebsisactv36.tim.com.pe", "*.tim.com.pe")))
USUARIO = "D79983538"
DOMINIO = "TIM"               # sin dominio, Windows presenta al usuario como una cuenta de este equipo
OPCION = "sisact integrado"   # en minúsculas y sin signos
RUTA_EDGE = r"C:\Program Files (x86)\Microsoft\Edge\Application\msedge.exe"   # aloja el modo IE
AVISO_CADA = 30               # segundos entre avisos mientras espera la opción
ESPERA_VENTANA = 20           # segundos esperando la ventana de SISACT en cada intento
INTENTOS = 3                  # veces que se intenta detectar la ventana de SISACT y encontrar Ingresar
ESPERA_CARGA = 40             # segundos esperando que cargue la ventana de SISACT
ID_INGRESAR = "imgIngresar"   # <input type="image"> de la pantalla de bienvenida de SISACT
ESPERA_INGRESAR = 20          # segundos por cada búsqueda de Ingresar y esperando el menú tras cada forma de pulsarlo
MENU_REPORTES = "reportes"    # textos del menú de SISACT, en minúsculas
ITEM_TABLA_PLANES = "tabla planes"
ARCHIVO_RUCS = Path(__file__).with_name("rucs_vacios.csv")
OPCION_BUSQUEDA = "Nro. RUC"  # texto de la opción en la lista Buscar por
ID_TIPO_BUSQUEDA = "ddlTipoBusqueda"
ID_BUSQUEDA = "txtBusPlanes"
ID_BUSCAR = "btnBuscar"
ESPERA_BUSQUEDA = 60          # segundos esperando la respuesta de la búsqueda
ID_CASILLA = "optSel"         # todas las casillas comparten id: getElementById da la de la primera fila
ID_SELECCIONAR = "cmdSeleccionar"
TITULO_VENTANA_CLIENTES = "Consulta por RUC"
ARCHIVO_RESULTADO = Path(__file__).with_name("resultados_sisact.csv")   # RUC con datos del cliente
ARCHIVO_VACIOS = Path(__file__).with_name("vacios_sisact.csv")          # RUC sin datos o con error de SISACT
ARCHIVO_LOG = Path(__file__).with_name("sisactscraper.log")   # lo mismo que muestra la consola, para revisarlo después
PAUSA_ENTRE_RUCS = 1         # segundos entre RUC, para no saturar SISACT
# Alertas que son una respuesta sobre el RUC y se guardan. Cualquier otra (por ejemplo, un servidor que
# no responde) detiene el recorrido sin guardar ese RUC, para retomarlo al volver a ejecutar.
ALERTAS_DE_DATOS = ("no existe", "no tiene privilegios", "superan la cantidad")
TEXTO_ERROR_SERVIDOR = "Server Error in"   # página de error de ASP.NET: SISACT falló con ese RUC
MAX_ERRORES_SEGUIDOS = 5      # tantos RUC seguidos con esa página ya parecen un fallo del nodo: se reinicia
REINTENTOS = 3                # veces que se reinicia el proceso si cae sin poder hacer un RUC; después se detiene
PAUSA_REINTENTO = 60          # segundos antes de reiniciar, por número de reintento: 60, 120, 180
NOMBRE_CANDADO = "sisactscraper_recorrido"   # evita dos copias a la vez, que duplicarían los RUC en el CSV
# Etiquetas de "Datos del Cliente", tal como las escribe SISACT
CAMPOS_CLIENTE = ("Razón Social", "Número de Acuerdo PCS", "Codigo Cliente", "Dirección Facturación", "Distrito",
                  "Provincia", "Contacto para Facturas", "Representante Legal", "RUC", "Contacto Cliente",
                  "Telefono Refernecia", "Fax", "Límite de Crédito", "Email", "Total Lineas Activas",
                  "Account Manager", "Fecha de Activación")
CAMPO_CORREO = "Envío de Recibo por Correo"
ID_CORREO = "dtLista__ctl0_chk_Correo"
COLUMNAS_RESULTADO = (*CAMPOS_CLIENTE, CAMPO_CORREO)
COLUMNAS_VACIOS = ("RUC", "estado", "detalle")
# ================================================================

FORMATO_LOG = "%(asctime)s | %(levelname)s | %(message)s"
logging.basicConfig(level=logging.INFO, format=FORMATO_LOG)
log = logging.getLogger("sisact")
pantalla = PantallaCarga("ROBOTO · SISACT")   # admite actualizar() aunque la ventana aún no esté abierta

# Sintaxis antigua a propósito: el portal carga en modo de documento de IE8.
JS_BUSCAR_OPCION = """
var buscado = arguments[0], todos = document.getElementsByTagName('*'), hallado = null;
for (var i = 0; i < todos.length; i++) {
  var el = todos[i], tag = el.tagName;
  if (tag == 'SCRIPT' || tag == 'STYLE' || tag == 'HEAD' || tag == 'TITLE') continue;
  var texto = (el.innerText || '') + ' ' + (el.getAttribute('title') || '') + ' ' + (el.getAttribute('alt') || '');
  texto = texto.toLowerCase().replace(/[^a-z0-9]+/g, ' ');
  if (texto.indexOf(buscado) >= 0 && el.offsetWidth > 0 && el.offsetHeight > 0
      && (hallado === null || hallado.contains(el))) {
    hallado = el;                      // el más interno de los que contienen el texto
  }
}
return hallado;
"""
JS_POR_ID = "return document.getElementById(arguments[0]);"
# Las opciones del menú de SISACT son capas <div id="HM_Item...">
JS_ITEM_MENU = """
var buscado = arguments[0], capas = document.getElementsByTagName('div');
for (var i = 0; i < capas.length; i++) {
  if (capas[i].id.indexOf('HM_Item') != 0) continue;
  var texto = (capas[i].innerText || '').replace(/^\\s+|\\s+$/g, '').replace(/\\s+/g, ' ').toLowerCase();
  if (texto == buscado) return capas[i];
}
return null;
"""
JS_EN_URL = "return location.href.toLowerCase().indexOf(arguments[0]) >= 0 ? document.body : null;"
JS_SELECCIONAR = """
var lista = arguments[0];
for (var i = 0; i < lista.options.length; i++) {
  if (lista.options[i].text == arguments[1]) {
    lista.selectedIndex = i;
    lista.fireEvent('onchange');
    return true;
  }
}
return false;
"""
# Cada dato está en una fila con tres celdas: etiqueta, ":" y valor.
JS_DATOS_CLIENTE = """
function limpio(t) { return (t || '').replace(/\\s+/g, ' ').replace(/^ | $/g, ''); }
var pares = [], celdas = document.getElementsByTagName('td');
for (var i = 0; i < celdas.length; i++) {
  if (celdas[i].className != 'Arial10b') continue;
  var valor = celdas[i], saltos = 0;
  while (valor && saltos < 2) {
    valor = valor.nextSibling;
    if (valor && valor.nodeType == 1) saltos++;
  }
  pares.push(limpio(celdas[i].innerText), valor ? limpio(valor.innerText) : '');
}
return pares;
"""
JS_TEXTO_PAGINA = "return (document.body.innerText || '').replace(/\\s+/g, ' ').replace(/^ | $/g, '');"
# El título de la página de error de ASP.NET es el mensaje de la excepción.
JS_ERROR_SERVIDOR = """
var texto = document.body ? (document.body.innerText || '') : '';
return texto.indexOf(arguments[0]) >= 0 ? (document.title || arguments[0]) : null;
"""
# Buscar recarga el frame: la marca distingue la respuesta nueva de la pantalla anterior.
JS_MARCAR = "document.body.setAttribute('xbusqueda', '1');"
JS_RECARGADA = "return !!document.body && document.readyState == 'complete' && !document.body.getAttribute('xbusqueda');"


# ------------------------ credenciales ------------------------
def _pedir_ntlm(conexion, ruta, token):
    conexion.request("GET", ruta, headers={"Authorization": "NTLM " + base64.b64encode(token).decode()})
    respuesta = conexion.getresponse()
    respuesta.read()                   # NTLM necesita seguir en la misma conexión
    return respuesta


def comprobar_contrasena(pwd, url):
    """Prueba la contraseña contra el sitio, con un solo intento. True si la acepta."""
    cliente = sspi.ClientAuth("NTLM", auth_info=(USUARIO, DOMINIO, pwd))
    destino = urlparse(url)
    conexion = http.client.HTTPConnection(destino.hostname, destino.port, timeout=30)
    try:
        _, salida = cliente.authorize(None)
        reto = _pedir_ntlm(conexion, destino.path, salida[0].Buffer)
        cabeceras = reto.headers.get_all("WWW-Authenticate") or []
        valor = next((c.split(" ", 1)[1] for c in cabeceras if c.upper().startswith("NTLM ")), None)
        if valor is None:
            raise RuntimeError(f"{destino.hostname} no ofreció NTLM (HTTP {reto.status}).")
        _, salida = cliente.authorize(base64.b64decode(valor))
        return _pedir_ntlm(conexion, destino.path, salida[0].Buffer).status != 401
    finally:
        conexion.close()


def guardar_credencial(pwd, servidores):
    """Guarda la credencial para que Windows inicie sesión solo en esos servidores."""
    for servidor in servidores:
        win32cred.CredWrite({
            "Type": win32cred.CRED_TYPE_DOMAIN_PASSWORD,
            "TargetName": servidor,
            "UserName": f"{DOMINIO}\\{USUARIO}",
            "CredentialBlob": pwd,
            "Persist": win32cred.CRED_PERSIST_ENTERPRISE,   # como las de Windows: otro valor solo oculta la anterior
        }, 0)


def guardar_password():
    pwd = getpass.getpass(f"Contraseña de {DOMINIO}\\{USUARIO} (no se mostrará): ")
    if not pwd:
        log.error("Contraseña vacía; no se guardó nada.")
        raise SystemExit(1)
    for url, servidores in SITIOS:
        if not comprobar_contrasena(pwd, url):
            log.error("%s rechazó la contraseña y no se guardó para ese sitio. Revísala antes de "
                      "reintentar: cada intento fallido cuenta para el bloqueo de la cuenta.", url)
            raise SystemExit(1)
        guardar_credencial(pwd, servidores)
        log.info("Contraseña aceptada y guardada en Windows para %s.", ", ".join(servidores))


# -------------------------- navegador --------------------------
def abrir_navegador():
    opts = webdriver.IeOptions()
    opts.attach_to_edge_chrome = True
    opts.edge_executable_path = RUTA_EDGE
    opts.ignore_protected_mode_settings = True
    opts.ignore_zoom_level = True
    opts.set_capability("pageLoadStrategy", "none")   # get() no se bloquea si Windows pide la contraseña
    return webdriver.Ie(options=opts)


def _buscar_en_frames(driver, js, valor):
    """Busca en el documento actual y en sus frames, también los anidados. Si encuentra el
    elemento, deja el driver en su frame para poder usarlo."""
    el = driver.execute_script(js, valor)
    if el is not None:
        return el
    for frame in driver.find_elements("css selector", "iframe, frame"):
        try:
            driver.switch_to.frame(frame)
        except Exception:
            continue
        el = _buscar_en_frames(driver, js, valor)
        if el is not None:
            return el
        driver.switch_to.parent_frame()
    return None


def buscar(driver, js, valor):
    """El elemento que encuentra el JavaScript, o None si aún no está o la página está cargando."""
    try:
        driver.switch_to.default_content()
        return _buscar_en_frames(driver, js, valor)
    except Exception:
        return None


def esperar_opcion(driver):
    """Espera sin límite de tiempo: el portal puede tardar."""
    inicio = aviso = time.time()
    while True:
        el = buscar(driver, JS_BUSCAR_OPCION, OPCION)
        if el is not None:
            return el
        if time.time() - aviso >= AVISO_CADA:
            aviso = time.time()
            log.info("Sigo esperando la opción (%d s). Si Windows pide la contraseña, la credencial "
                     "guardada no sirvió: ejecuta --guardar-password.", aviso - inicio)
        time.sleep(1)


def _pasar_a_sisact(driver, antes):
    """Pasa a la ventana nueva que ya está en SISACT. A veces aparece una ventana que desaparece
    enseguida, así que no basta con pasar a la primera que se abra. True si la encontró."""
    servidor = urlparse(URL_SISACT).hostname
    fin = time.time() + ESPERA_VENTANA
    while time.time() < fin:
        try:
            ventanas = [v for v in driver.window_handles if v not in antes]
        except Exception:
            ventanas = []
        for ventana in ventanas:
            try:
                driver.switch_to.window(ventana)
                if servidor in driver.execute_script("return location.href;").lower():
                    return True
            except Exception:
                pass                   # esa ventana ya no está o aún no carga
        time.sleep(0.5)
    return False


def _cerrar_ventanas_perdidas():
    """Cierra las ventanas de SISACT del Edge del driver que el driver no llegó a registrar: seguirían
    abiertas incluso después de cerrar el navegador. Las de otros navegadores no se tocan."""
    try:
        procesos = win32com.client.GetObject("winmgmts:").ExecQuery(
            "select ProcessId, CommandLine from Win32_Process where Name = 'msedge.exe'")
        edge_driver = {p.ProcessId for p in procesos if "\\Temp\\IEDriver-" in (p.CommandLine or "")}

        def revisar(ventana, _):
            if (TITULO_SISACT in win32gui.GetWindowText(ventana)
                    and win32process.GetWindowThreadProcessId(ventana)[1] in edge_driver):
                win32gui.PostMessage(ventana, win32con.WM_CLOSE, 0, 0)

        win32gui.EnumWindows(revisar, None)
    except Exception as e:             # solo es limpieza: no debe detener el recorrido
        log.info("No pude cerrar las ventanas perdidas (%s).", type(e).__name__)


def abrir_sisact(driver, el):
    """Pulsa la opción, que abre SISACT en una ventana nueva, y pasa a ella. A veces el driver no llega
    a registrar esa ventana y seguir esperando no sirve: cada intento vuelve a pulsar la opción. Tras
    INTENTOS fallidos entra por la dirección de SISACT en la ventana del portal, que sí controla."""
    portal = driver.current_window_handle
    antes = driver.window_handles
    for intento in range(1, INTENTOS + 1):
        pantalla.actualizar(detalle=f"Detectando la ventana: intento {intento} de {INTENTOS}")
        try:
            el.click()
        except WebDriverException as e:
            log.info("Clic normal falló (%s); pruebo por JavaScript.", type(e).__name__)
            driver.execute_script("arguments[0].click();", el)
        log.info("Clic hecho; espero la ventana de SISACT (intento %d de %d)...", intento, INTENTOS)
        if _pasar_a_sisact(driver, antes):
            return
        log.warning("El driver no detectó la ventana de SISACT (intento %d de %d).", intento, INTENTOS)
        driver.switch_to.window(portal)   # el foco del driver pudo quedar en una ventana que ya no existe
        _cerrar_ventanas_perdidas()
        el = esperar_opcion(driver)
    log.warning("Entro a SISACT por su dirección, sin ventana nueva.")
    driver.get(URL_SISACT)


def _esperar_carga(driver):
    """Espera a que la ventana actual termine de cargar una página. False si se agotó el tiempo."""
    fin = time.time() + ESPERA_CARGA
    while time.time() < fin:
        try:
            driver.switch_to.default_content()   # el estado de carga es el de la página, no el del frame
            if (driver.current_url.startswith("http")
                    and driver.execute_script("return document.readyState") == "complete"):
                return True
        except Exception:
            pass                       # la página está cargando
        time.sleep(1)
    return False


def _alerta_nativa(driver):
    """Si hay un alert() de JavaScript abierto, lo acepta y devuelve su texto; si no, None."""
    try:
        alerta = driver.switch_to.alert
        texto = alerta.text or "(sin texto)"
        alerta.accept()
        return texto
    except Exception:
        return None


def _esperar_elemento(driver, js, valor, espera=ESPERA_CARGA):
    """Busca hasta que aparezca el elemento. None si se agotó el tiempo."""
    fin = time.time() + espera
    el = buscar(driver, js, valor)
    while el is None and time.time() < fin:
        time.sleep(1)
        el = buscar(driver, js, valor)
    return el


def _esperar_menu(driver, antes, actual):
    """Espera a que el menú de SISACT aparezca en la ventana actual o en una que se abrió después, y
    deja el driver en ella. True si apareció. Que Ingresar desaparezca no basta: también desaparece
    mientras la página recarga o si el driver se quedó en una ventana equivocada."""
    fin = time.time() + ESPERA_INGRESAR
    while time.time() < fin:
        time.sleep(1)
        texto = _alerta_nativa(driver)
        if texto is not None:
            log.warning("Salió una alerta tras Ingresar: %r", texto)
        if buscar(driver, JS_ITEM_MENU, MENU_REPORTES) is not None:
            return True
        try:
            nuevas = [v for v in driver.window_handles if v not in antes]
        except Exception:
            continue                   # el navegador está ocupado
        for ventana in nuevas:
            try:
                driver.switch_to.window(ventana)
                if buscar(driver, JS_ITEM_MENU, MENU_REPORTES) is not None:
                    return True
            except Exception:
                pass                   # esa ventana ya no está o aún no carga
        if nuevas:
            try:
                driver.switch_to.window(actual)
            except Exception:
                pass                   # la ventana de Ingresar se cerró
    return False


# Ingresar es un <input type="image">: el servidor solo reconoce el clic si el formulario lleva sus
# coordenadas, así que el envío directo las agrega antes de enviarlo. IE en modo antiguo solo da nombre
# a los campos creados con la etiqueta completa; los modos nuevos no la aceptan.
JS_ENVIAR_INGRESAR = """
var boton = arguments[0], formulario = boton.form;
if (!formulario) return false;
function agregar(nombre) {
  var campo;
  try { campo = document.createElement('<input type="hidden" name="' + nombre + '">'); }
  catch (e) { campo = document.createElement('input'); campo.type = 'hidden'; campo.name = nombre; }
  campo.value = '1';
  formulario.appendChild(campo);
}
agregar(boton.name + '.x');
agregar(boton.name + '.y');
formulario.submit();
return true;
"""


def _clic_normal(driver, boton):
    boton.click()


def _clic_js(driver, boton):
    driver.execute_script("arguments[0].click();", boton)


def _tecla_enter(driver, boton):
    boton.send_keys(Keys.ENTER)


def _enviar_formulario(driver, boton):
    if not driver.execute_script(JS_ENVIAR_INGRESAR, boton):
        raise RuntimeError("Ingresar no está dentro de un formulario.")


# De la más parecida a una persona a la más directa
FORMAS_INGRESAR = (("clic normal", _clic_normal), ("clic por JavaScript", _clic_js),
                   ("tecla Enter", _tecla_enter), ("envío directo del formulario", _enviar_formulario))


def clic_ingresar(driver):
    """Busca la imagen Ingresar hasta INTENTOS veces y la pulsa de cada forma de FORMAS_INGRESAR hasta
    que aparezca el menú de SISACT. Solo pasa a la siguiente forma si Ingresar sigue ahí, para no
    enviarlo dos veces. True si apareció el menú."""
    boton = None
    for intento in range(1, INTENTOS + 1):
        pantalla.actualizar(detalle=f"Buscando Ingresar: intento {intento} de {INTENTOS}")
        boton = _esperar_elemento(driver, JS_POR_ID, ID_INGRESAR, ESPERA_INGRESAR)
        if boton is not None:
            break
        log.warning("No encontré la imagen Ingresar (intento %d de %d).", intento, INTENTOS)
    if boton is None:
        return False

    log.info("Imagen Ingresar encontrada.")
    antes = driver.window_handles
    actual = driver.current_window_handle
    for nombre, pulsar in FORMAS_INGRESAR:
        boton = buscar(driver, JS_POR_ID, ID_INGRESAR)   # buscar el menú cambia de frame
        if boton is None:
            log.warning("Ingresar desapareció, pero el menú de SISACT no llegó.")
            return False
        pantalla.actualizar(detalle=f"Ingresar: {nombre}")
        try:
            pulsar(driver, boton)
        except Exception as e:
            log.info("Ingresar: %s falló (%s).", nombre, type(e).__name__)
            continue
        log.info("Ingresar: %s hecho; espero el menú de SISACT...", nombre)
        if _esperar_menu(driver, antes, actual):
            log.info("Ingresar funcionó con: %s.", nombre)
            return True
        log.warning("Ingresar: con %s no apareció el menú en %d s.", nombre, ESPERA_INGRESAR)
    return False


def _pasar_a_ventana_viva(driver):
    """Deja el driver en la ventana más reciente que responda."""
    try:
        ventanas = driver.window_handles
    except WebDriverException:
        return
    for ventana in reversed(ventanas):
        try:
            driver.switch_to.window(ventana)
            driver.execute_script("return 1;")
            return
        except WebDriverException:
            pass                       # esa ventana ya no está


def entrar_directo(driver):
    """Abre el menú de SISACT por su dirección, sin pasar por Ingresar. Si la ventana actual ya no
    responde, lo intenta en otra. True si apareció el menú."""
    for intento in range(1, INTENTOS + 1):
        pantalla.actualizar(detalle=f"Entrando directo al menú: intento {intento} de {INTENTOS}")
        try:
            driver.get(URL_INICIO)
        except WebDriverException as e:
            log.warning("No pude abrir el menú en esta ventana (%s); pruebo en otra.", type(e).__name__)
            _pasar_a_ventana_viva(driver)
            continue
        if _esperar_elemento(driver, JS_ITEM_MENU, MENU_REPORTES) is not None:
            return True
        log.warning("El menú de SISACT no apareció (intento %d de %d).", intento, INTENTOS)
    return False


def _pagina_abierta(driver, ruta, antes):
    """True si la página de esa ruta cargó en un frame o en una ventana nueva, a la que pasa."""
    fin = time.time() + ESPERA_INGRESAR
    while time.time() < fin:
        time.sleep(1)
        try:
            nuevas = [v for v in driver.window_handles if v not in antes]
            if nuevas:
                driver.switch_to.window(nuevas[-1])
        except Exception:
            pass                       # el navegador está ocupado abriéndola
        if buscar(driver, JS_EN_URL, ruta) is not None:
            return True
    return False


def clic_tabla_planes(driver):
    """Abre el menú Reportes y hace clic en Tabla Planes. True si su página llegó a cargar.
    Usa JavaScript porque el ratón simulado falla en este menú (MoveTargetOutOfBounds)."""
    menu = _esperar_elemento(driver, JS_ITEM_MENU, MENU_REPORTES)
    if menu is None:
        log.warning("No encontré el menú Reportes en %s.", driver.current_url)
        return False
    item = buscar(driver, JS_ITEM_MENU, ITEM_TABLA_PLANES)
    enlace = item and driver.execute_script("return arguments[0].getAttribute('linkText');", item)
    if not enlace:
        log.warning("No encontré la opción Tabla Planes dentro del menú Reportes.")
        return False
    ruta = urlparse(enlace.strip()).path.lower()
    antes = driver.window_handles
    driver.execute_script("arguments[0].fireEvent('onmouseover'); arguments[1].fireEvent('onmouseover');"
                          "arguments[1].click();", menu, item)
    log.info("Tabla Planes: clic hecho; espero su página...")
    return _pagina_abierta(driver, ruta, antes)


def leer_rucs():
    """Los RUC del CSV de entrada, en orden."""
    with open(ARCHIVO_RUCS, encoding="utf-8-sig", newline="") as f:
        return [fila["ruc"].strip() for fila in csv.DictReader(f) if fila["ruc"].strip()]


def _leer_filas(archivo):
    """Las filas de un CSV de salida, o ninguna si aún no existe."""
    if not archivo.exists():
        return []
    with open(archivo, encoding="utf-8-sig", newline="") as f:
        return list(csv.DictReader(f))


def rucs_guardados():
    """Los RUC que ya están en cualquiera de los dos CSV de salida: son el checkpoint."""
    return {fila["RUC"] for archivo in (ARCHIVO_RESULTADO, ARCHIVO_VACIOS) for fila in _leer_filas(archivo)}


def contar_estados():
    """Cuántos RUC hay guardados, por estado."""
    estados = Counter({"OK": len(_leer_filas(ARCHIVO_RESULTADO))})
    estados.update(fila["estado"] for fila in _leer_filas(ARCHIVO_VACIOS))
    return estados


def guardar_fila(fila):
    """Agrega la fila al CSV que le toca según su estado y lo cierra, para no perderla si algo falla después."""
    archivo, columnas = ((ARCHIVO_RESULTADO, COLUMNAS_RESULTADO) if fila["estado"] == "OK"
                         else (ARCHIVO_VACIOS, COLUMNAS_VACIOS))
    nuevo = not archivo.exists()
    with open(archivo, "a", encoding="utf-8-sig" if nuevo else "utf-8", newline="") as f:
        escritor = csv.DictWriter(f, columnas, extrasaction="ignore")
        if nuevo:
            escritor.writeheader()
        escritor.writerow(fila)


class ErrorServidor(Exception):
    """SISACT respondió con su página de error en vez de la ficha del cliente."""


def _comprobar_error_servidor(driver):
    """Lanza ErrorServidor si algún frame muestra la página de error de SISACT."""
    mensaje = buscar(driver, JS_ERROR_SERVIDOR, TEXTO_ERROR_SERVIDOR)
    if mensaje is not None:
        raise ErrorServidor(mensaje)


def buscar_ruc(driver, ruc):
    """En Tabla Planes: elige Nro. RUC, escribe el número y pulsa Buscar. Devuelve cómo respondió SISACT:
    ("ventana", "") si abrió la ventana de clientes (el driver pasa a ella), ("pagina", "") si solo
    recargó o ("alerta", texto) si salió una alerta. Lanza ErrorServidor si salió la página de error
    de SISACT y RuntimeError si no pudo saberlo."""
    lista = _esperar_elemento(driver, JS_POR_ID, ID_TIPO_BUSQUEDA)
    if lista is None:
        raise RuntimeError(f"No encontré la lista Buscar por (id={ID_TIPO_BUSQUEDA}).")
    if not driver.execute_script(JS_SELECCIONAR, lista, OPCION_BUSQUEDA):
        raise RuntimeError(f"La lista Buscar por no tiene la opción {OPCION_BUSQUEDA}.")
    campo = _esperar_elemento(driver, JS_POR_ID, ID_BUSQUEDA)
    boton = _esperar_elemento(driver, JS_POR_ID, ID_BUSCAR)
    if campo is None or boton is None:
        raise RuntimeError("No encontré el campo de búsqueda o el botón Buscar.")
    driver.execute_script("arguments[0].value = '';", campo)
    campo.send_keys(ruc)
    if driver.execute_script("return arguments[0].value;", campo) != ruc:
        raise RuntimeError(f"El campo no quedó con el RUC {ruc}; no pulso Buscar.")

    antes = driver.window_handles
    driver.execute_script(JS_MARCAR)
    try:
        boton.click()
    except WebDriverException as e:
        log.info("Buscar: clic normal falló (%s); pruebo por JavaScript.", type(e).__name__)
        driver.execute_script("arguments[0].click();", boton)

    fin = time.time() + ESPERA_BUSQUEDA
    while time.time() < fin:
        time.sleep(0.5)
        texto = _alerta_nativa(driver)
        if texto is not None:
            return "alerta", texto
        try:
            nuevas = [v for v in driver.window_handles if v not in antes]
            if nuevas:
                driver.switch_to.window(nuevas[-1])
                _esperar_carga(driver)
                return "ventana", ""
        except Exception:
            pass                       # el navegador está ocupado abriéndola
        if buscar(driver, JS_POR_ID, ID_BUSCAR) is None:
            _comprobar_error_servidor(driver)
            continue                   # el frame está recargando
        try:
            if driver.execute_script(JS_RECARGADA):
                return "pagina", ""
        except Exception:
            pass                       # el frame está recargando
    raise RuntimeError(f"SISACT no respondió la búsqueda del RUC {ruc} en {ESPERA_BUSQUEDA} s.")


def seleccionar_primera_fila(driver, principal):
    """En la ventana de clientes: marca la primera fila y pulsa Seleccionar. Esa ventana se cierra y
    SISACT recarga con el resultado; el driver vuelve a la principal. Devuelve el texto de la alerta
    si salió una, o None si cargó. Lanza ErrorServidor si salió la página de error de SISACT y
    RuntimeError si no pudo completarlo."""
    casilla = buscar(driver, JS_POR_ID, ID_CASILLA)
    casilla.click()
    if not driver.execute_script("return arguments[0].checked;", casilla):
        driver.execute_script("arguments[0].click();", casilla)
    if not driver.execute_script("return arguments[0].checked;", casilla):
        raise RuntimeError("La casilla de la primera fila no quedó marcada; no pulso Seleccionar.")
    boton = buscar(driver, JS_POR_ID, ID_SELECCIONAR)
    if boton is None:
        raise RuntimeError(f"No encontré el botón Seleccionar (id={ID_SELECCIONAR}).")

    ventana = driver.current_window_handle
    try:
        boton.click()
    except WebDriverException as e:
        log.info("Seleccionar: el clic devolvió %s; compruebo si la ventana se cerró.", type(e).__name__)

    fin = time.time() + ESPERA_BUSQUEDA
    while time.time() < fin:
        time.sleep(0.5)
        texto = _alerta_nativa(driver)
        if texto is not None:
            return texto
        try:
            if ventana not in driver.window_handles:
                break
        except Exception:
            pass                       # el navegador está ocupado
    else:
        raise RuntimeError(f"La ventana de clientes no se cerró en {ESPERA_BUSQUEDA} s.")

    driver.switch_to.window(principal)
    fin = time.time() + ESPERA_BUSQUEDA
    while time.time() < fin:
        time.sleep(0.5)
        texto = _alerta_nativa(driver)
        if texto is not None:
            return texto
        if buscar(driver, JS_POR_ID, ID_BUSCAR) is None:
            _comprobar_error_servidor(driver)
            continue                   # el frame está recargando
        try:
            if driver.execute_script(JS_RECARGADA):
                return None
        except Exception:
            pass                       # el frame está recargando
    raise RuntimeError(f"SISACT no terminó de cargar el resultado en {ESPERA_BUSQUEDA} s.")


def _cerrar_ventana_clientes(driver, principal, base):
    """Cierra la ventana de clientes si sigue abierta y vuelve a la principal."""
    for ventana in driver.window_handles:
        if ventana not in base:
            driver.switch_to.window(ventana)
            driver.close()
    driver.switch_to.window(principal)


def extraer_datos(driver):
    """Los datos del cliente que muestra la página, por etiqueta."""
    if buscar(driver, JS_POR_ID, ID_BUSCAR) is None:
        raise RuntimeError("No encontré la página de Tabla Planes para leer los datos.")
    pares = driver.execute_script(JS_DATOS_CLIENTE)
    datos = dict(zip(pares[0::2], pares[1::2]))
    correo = driver.execute_script(JS_POR_ID, ID_CORREO)
    if correo is not None:
        datos[CAMPO_CORREO] = "SI" if driver.execute_script("return arguments[0].checked;", correo) else "NO"
    return datos


def _fila_de_alerta(ruc, texto):
    """La fila para una alerta sobre el RUC. Si la alerta es de otro tipo, detiene el recorrido."""
    if not any(a in texto.lower() for a in ALERTAS_DE_DATOS):
        raise RuntimeError(f"Alerta inesperada con el RUC {ruc}: {texto!r}")
    return {"RUC": ruc, "estado": "ALERTA", "detalle": texto}


def procesar_ruc(driver, ruc, principal, base):
    """Busca el RUC y devuelve su fila para el CSV. Lanza ErrorServidor si salió la página de error de
    SISACT y RuntimeError si algo inesperado impide saberlo."""
    como, texto = buscar_ruc(driver, ruc)
    if como == "alerta":
        return _fila_de_alerta(ruc, texto)
    if como == "ventana":
        if buscar(driver, JS_POR_ID, ID_CASILLA) is None:
            # Sin filas: SISACT explica el motivo en la ventana, por ejemplo un error al obtener las cuentas
            mensaje = driver.execute_script(JS_TEXTO_PAGINA).replace(TITULO_VENTANA_CLIENTES, "", 1).strip()
            if not mensaje:
                raise RuntimeError(f"La ventana de clientes del RUC {ruc} no trae filas ni mensaje.")
            _cerrar_ventana_clientes(driver, principal, base)
            return {"RUC": ruc, "estado": "SIN_DATOS", "detalle": mensaje[:300]}
        texto = seleccionar_primera_fila(driver, principal)
        if texto is not None:
            fila = _fila_de_alerta(ruc, texto)
            _cerrar_ventana_clientes(driver, principal, base)
            return fila
    datos = extraer_datos(driver)
    if datos.get("RUC") == ruc:
        return {**datos, "estado": "OK", "detalle": ""}
    if como == "pagina":
        return {"RUC": ruc, "estado": "SIN_DATOS", "detalle": "SISACT no mostró datos del cliente"}
    raise RuntimeError(f"La ficha cargada no es del RUC {ruc}: dice {datos.get('RUC')!r}.")


def procesar_rucs(driver, limite, contadores):
    """Procesa los RUC pendientes y guarda cada uno al terminarlo. Un error inesperado detiene el
    recorrido sin guardar ese RUC, así que al reiniciar el proceso se continúa desde él.
    contadores lleva los RUC guardados en esta ejecución, por estado, y se actualiza aquí.
    Los RUC con la página de error de SISACT se guardan cuando el siguiente responde bien: si fallan
    muchos seguidos puede ser el nodo, y entonces se detiene sin guardarlos para repetirlos."""
    guardados = rucs_guardados()
    rucs = leer_rucs()
    pendientes = [r for r in rucs if r not in guardados]
    hechos = len(rucs) - len(pendientes)
    if limite is not None:
        pendientes = pendientes[:limite]
    log.info("%d RUC ya guardados; proceso %d.", len(guardados), len(pendientes))
    pantalla.actualizar(fase="Extrayendo datos del cliente", hechos=hechos, total=len(rucs))
    principal = driver.current_window_handle
    base = driver.window_handles
    con_error = []                     # filas con error de servidor que aún no se han guardado

    def guardar(fila):
        nonlocal hechos
        guardar_fila(fila)
        hechos += 1
        contadores[fila["estado"]] = contadores.get(fila["estado"], 0) + 1
        pantalla.actualizar(hechos=hechos, contadores=dict(contadores))   # copia: la lee el hilo de la ventana

    for n, ruc in enumerate(pendientes, 1):
        time.sleep(PAUSA_ENTRE_RUCS)
        pantalla.actualizar(detalle=f"RUC {ruc}")
        try:
            fila = procesar_ruc(driver, ruc, principal, base)
        except ErrorServidor as e:
            log.warning("[%d/%d] RUC %s: página de error de SISACT: %s", n, len(pendientes), ruc, e)
            con_error.append({"RUC": ruc, "estado": "ERROR_SISACT", "detalle": str(e)})
            if len(con_error) >= MAX_ERRORES_SEGUIDOS:
                raise RuntimeError(f"{len(con_error)} RUC seguidos con error de SISACT; puede ser el nodo. "
                                   "No los guardé: se repiten al reiniciar.") from e
            if not clic_tabla_planes(driver):
                raise RuntimeError("No pude volver a Tabla Planes tras el error de SISACT.") from e
            continue
        for anterior in con_error:
            guardar(anterior)
        con_error.clear()
        guardar(fila)
        log.info("[%d/%d] RUC %s: %s %s", n, len(pendientes), ruc, fila["estado"], fila["detalle"])
    for anterior in con_error:         # al final de la lista no hay un siguiente que confirme
        guardar(anterior)
    log.info("Terminé los %d RUC. Con datos en %s; el resto en %s.",
             len(pendientes), ARCHIVO_RESULTADO.name, ARCHIVO_VACIOS.name)


def recorrer(driver, limite, contadores):
    """Del portal a Tabla Planes y, de ahí, los RUC. Lanza RuntimeError si un paso no se completa."""
    pantalla.actualizar(fase="Esperando el portal", detalle="Buscando la opción SISACT Integrado")
    el = esperar_opcion(driver)
    log.info("Opción encontrada: %r en %s", (el.text or OPCION).strip(), driver.current_url)
    pantalla.actualizar(fase="Abriendo SISACT", detalle="")
    abrir_sisact(driver, el)
    if _esperar_carga(driver):
        log.info("SISACT abierto: %s | %s", driver.title, driver.current_url)
    pantalla.actualizar(fase="Entrando a SISACT")
    if not clic_ingresar(driver):      # Ingresar no tiene vínculo propio: envía un formulario que lleva al menú
        log.warning("Ingresar no abrió el menú; entro directo por su dirección.")
        if not entrar_directo(driver):
            raise RuntimeError("No pude abrir el menú de SISACT ni con Ingresar ni por su dirección.")
    _esperar_carga(driver)
    log.info("Menú de SISACT abierto: %s | %s", driver.title, driver.current_url)
    pantalla.actualizar(fase="Abriendo Tabla Planes", detalle="")
    if not clic_tabla_planes(driver):
        raise RuntimeError("No se abrió Tabla Planes; revisa el navegador.")
    log.info("Tabla Planes abierta.")
    procesar_rucs(driver, limite, contadores)


def quedarse_ahi(driver):
    """Mantiene el navegador abierto hasta que lo cierren: al terminar el script, se cerraría."""
    while True:
        time.sleep(5)
        try:
            if not driver.window_handles:
                log.info("Termino: ya no quedan ventanas abiertas.")
                return
        except ReadTimeoutError:
            continue                   # el navegador está ocupado, pero sigue abierto
        except Exception as e:
            log.info("Termino: el navegador ya no responde (%s: %s).", type(e).__name__, str(e)[:150])
            return


def resumen_de_parada(motivo):
    """Cambia la pantalla de carga por el resumen de lo guardado y espera a que lo acepten.
    Mientras tanto el navegador sigue abierto para poder ver qué pasó."""
    estados = contar_estados()
    pantalla.mostrar_resumen(
        "Proceso detenido",
        [(formato_miles(sum(estados.values())), f"de {formato_miles(len(leer_rucs()))} RUC guardados"),
         (formato_tiempo(time.time() - pantalla.inicio), "tiempo de trabajo")],
        [(estado, formato_miles(n)) for estado, n in estados.items()],
        f"{motivo}\n\nAl volver a ejecutarlo se retoma desde el último RUC guardado. Aceptar cierra el navegador.")


def cerrar_navegador(driver):
    """Cierra el navegador y su driver. Si ya no responde, sigue adelante: no debe detener nada."""
    if driver is None:
        return
    try:
        driver.quit()
        log.info("Navegador cerrado.")
"""
sisactscraper.py
Entra solo al portal de distribuidores, espera a que aparezca la opción "SISACT Integrado", le hace
clic, pasa a la ventana de SISACT que se abre, hace clic en la imagen Ingresar y abre Reportes > Tabla
Planes. Por cada RUC de rucs_vacios.csv: elige Nro. RUC, lo busca, marca la primera fila de la ventana
de clientes, pulsa Seleccionar y guarda los datos del cliente en resultados_sisact.csv; si no hay datos
o SISACT da error, guarda el motivo en vacios_sisact.csv. Al terminar se queda ahí con el navegador
abierto. Si se vuelve a ejecutar, salta los RUC que ya están en cualquiera de los dos archivos.
Si SISACT responde con su página de error en un RUC, lo guarda como ERROR_SISACT y sigue con el siguiente.
Si el proceso cae sin poder hacer un RUC, cierra el navegador y lo repite todo desde ese RUC hasta 3 veces;
si en esas 3 no avanza, se detiene.
La pantalla de carga muestra el avance y su X detiene el proceso, que se retoma al volver a ejecutarlo.
Lo que muestra la consola queda también en sisactscraper.log.

Antes de ejecutarlo hay que conectar la VPN a mano. El script usa Edge en modo IE. El inicio de
sesión lo hace Windows con la credencial de su Administrador de credenciales: la contraseña NUNCA
va en este archivo.

Uso:
  python sisactscraper.py --guardar-password   # la primera vez y cada vez que cambie la contraseña
  python sisactscraper.py                      # al terminar, queda abierto hasta cerrar la pantalla de carga
  python sisactscraper.py --limite 3           # procesa solo los 3 siguientes RUC pendientes
"""
import argparse
import base64
import csv
import getpass
import http.client
import logging
import time
from collections import Counter
from pathlib import Path
from urllib.parse import urlparse

import sspi
import win32api
import win32com.client
import win32con
import win32cred
import win32event
import win32gui
import win32process
import winerror
from selenium import webdriver
from selenium.common.exceptions import WebDriverException
from selenium.webdriver.common.keys import Keys
from urllib3.exceptions import ReadTimeoutError

from pantalla_carga import HandlerPantalla, PantallaCarga, formato_miles, formato_tiempo

# ============================ CONFIG ============================
# IE solo usa la credencial guardada sin preguntar en la zona Intranet, y el driver solo controla
# ventanas de una misma zona. Los nombres cortos ya son Intranet. Ingresar salta a un servidor
# limwebsisactvNN.tim.com.pe, y por eso *.tim.com.pe tiene que estar en la zona Intranet de IE.
URL_PORTAL = "http://portaldistribuidores:1616/SitePages/inicio.aspx"
URL_SISACT = "http://intranetsisact/sisact/Index.aspx"   # a donde lleva la opción
URL_INICIO = "http://intranetsisact/sisact/Inicio.aspx"  # el menú de SISACT, a donde lleva Ingresar
TITULO_SISACT = "SISACT - Sistema de Activaciones"
# Dónde se comprueba la contraseña y para qué nombres de servidor la guarda Windows.
# limwebsisactv36 va aparte porque ya tenía su propia entrada, que tendría prioridad sobre *.tim.com.pe.
SITIOS = ((URL_PORTAL, ("portaldistribuidores.tim.com.pe", "portaldistribuidores")),
          (URL_SISACT, ("intranetsisact.tim.com.pe", "intranetsisact",
                        "limwebsisactv36.tim.com.pe", "*.tim.com.pe")))
USUARIO = "D79983538"
DOMINIO = "TIM"               # sin dominio, Windows presenta al usuario como una cuenta de este equipo
OPCION = "sisact integrado"   # en minúsculas y sin signos
RUTA_EDGE = r"C:\Program Files (x86)\Microsoft\Edge\Application\msedge.exe"   # aloja el modo IE
AVISO_CADA = 30               # segundos entre avisos mientras espera la opción
ESPERA_VENTANA = 20           # segundos esperando la ventana de SISACT en cada intento
INTENTOS = 3                  # veces que se intenta detectar la ventana de SISACT y encontrar Ingresar
ESPERA_CARGA = 40             # segundos esperando que cargue la ventana de SISACT
ID_INGRESAR = "imgIngresar"   # <input type="image"> de la pantalla de bienvenida de SISACT
ESPERA_INGRESAR = 20          # segundos por cada búsqueda de Ingresar y esperando el menú tras cada forma de pulsarlo
MENU_REPORTES = "reportes"    # textos del menú de SISACT, en minúsculas
ITEM_TABLA_PLANES = "tabla planes"
ARCHIVO_RUCS = Path(__file__).with_name("rucs_vacios.csv")
OPCION_BUSQUEDA = "Nro. RUC"  # texto de la opción en la lista Buscar por
ID_TIPO_BUSQUEDA = "ddlTipoBusqueda"
ID_BUSQUEDA = "txtBusPlanes"
ID_BUSCAR = "btnBuscar"
ESPERA_BUSQUEDA = 60          # segundos esperando la respuesta de la búsqueda
ID_CASILLA = "optSel"         # todas las casillas comparten id: getElementById da la de la primera fila
ID_SELECCIONAR = "cmdSeleccionar"
TITULO_VENTANA_CLIENTES = "Consulta por RUC"
ARCHIVO_RESULTADO = Path(__file__).with_name("resultados_sisact.csv")   # RUC con datos del cliente
ARCHIVO_VACIOS = Path(__file__).with_name("vacios_sisact.csv")          # RUC sin datos o con error de SISACT
ARCHIVO_LOG = Path(__file__).with_name("sisactscraper.log")   # lo mismo que muestra la consola, para revisarlo después
PAUSA_ENTRE_RUCS = 1         # segundos entre RUC, para no saturar SISACT
# Alertas que son una respuesta sobre el RUC y se guardan. Cualquier otra (por ejemplo, un servidor que
# no responde) detiene el recorrido sin guardar ese RUC, para retomarlo al volver a ejecutar.
ALERTAS_DE_DATOS = ("no existe", "no tiene privilegios", "superan la cantidad")
TEXTO_ERROR_SERVIDOR = "Server Error in"   # página de error de ASP.NET: SISACT falló con ese RUC
MAX_ERRORES_SEGUIDOS = 5      # tantos RUC seguidos con esa página ya parecen un fallo del nodo: se reinicia
REINTENTOS = 3                # veces que se reinicia el proceso si cae sin poder hacer un RUC; después se detiene
PAUSA_REINTENTO = 60          # segundos antes de reiniciar, por número de reintento: 60, 120, 180
NOMBRE_CANDADO = "sisactscraper_recorrido"   # evita dos copias a la vez, que duplicarían los RUC en el CSV
# Etiquetas de "Datos del Cliente", tal como las escribe SISACT
CAMPOS_CLIENTE = ("Razón Social", "Número de Acuerdo PCS", "Codigo Cliente", "Dirección Facturación", "Distrito",
                  "Provincia", "Contacto para Facturas", "Representante Legal", "RUC", "Contacto Cliente",
                  "Telefono Refernecia", "Fax", "Límite de Crédito", "Email", "Total Lineas Activas",
                  "Account Manager", "Fecha de Activación")
CAMPO_CORREO = "Envío de Recibo por Correo"
ID_CORREO = "dtLista__ctl0_chk_Correo"
COLUMNAS_RESULTADO = (*CAMPOS_CLIENTE, CAMPO_CORREO)
COLUMNAS_VACIOS = ("RUC", "estado", "detalle")
# ================================================================

FORMATO_LOG = "%(asctime)s | %(levelname)s | %(message)s"
logging.basicConfig(level=logging.INFO, format=FORMATO_LOG)
log = logging.getLogger("sisact")
pantalla = PantallaCarga("ROBOTO · SISACT")   # admite actualizar() aunque la ventana aún no esté abierta

# Sintaxis antigua a propósito: el portal carga en modo de documento de IE8.
JS_BUSCAR_OPCION = """
var buscado = arguments[0], todos = document.getElementsByTagName('*'), hallado = null;
for (var i = 0; i < todos.length; i++) {
  var el = todos[i], tag = el.tagName;
  if (tag == 'SCRIPT' || tag == 'STYLE' || tag == 'HEAD' || tag == 'TITLE') continue;
  var texto = (el.innerText || '') + ' ' + (el.getAttribute('title') || '') + ' ' + (el.getAttribute('alt') || '');
  texto = texto.toLowerCase().replace(/[^a-z0-9]+/g, ' ');
  if (texto.indexOf(buscado) >= 0 && el.offsetWidth > 0 && el.offsetHeight > 0
      && (hallado === null || hallado.contains(el))) {
    hallado = el;                      // el más interno de los que contienen el texto
  }
}
return hallado;
"""
JS_POR_ID = "return document.getElementById(arguments[0]);"
# Las opciones del menú de SISACT son capas <div id="HM_Item...">
JS_ITEM_MENU = """
var buscado = arguments[0], capas = document.getElementsByTagName('div');
for (var i = 0; i < capas.length; i++) {
  if (capas[i].id.indexOf('HM_Item') != 0) continue;
  var texto = (capas[i].innerText || '').replace(/^\\s+|\\s+$/g, '').replace(/\\s+/g, ' ').toLowerCase();
  if (texto == buscado) return capas[i];
}
return null;
"""
JS_EN_URL = "return location.href.toLowerCase().indexOf(arguments[0]) >= 0 ? document.body : null;"
JS_SELECCIONAR = """
var lista = arguments[0];
for (var i = 0; i < lista.options.length; i++) {
  if (lista.options[i].text == arguments[1]) {
    lista.selectedIndex = i;
    lista.fireEvent('onchange');
    return true;
  }
}
return false;
"""
# Cada dato está en una fila con tres celdas: etiqueta, ":" y valor.
JS_DATOS_CLIENTE = """
function limpio(t) { return (t || '').replace(/\\s+/g, ' ').replace(/^ | $/g, ''); }
var pares = [], celdas = document.getElementsByTagName('td');
for (var i = 0; i < celdas.length; i++) {
  if (celdas[i].className != 'Arial10b') continue;
  var valor = celdas[i], saltos = 0;
  while (valor && saltos < 2) {
    valor = valor.nextSibling;
    if (valor && valor.nodeType == 1) saltos++;
  }
  pares.push(limpio(celdas[i].innerText), valor ? limpio(valor.innerText) : '');
}
return pares;
"""
JS_TEXTO_PAGINA = "return (document.body.innerText || '').replace(/\\s+/g, ' ').replace(/^ | $/g, '');"
# El título de la página de error de ASP.NET es el mensaje de la excepción.
JS_ERROR_SERVIDOR = """
var texto = document.body ? (document.body.innerText || '') : '';
return texto.indexOf(arguments[0]) >= 0 ? (document.title || arguments[0]) : null;
"""
# Buscar recarga el frame: la marca distingue la respuesta nueva de la pantalla anterior.
JS_MARCAR = "document.body.setAttribute('xbusqueda', '1');"
JS_RECARGADA = "return !!document.body && document.readyState == 'complete' && !document.body.getAttribute('xbusqueda');"


# ------------------------ credenciales ------------------------
def _pedir_ntlm(conexion, ruta, token):
    conexion.request("GET", ruta, headers={"Authorization": "NTLM " + base64.b64encode(token).decode()})
    respuesta = conexion.getresponse()
    respuesta.read()                   # NTLM necesita seguir en la misma conexión
    return respuesta


def comprobar_contrasena(pwd, url):
    """Prueba la contraseña contra el sitio, con un solo intento. True si la acepta."""
    cliente = sspi.ClientAuth("NTLM", auth_info=(USUARIO, DOMINIO, pwd))
    destino = urlparse(url)
    conexion = http.client.HTTPConnection(destino.hostname, destino.port, timeout=30)
    try:
        _, salida = cliente.authorize(None)
        reto = _pedir_ntlm(conexion, destino.path, salida[0].Buffer)
        cabeceras = reto.headers.get_all("WWW-Authenticate") or []
        valor = next((c.split(" ", 1)[1] for c in cabeceras if c.upper().startswith("NTLM ")), None)
        if valor is None:
            raise RuntimeError(f"{destino.hostname} no ofreció NTLM (HTTP {reto.status}).")
        _, salida = cliente.authorize(base64.b64decode(valor))
        return _pedir_ntlm(conexion, destino.path, salida[0].Buffer).status != 401
    finally:
        conexion.close()


def guardar_credencial(pwd, servidores):
    """Guarda la credencial para que Windows inicie sesión solo en esos servidores."""
    for servidor in servidores:
        win32cred.CredWrite({
            "Type": win32cred.CRED_TYPE_DOMAIN_PASSWORD,
            "TargetName": servidor,
            "UserName": f"{DOMINIO}\\{USUARIO}",
            "CredentialBlob": pwd,
            "Persist": win32cred.CRED_PERSIST_ENTERPRISE,   # como las de Windows: otro valor solo oculta la anterior
        }, 0)


def guardar_password():
    pwd = getpass.getpass(f"Contraseña de {DOMINIO}\\{USUARIO} (no se mostrará): ")
    if not pwd:
        log.error("Contraseña vacía; no se guardó nada.")
        raise SystemExit(1)
    for url, servidores in SITIOS:
        if not comprobar_contrasena(pwd, url):
            log.error("%s rechazó la contraseña y no se guardó para ese sitio. Revísala antes de "
                      "reintentar: cada intento fallido cuenta para el bloqueo de la cuenta.", url)
            raise SystemExit(1)
        guardar_credencial(pwd, servidores)
        log.info("Contraseña aceptada y guardada en Windows para %s.", ", ".join(servidores))


# -------------------------- navegador --------------------------
def abrir_navegador():
    opts = webdriver.IeOptions()
    opts.attach_to_edge_chrome = True
    opts.edge_executable_path = RUTA_EDGE
    opts.ignore_protected_mode_settings = True
    opts.ignore_zoom_level = True
    opts.set_capability("pageLoadStrategy", "none")   # get() no se bloquea si Windows pide la contraseña
    return webdriver.Ie(options=opts)


def _buscar_en_frames(driver, js, valor):
    """Busca en el documento actual y en sus frames, también los anidados. Si encuentra el
    elemento, deja el driver en su frame para poder usarlo."""
    el = driver.execute_script(js, valor)
    if el is not None:
        return el
    for frame in driver.find_elements("css selector", "iframe, frame"):
        try:
            driver.switch_to.frame(frame)
        except Exception:
            continue
        el = _buscar_en_frames(driver, js, valor)
        if el is not None:
            return el
        driver.switch_to.parent_frame()
    return None


def buscar(driver, js, valor):
    """El elemento que encuentra el JavaScript, o None si aún no está o la página está cargando."""
    try:
        driver.switch_to.default_content()
        return _buscar_en_frames(driver, js, valor)
    except Exception:
        return None


def esperar_opcion(driver):
    """Espera sin límite de tiempo: el portal puede tardar."""
    inicio = aviso = time.time()
    while True:
        el = buscar(driver, JS_BUSCAR_OPCION, OPCION)
        if el is not None:
            return el
        if time.time() - aviso >= AVISO_CADA:
            aviso = time.time()
            log.info("Sigo esperando la opción (%d s). Si Windows pide la contraseña, la credencial "
                     "guardada no sirvió: ejecuta --guardar-password.", aviso - inicio)
        time.sleep(1)


def _pasar_a_sisact(driver, antes):
    """Pasa a la ventana nueva que ya está en SISACT. A veces aparece una ventana que desaparece
    enseguida, así que no basta con pasar a la primera que se abra. True si la encontró."""
    servidor = urlparse(URL_SISACT).hostname
    fin = time.time() + ESPERA_VENTANA
    while time.time() < fin:
        try:
            ventanas = [v for v in driver.window_handles if v not in antes]
        except Exception:
            ventanas = []
        for ventana in ventanas:
            try:
                driver.switch_to.window(ventana)
                if servidor in driver.execute_script("return location.href;").lower():
                    return True
            except Exception:
                pass                   # esa ventana ya no está o aún no carga
        time.sleep(0.5)
    return False


def _cerrar_ventanas_perdidas():
    """Cierra las ventanas de SISACT del Edge del driver que el driver no llegó a registrar: seguirían
    abiertas incluso después de cerrar el navegador. Las de otros navegadores no se tocan."""
    try:
        procesos = win32com.client.GetObject("winmgmts:").ExecQuery(
            "select ProcessId, CommandLine from Win32_Process where Name = 'msedge.exe'")
        edge_driver = {p.ProcessId for p in procesos if "\\Temp\\IEDriver-" in (p.CommandLine or "")}

        def revisar(ventana, _):
            if (TITULO_SISACT in win32gui.GetWindowText(ventana)
                    and win32process.GetWindowThreadProcessId(ventana)[1] in edge_driver):
                win32gui.PostMessage(ventana, win32con.WM_CLOSE, 0, 0)

        win32gui.EnumWindows(revisar, None)
    except Exception as e:             # solo es limpieza: no debe detener el recorrido
        log.info("No pude cerrar las ventanas perdidas (%s).", type(e).__name__)


def abrir_sisact(driver, el):
    """Pulsa la opción, que abre SISACT en una ventana nueva, y pasa a ella. A veces el driver no llega
    a registrar esa ventana y seguir esperando no sirve: cada intento vuelve a pulsar la opción. Tras
    INTENTOS fallidos entra por la dirección de SISACT en la ventana del portal, que sí controla."""
    portal = driver.current_window_handle
    antes = driver.window_handles
    for intento in range(1, INTENTOS + 1):
        pantalla.actualizar(detalle=f"Detectando la ventana: intento {intento} de {INTENTOS}")
        try:
            el.click()
        except WebDriverException as e:
            log.info("Clic normal falló (%s); pruebo por JavaScript.", type(e).__name__)
            driver.execute_script("arguments[0].click();", el)
        log.info("Clic hecho; espero la ventana de SISACT (intento %d de %d)...", intento, INTENTOS)
        if _pasar_a_sisact(driver, antes):
            return
        log.warning("El driver no detectó la ventana de SISACT (intento %d de %d).", intento, INTENTOS)
        driver.switch_to.window(portal)   # el foco del driver pudo quedar en una ventana que ya no existe
        _cerrar_ventanas_perdidas()
        el = esperar_opcion(driver)
    log.warning("Entro a SISACT por su dirección, sin ventana nueva.")
    driver.get(URL_SISACT)


def _esperar_carga(driver):
    """Espera a que la ventana actual termine de cargar una página. False si se agotó el tiempo."""
    fin = time.time() + ESPERA_CARGA
    while time.time() < fin:
        try:
            driver.switch_to.default_content()   # el estado de carga es el de la página, no el del frame
            if (driver.current_url.startswith("http")
                    and driver.execute_script("return document.readyState") == "complete"):
                return True
        except Exception:
            pass                       # la página está cargando
        time.sleep(1)
    return False


def _alerta_nativa(driver):
    """Si hay un alert() de JavaScript abierto, lo acepta y devuelve su texto; si no, None."""
    try:
        alerta = driver.switch_to.alert
        texto = alerta.text or "(sin texto)"
        alerta.accept()
        return texto
    except Exception:
        return None


def _esperar_elemento(driver, js, valor, espera=ESPERA_CARGA):
    """Busca hasta que aparezca el elemento. None si se agotó el tiempo."""
    fin = time.time() + espera
    el = buscar(driver, js, valor)
    while el is None and time.time() < fin:
        time.sleep(1)
        el = buscar(driver, js, valor)
    return el


def _esperar_menu(driver, antes, actual):
    """Espera a que el menú de SISACT aparezca en la ventana actual o en una que se abrió después, y
    deja el driver en ella. True si apareció. Que Ingresar desaparezca no basta: también desaparece
    mientras la página recarga o si el driver se quedó en una ventana equivocada."""
    fin = time.time() + ESPERA_INGRESAR
    while time.time() < fin:
        time.sleep(1)
        texto = _alerta_nativa(driver)
        if texto is not None:
            log.warning("Salió una alerta tras Ingresar: %r", texto)
        if buscar(driver, JS_ITEM_MENU, MENU_REPORTES) is not None:
            return True
        try:
            nuevas = [v for v in driver.window_handles if v not in antes]
        except Exception:
            continue                   # el navegador está ocupado
        for ventana in nuevas:
            try:
                driver.switch_to.window(ventana)
                if buscar(driver, JS_ITEM_MENU, MENU_REPORTES) is not None:
                    return True
            except Exception:
                pass                   # esa ventana ya no está o aún no carga
        if nuevas:
            try:
                driver.switch_to.window(actual)
            except Exception:
                pass                   # la ventana de Ingresar se cerró
    return False


# Ingresar es un <input type="image">: el servidor solo reconoce el clic si el formulario lleva sus
# coordenadas, así que el envío directo las agrega antes de enviarlo. IE en modo antiguo solo da nombre
# a los campos creados con la etiqueta completa; los modos nuevos no la aceptan.
JS_ENVIAR_INGRESAR = """
var boton = arguments[0], formulario = boton.form;
if (!formulario) return false;
function agregar(nombre) {
  var campo;
  try { campo = document.createElement('<input type="hidden" name="' + nombre + '">'); }
  catch (e) { campo = document.createElement('input'); campo.type = 'hidden'; campo.name = nombre; }
  campo.value = '1';
  formulario.appendChild(campo);
}
agregar(boton.name + '.x');
agregar(boton.name + '.y');
formulario.submit();
return true;
"""


def _clic_normal(driver, boton):
    boton.click()


def _clic_js(driver, boton):
    driver.execute_script("arguments[0].click();", boton)


def _tecla_enter(driver, boton):
    boton.send_keys(Keys.ENTER)


def _enviar_formulario(driver, boton):
    if not driver.execute_script(JS_ENVIAR_INGRESAR, boton):
        raise RuntimeError("Ingresar no está dentro de un formulario.")


# De la más parecida a una persona a la más directa
FORMAS_INGRESAR = (("clic normal", _clic_normal), ("clic por JavaScript", _clic_js),
                   ("tecla Enter", _tecla_enter), ("envío directo del formulario", _enviar_formulario))


def clic_ingresar(driver):
    """Busca la imagen Ingresar hasta INTENTOS veces y la pulsa de cada forma de FORMAS_INGRESAR hasta
    que aparezca el menú de SISACT. Solo pasa a la siguiente forma si Ingresar sigue ahí, para no
    enviarlo dos veces. True si apareció el menú."""
    boton = None
    for intento in range(1, INTENTOS + 1):
        pantalla.actualizar(detalle=f"Buscando Ingresar: intento {intento} de {INTENTOS}")
        boton = _esperar_elemento(driver, JS_POR_ID, ID_INGRESAR, ESPERA_INGRESAR)
        if boton is not None:
            break
        log.warning("No encontré la imagen Ingresar (intento %d de %d).", intento, INTENTOS)
    if boton is None:
        return False

    log.info("Imagen Ingresar encontrada.")
    antes = driver.window_handles
    actual = driver.current_window_handle
    for nombre, pulsar in FORMAS_INGRESAR:
        boton = buscar(driver, JS_POR_ID, ID_INGRESAR)   # buscar el menú cambia de frame
        if boton is None:
            log.warning("Ingresar desapareció, pero el menú de SISACT no llegó.")
            return False
        pantalla.actualizar(detalle=f"Ingresar: {nombre}")
        try:
            pulsar(driver, boton)
        except Exception as e:
            log.info("Ingresar: %s falló (%s).", nombre, type(e).__name__)
            continue
        log.info("Ingresar: %s hecho; espero el menú de SISACT...", nombre)
        if _esperar_menu(driver, antes, actual):
            log.info("Ingresar funcionó con: %s.", nombre)
            return True
        log.warning("Ingresar: con %s no apareció el menú en %d s.", nombre, ESPERA_INGRESAR)
    return False


def _pasar_a_ventana_viva(driver):
    """Deja el driver en la ventana más reciente que responda."""
    try:
        ventanas = driver.window_handles
    except WebDriverException:
        return
    for ventana in reversed(ventanas):
        try:
            driver.switch_to.window(ventana)
            driver.execute_script("return 1;")
            return
        except WebDriverException:
            pass                       # esa ventana ya no está


def entrar_directo(driver):
    """Abre el menú de SISACT por su dirección, sin pasar por Ingresar. Si la ventana actual ya no
    responde, lo intenta en otra. True si apareció el menú."""
    for intento in range(1, INTENTOS + 1):
        pantalla.actualizar(detalle=f"Entrando directo al menú: intento {intento} de {INTENTOS}")
        try:
            driver.get(URL_INICIO)
        except WebDriverException as e:
            log.warning("No pude abrir el menú en esta ventana (%s); pruebo en otra.", type(e).__name__)
            _pasar_a_ventana_viva(driver)
            continue
        if _esperar_elemento(driver, JS_ITEM_MENU, MENU_REPORTES) is not None:
            return True
        log.warning("El menú de SISACT no apareció (intento %d de %d).", intento, INTENTOS)
    return False


def _pagina_abierta(driver, ruta, antes):
    """True si la página de esa ruta cargó en un frame o en una ventana nueva, a la que pasa."""
    fin = time.time() + ESPERA_INGRESAR
    while time.time() < fin:
        time.sleep(1)
        try:
            nuevas = [v for v in driver.window_handles if v not in antes]
            if nuevas:
                driver.switch_to.window(nuevas[-1])
        except Exception:
            pass                       # el navegador está ocupado abriéndola
        if buscar(driver, JS_EN_URL, ruta) is not None:
            return True
    return False


def clic_tabla_planes(driver):
    """Abre el menú Reportes y hace clic en Tabla Planes. True si su página llegó a cargar.
    Usa JavaScript porque el ratón simulado falla en este menú (MoveTargetOutOfBounds)."""
    menu = _esperar_elemento(driver, JS_ITEM_MENU, MENU_REPORTES)
    if menu is None:
        log.warning("No encontré el menú Reportes en %s.", driver.current_url)
        return False
    item = buscar(driver, JS_ITEM_MENU, ITEM_TABLA_PLANES)
    enlace = item and driver.execute_script("return arguments[0].getAttribute('linkText');", item)
    if not enlace:
        log.warning("No encontré la opción Tabla Planes dentro del menú Reportes.")
        return False
    ruta = urlparse(enlace.strip()).path.lower()
    antes = driver.window_handles
    driver.execute_script("arguments[0].fireEvent('onmouseover'); arguments[1].fireEvent('onmouseover');"
                          "arguments[1].click();", menu, item)
    log.info("Tabla Planes: clic hecho; espero su página...")
    return _pagina_abierta(driver, ruta, antes)


def leer_rucs():
    """Los RUC del CSV de entrada, en orden."""
    with open(ARCHIVO_RUCS, encoding="utf-8-sig", newline="") as f:
        return [fila["ruc"].strip() for fila in csv.DictReader(f) if fila["ruc"].strip()]


def _leer_filas(archivo):
    """Las filas de un CSV de salida, o ninguna si aún no existe."""
    if not archivo.exists():
        return []
    with open(archivo, encoding="utf-8-sig", newline="") as f:
        return list(csv.DictReader(f))


def rucs_guardados():
    """Los RUC que ya están en cualquiera de los dos CSV de salida: son el checkpoint."""
    return {fila["RUC"] for archivo in (ARCHIVO_RESULTADO, ARCHIVO_VACIOS) for fila in _leer_filas(archivo)}


def contar_estados():
    """Cuántos RUC hay guardados, por estado."""
    estados = Counter({"OK": len(_leer_filas(ARCHIVO_RESULTADO))})
    estados.update(fila["estado"] for fila in _leer_filas(ARCHIVO_VACIOS))
    return estados


def guardar_fila(fila):
    """Agrega la fila al CSV que le toca según su estado y lo cierra, para no perderla si algo falla después."""
    archivo, columnas = ((ARCHIVO_RESULTADO, COLUMNAS_RESULTADO) if fila["estado"] == "OK"
                         else (ARCHIVO_VACIOS, COLUMNAS_VACIOS))
    nuevo = not archivo.exists()
    with open(archivo, "a", encoding="utf-8-sig" if nuevo else "utf-8", newline="") as f:
        escritor = csv.DictWriter(f, columnas, extrasaction="ignore")
        if nuevo:
            escritor.writeheader()
        escritor.writerow(fila)


class ErrorServidor(Exception):
    """SISACT respondió con su página de error en vez de la ficha del cliente."""


def _comprobar_error_servidor(driver):
    """Lanza ErrorServidor si algún frame muestra la página de error de SISACT."""
    mensaje = buscar(driver, JS_ERROR_SERVIDOR, TEXTO_ERROR_SERVIDOR)
    if mensaje is not None:
        raise ErrorServidor(mensaje)


def buscar_ruc(driver, ruc):
    """En Tabla Planes: elige Nro. RUC, escribe el número y pulsa Buscar. Devuelve cómo respondió SISACT:
    ("ventana", "") si abrió la ventana de clientes (el driver pasa a ella), ("pagina", "") si solo
    recargó o ("alerta", texto) si salió una alerta. Lanza ErrorServidor si salió la página de error
    de SISACT y RuntimeError si no pudo saberlo."""
    lista = _esperar_elemento(driver, JS_POR_ID, ID_TIPO_BUSQUEDA)
    if lista is None:
        raise RuntimeError(f"No encontré la lista Buscar por (id={ID_TIPO_BUSQUEDA}).")
    if not driver.execute_script(JS_SELECCIONAR, lista, OPCION_BUSQUEDA):
        raise RuntimeError(f"La lista Buscar por no tiene la opción {OPCION_BUSQUEDA}.")
    campo = _esperar_elemento(driver, JS_POR_ID, ID_BUSQUEDA)
    boton = _esperar_elemento(driver, JS_POR_ID, ID_BUSCAR)
    if campo is None or boton is None:
        raise RuntimeError("No encontré el campo de búsqueda o el botón Buscar.")
    driver.execute_script("arguments[0].value = '';", campo)
    campo.send_keys(ruc)
    if driver.execute_script("return arguments[0].value;", campo) != ruc:
        raise RuntimeError(f"El campo no quedó con el RUC {ruc}; no pulso Buscar.")

    antes = driver.window_handles
    driver.execute_script(JS_MARCAR)
    try:
        boton.click()
    except WebDriverException as e:
        log.info("Buscar: clic normal falló (%s); pruebo por JavaScript.", type(e).__name__)
        driver.execute_script("arguments[0].click();", boton)

    fin = time.time() + ESPERA_BUSQUEDA
    while time.time() < fin:
        time.sleep(0.5)
        texto = _alerta_nativa(driver)
        if texto is not None:
            return "alerta", texto
        try:
            nuevas = [v for v in driver.window_handles if v not in antes]
            if nuevas:
                driver.switch_to.window(nuevas[-1])
                _esperar_carga(driver)
                return "ventana", ""
        except Exception:
            pass                       # el navegador está ocupado abriéndola
        if buscar(driver, JS_POR_ID, ID_BUSCAR) is None:
            _comprobar_error_servidor(driver)
            continue                   # el frame está recargando
        try:
            if driver.execute_script(JS_RECARGADA):
                return "pagina", ""
        except Exception:
            pass                       # el frame está recargando
    raise RuntimeError(f"SISACT no respondió la búsqueda del RUC {ruc} en {ESPERA_BUSQUEDA} s.")


def seleccionar_primera_fila(driver, principal):
    """En la ventana de clientes: marca la primera fila y pulsa Seleccionar. Esa ventana se cierra y
    SISACT recarga con el resultado; el driver vuelve a la principal. Devuelve el texto de la alerta
    si salió una, o None si cargó. Lanza ErrorServidor si salió la página de error de SISACT y
    RuntimeError si no pudo completarlo."""
    casilla = buscar(driver, JS_POR_ID, ID_CASILLA)
    casilla.click()
    if not driver.execute_script("return arguments[0].checked;", casilla):
        driver.execute_script("arguments[0].click();", casilla)
    if not driver.execute_script("return arguments[0].checked;", casilla):
        raise RuntimeError("La casilla de la primera fila no quedó marcada; no pulso Seleccionar.")
    boton = buscar(driver, JS_POR_ID, ID_SELECCIONAR)
    if boton is None:
        raise RuntimeError(f"No encontré el botón Seleccionar (id={ID_SELECCIONAR}).")

    ventana = driver.current_window_handle
    try:
        boton.click()
    except WebDriverException as e:
        log.info("Seleccionar: el clic devolvió %s; compruebo si la ventana se cerró.", type(e).__name__)

    fin = time.time() + ESPERA_BUSQUEDA
    while time.time() < fin:
        time.sleep(0.5)
        texto = _alerta_nativa(driver)
        if texto is not None:
            return texto
        try:
            if ventana not in driver.window_handles:
                break
        except Exception:
            pass                       # el navegador está ocupado
    else:
        raise RuntimeError(f"La ventana de clientes no se cerró en {ESPERA_BUSQUEDA} s.")

    driver.switch_to.window(principal)
    fin = time.time() + ESPERA_BUSQUEDA
    while time.time() < fin:
        time.sleep(0.5)
        texto = _alerta_nativa(driver)
        if texto is not None:
            return texto
        if buscar(driver, JS_POR_ID, ID_BUSCAR) is None:
            _comprobar_error_servidor(driver)
            continue                   # el frame está recargando
        try:
            if driver.execute_script(JS_RECARGADA):
                return None
        except Exception:
            pass                       # el frame está recargando
    raise RuntimeError(f"SISACT no terminó de cargar el resultado en {ESPERA_BUSQUEDA} s.")


def _cerrar_ventana_clientes(driver, principal, base):
    """Cierra la ventana de clientes si sigue abierta y vuelve a la principal."""
    for ventana in driver.window_handles:
        if ventana not in base:
            driver.switch_to.window(ventana)
            driver.close()
    driver.switch_to.window(principal)


def extraer_datos(driver):
    """Los datos del cliente que muestra la página, por etiqueta."""
    if buscar(driver, JS_POR_ID, ID_BUSCAR) is None:
        raise RuntimeError("No encontré la página de Tabla Planes para leer los datos.")
    pares = driver.execute_script(JS_DATOS_CLIENTE)
    datos = dict(zip(pares[0::2], pares[1::2]))
    correo = driver.execute_script(JS_POR_ID, ID_CORREO)
    if correo is not None:
        datos[CAMPO_CORREO] = "SI" if driver.execute_script("return arguments[0].checked;", correo) else "NO"
    return datos


def _fila_de_alerta(ruc, texto):
    """La fila para una alerta sobre el RUC. Si la alerta es de otro tipo, detiene el recorrido."""
    if not any(a in texto.lower() for a in ALERTAS_DE_DATOS):
        raise RuntimeError(f"Alerta inesperada con el RUC {ruc}: {texto!r}")
    return {"RUC": ruc, "estado": "ALERTA", "detalle": texto}


def procesar_ruc(driver, ruc, principal, base):
    """Busca el RUC y devuelve su fila para el CSV. Lanza ErrorServidor si salió la página de error de
    SISACT y RuntimeError si algo inesperado impide saberlo."""
    como, texto = buscar_ruc(driver, ruc)
    if como == "alerta":
        return _fila_de_alerta(ruc, texto)
    if como == "ventana":
        if buscar(driver, JS_POR_ID, ID_CASILLA) is None:
            # Sin filas: SISACT explica el motivo en la ventana, por ejemplo un error al obtener las cuentas
            mensaje = driver.execute_script(JS_TEXTO_PAGINA).replace(TITULO_VENTANA_CLIENTES, "", 1).strip()
            if not mensaje:
                raise RuntimeError(f"La ventana de clientes del RUC {ruc} no trae filas ni mensaje.")
            _cerrar_ventana_clientes(driver, principal, base)
            return {"RUC": ruc, "estado": "SIN_DATOS", "detalle": mensaje[:300]}
        texto = seleccionar_primera_fila(driver, principal)
        if texto is not None:
            fila = _fila_de_alerta(ruc, texto)
            _cerrar_ventana_clientes(driver, principal, base)
            return fila
    datos = extraer_datos(driver)
    if datos.get("RUC") == ruc:
        return {**datos, "estado": "OK", "detalle": ""}
    if como == "pagina":
        return {"RUC": ruc, "estado": "SIN_DATOS", "detalle": "SISACT no mostró datos del cliente"}
    raise RuntimeError(f"La ficha cargada no es del RUC {ruc}: dice {datos.get('RUC')!r}.")


def procesar_rucs(driver, limite, contadores):
    """Procesa los RUC pendientes y guarda cada uno al terminarlo. Un error inesperado detiene el
    recorrido sin guardar ese RUC, así que al reiniciar el proceso se continúa desde él.
    contadores lleva los RUC guardados en esta ejecución, por estado, y se actualiza aquí.
    Los RUC con la página de error de SISACT se guardan cuando el siguiente responde bien: si fallan
    muchos seguidos puede ser el nodo, y entonces se detiene sin guardarlos para repetirlos."""
    guardados = rucs_guardados()
    rucs = leer_rucs()
    pendientes = [r for r in rucs if r not in guardados]
    hechos = len(rucs) - len(pendientes)
    if limite is not None:
        pendientes = pendientes[:limite]
    log.info("%d RUC ya guardados; proceso %d.", len(guardados), len(pendientes))
    pantalla.actualizar(fase="Extrayendo datos del cliente", hechos=hechos, total=len(rucs))
    principal = driver.current_window_handle
    base = driver.window_handles
    con_error = []                     # filas con error de servidor que aún no se han guardado

    def guardar(fila):
        nonlocal hechos
        guardar_fila(fila)
        hechos += 1
        contadores[fila["estado"]] = contadores.get(fila["estado"], 0) + 1
        pantalla.actualizar(hechos=hechos, contadores=dict(contadores))   # copia: la lee el hilo de la ventana

    for n, ruc in enumerate(pendientes, 1):
        time.sleep(PAUSA_ENTRE_RUCS)
        pantalla.actualizar(detalle=f"RUC {ruc}")
        try:
            fila = procesar_ruc(driver, ruc, principal, base)
        except ErrorServidor as e:
            log.warning("[%d/%d] RUC %s: página de error de SISACT: %s", n, len(pendientes), ruc, e)
            con_error.append({"RUC": ruc, "estado": "ERROR_SISACT", "detalle": str(e)})
            if len(con_error) >= MAX_ERRORES_SEGUIDOS:
                raise RuntimeError(f"{len(con_error)} RUC seguidos con error de SISACT; puede ser el nodo. "
                                   "No los guardé: se repiten al reiniciar.") from e
            if not clic_tabla_planes(driver):
                raise RuntimeError("No pude volver a Tabla Planes tras el error de SISACT.") from e
            continue
        for anterior in con_error:
            guardar(anterior)
        con_error.clear()
        guardar(fila)
        log.info("[%d/%d] RUC %s: %s %s", n, len(pendientes), ruc, fila["estado"], fila["detalle"])
    for anterior in con_error:         # al final de la lista no hay un siguiente que confirme
        guardar(anterior)
    log.info("Terminé los %d RUC. Con datos en %s; el resto en %s.",
             len(pendientes), ARCHIVO_RESULTADO.name, ARCHIVO_VACIOS.name)


def recorrer(driver, limite, contadores):
    """Del portal a Tabla Planes y, de ahí, los RUC. Lanza RuntimeError si un paso no se completa."""
    pantalla.actualizar(fase="Esperando el portal", detalle="Buscando la opción SISACT Integrado")
    el = esperar_opcion(driver)
    log.info("Opción encontrada: %r en %s", (el.text or OPCION).strip(), driver.current_url)
    pantalla.actualizar(fase="Abriendo SISACT", detalle="")
    abrir_sisact(driver, el)
    if _esperar_carga(driver):
        log.info("SISACT abierto: %s | %s", driver.title, driver.current_url)
    pantalla.actualizar(fase="Entrando a SISACT")
    if not clic_ingresar(driver):      # Ingresar no tiene vínculo propio: envía un formulario que lleva al menú
        log.warning("Ingresar no abrió el menú; entro directo por su dirección.")
        if not entrar_directo(driver):
            raise RuntimeError("No pude abrir el menú de SISACT ni con Ingresar ni por su dirección.")
    _esperar_carga(driver)
    log.info("Menú de SISACT abierto: %s | %s", driver.title, driver.current_url)
    pantalla.actualizar(fase="Abriendo Tabla Planes", detalle="")
    if not clic_tabla_planes(driver):
        raise RuntimeError("No se abrió Tabla Planes; revisa el navegador.")
    log.info("Tabla Planes abierta.")
    procesar_rucs(driver, limite, contadores)


def quedarse_ahi(driver):
    """Mantiene el navegador abierto hasta que lo cierren: al terminar el script, se cerraría."""
    while True:
        time.sleep(5)
        try:
            if not driver.window_handles:
                log.info("Termino: ya no quedan ventanas abiertas.")
                return
        except ReadTimeoutError:
            continue                   # el navegador está ocupado, pero sigue abierto
        except Exception as e:
            log.info("Termino: el navegador ya no responde (%s: %s).", type(e).__name__, str(e)[:150])
            return


def resumen_de_parada(motivo):
    """Cambia la pantalla de carga por el resumen de lo guardado y espera a que lo acepten.
    Mientras tanto el navegador sigue abierto para poder ver qué pasó."""
    estados = contar_estados()
    pantalla.mostrar_resumen(
        "Proceso detenido",
        [(formato_miles(sum(estados.values())), f"de {formato_miles(len(leer_rucs()))} RUC guardados"),
         (formato_tiempo(time.time() - pantalla.inicio), "tiempo de trabajo")],
        [(estado, formato_miles(n)) for estado, n in estados.items()],
        f"{motivo}\n\nAl volver a ejecutarlo se retoma desde el último RUC guardado. Aceptar cierra el navegador.")


def cerrar_navegador(driver):
    """Cierra el navegador y su driver. Si ya no responde, sigue adelante: no debe detener nada."""
    if driver is None:
        return
    try:
        driver.quit()
        log.info("Navegador cerrado.")
    except Exception as e:
        log.warning("No pude cerrar el navegador (%s: %s).", type(e).__name__, str(e)[:150])


def pausa_de_reintento(reintento, error):
    """Avisa del reintento y espera antes de reiniciar, para dar tiempo a SISACT a recuperarse."""
    pausa = PAUSA_REINTENTO * reintento
    log.warning("Reinicio el proceso en %d s desde el último RUC guardado (reintento %d de %d).",
                pausa, reintento, REINTENTOS)
    pantalla.actualizar(fase=f"Reintentando: {reintento} de {REINTENTOS}",
                        detalle=f"Reinicio en {pausa} s: {str(error)[:60] or type(error).__name__}")
    for _ in range(pausa):             # en pasos cortos: la X y Ctrl+C siguen funcionando
        time.sleep(1)


def main(limite=None):
    # Windows libera el candado al terminar el proceso, aunque termine mal.
    candado = win32event.CreateMutex(None, False, NOMBRE_CANDADO)   # sigue tomado mientras exista esta variable
    if win32api.GetLastError() == winerror.ERROR_ALREADY_EXISTS:
        log.error("Ya hay otra ejecución en marcha. Ciérrala antes de lanzar otra: duplicaría los RUC en el CSV.")
        raise SystemExit(1)
    registro = logging.FileHandler(ARCHIVO_LOG, encoding="utf-8")
    registro.setFormatter(logging.Formatter(FORMATO_LOG))
    log.addHandler(registro)
    pantalla.iniciar()
    log.addHandler(HandlerPantalla(pantalla))
    driver = None
    guardados_al_inicio = len(rucs_guardados())
    contadores = {}                    # RUC guardados en esta ejecución, por estado: siguen tras reiniciar
    reintento = 0                      # reinicios seguidos sin guardar ningún RUC
    try:
        # Si cae, cierra el navegador y lo repite todo desde el RUC que falló
        while True:
            guardados = len(rucs_guardados())
            try:
                pantalla.actualizar(fase="Abriendo el navegador", detalle="")
                log.info("Abriendo %s (Edge en modo IE)...", URL_PORTAL)
                driver = abrir_navegador()
                driver.get(URL_PORTAL)
                recorrer(driver, None if limite is None else limite - (guardados - guardados_al_inicio), contadores)
                break
            except Exception as e:
                motivo = str(e)[:200] or type(e).__name__
                if len(rucs_guardados()) > guardados:
                    reintento = 0      # avanzó desde el último arranque: es un fallo nuevo
                reintento += 1
                if reintento > REINTENTOS:
                    log.error("El flujo se detuvo tras %d reintentos: %s: %s", REINTENTOS, type(e).__name__, motivo)
                    resumen_de_parada(f"{motivo}\n(falló también en los {REINTENTOS} reintentos)")
                    return             # el navegador sigue abierto en el resumen, para ver qué pasó
                log.warning("El proceso cayó: %s: %s", type(e).__name__, motivo)
                cerrar_navegador(driver)
                driver = None
                pausa_de_reintento(reintento, e)
        if pantalla.activa():
            log.info("Me quedo aquí. Cierra la pantalla de carga con la X para terminar.")
            pantalla.terminar()
        else:                          # sin pantalla de carga, se espera al navegador
            log.info("Me quedo aquí. Cierra el navegador o pulsa Ctrl+C para terminar.")
            quedarse_ahi(driver)
    except KeyboardInterrupt:          # Ctrl+C o la X de la pantalla de carga
        log.info("Detenido a pedido. Al volver a ejecutarlo se retoma desde el último RUC guardado.")
    finally:
        try:
            cerrar_navegador(driver)
        finally:
            pantalla.cerrar()


if __name__ == "__main__":
    ap = argparse.ArgumentParser(description="Extrae de SISACT los datos del cliente de cada RUC")
    ap.add_argument("--guardar-password", action="store_true",
                    help="Comprobar la contraseña y guardarla en el Administrador de credenciales de Windows")
    ap.add_argument("--limite", type=int, help="Procesar solo esta cantidad de RUC pendientes")
    args = ap.parse_args()
    if args.guardar_password:
        guardar_password()
    else:
        main(args.limite)
