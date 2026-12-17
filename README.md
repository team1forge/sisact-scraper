# sisact-scraper

# sisact-scraper

Robot que entra a SISACT desde el portal de distribuidores y, por cada RUC de `rucs_vacios.csv`, consulta la ficha del cliente en **Reportes > Tabla Planes** y guarda los "Datos del Cliente" en un CSV. Solo lee: nunca pulsa *Generar Solicitud* ni modifica nada en SISACT.

Funciona sin supervisión. Si se detiene, al volver a lanzarlo continúa desde el último RUC guardado. Si SISACT falla, se recupera solo.

## Contenido

- [Requisitos](#requisitos)
- [Preparación (una sola vez)](#preparación-una-sola-vez)
- [Uso](#uso)
- [Archivos](#archivos)
- [Cómo retomar o repetir RUC](#cómo-retomar-o-repetir-ruc)
- [Qué hace cuando algo falla](#qué-hace-cuando-algo-falla)
- [Pantalla de carga](#pantalla-de-carga)
- [Registro](#registro)
- [Problemas frecuentes](#problemas-frecuentes)
- [Configuración](#configuración)
- [Cómo funciona por dentro](#cómo-funciona-por-dentro)
- [Limitaciones conocidas](#limitaciones-conocidas)
- [Seguridad y datos](#seguridad-y-datos)

## Requisitos

- **Windows**, con Microsoft Edge en `C:\Program Files (x86)\Microsoft\Edge\Application\msedge.exe`. El robot lo usa en modo Internet Explorer, que SISACT necesita.
- **Python 3** con tkinter. El instalador oficial de Windows lo trae; probado con Python 3.14.
- **VPN conectada a mano** antes de lanzarlo.
- **Una cuenta del dominio `TIM`** con acceso a SISACT y a Reportes > Tabla Planes. El usuario está en `USUARIO`, dentro de `sisactscraper.py`.
- **Dependencias**:
  ```
  pip install -r requirements.txt
  ```
  Instala `pywin32` y `selenium`. La primera vez, Selenium descarga solo el driver de Internet Explorer (`IEDriverServer.exe`) en `%USERPROFILE%\.cache\selenium`.

## Preparación (una sola vez)

### 1. Poner `*.tim.com.pe` en la zona Intranet

Hay dos motivos. Edge en modo IE solo inicia sesión con la credencial guardada, sin preguntar, en sitios de la zona Intranet. Y el driver solo controla ventanas de una misma zona. Al pulsar Ingresar, SISACT salta a un servidor `limwebsisactvNN.tim.com.pe`, así que ese dominio tiene que estar en la misma zona que los nombres cortos (`portaldistribuidores`, `intranetsisact`).

```
reg add "HKCU\Software\Microsoft\Windows\CurrentVersion\Internet Settings\ZoneMap\Domains\tim.com.pe" /v * /t REG_DWORD /d 1 /f
```

Para deshacerlo:

```
reg delete "HKCU\Software\Microsoft\Windows\CurrentVersion\Internet Settings\ZoneMap\Domains\tim.com.pe" /f
```

### 2. Guardar la contraseña en Windows

Cada máquina usa su propio usuario de TIM (el mismo de Ivanti). Si no es `D79983538`, fíjalo una vez y abre una terminal nueva:

```powershell
setx SISACT_USUARIO D7xxxxxxx
```


```
python sisactscraper.py --guardar-password
```

Pide la contraseña sin mostrarla y la comprueba **una sola vez** contra el portal y contra SISACT. Si la aceptan, la guarda en el **Administrador de credenciales de Windows** para estos servidores:

- `portaldistribuidores.tim.com.pe` y `portaldistribuidores`
- `intranetsisact.tim.com.pe` y `intranetsisact`
- `limwebsisactv36.tim.com.pe` y `*.tim.com.pe`

A partir de ahí, Windows inicia sesión solo.

- **Si la rechazan:** no guarda nada para ese sitio. Revisa la contraseña antes de reintentar: cada intento fallido cuenta para el bloqueo de la cuenta.
- **Cuando cambies la contraseña:** vuelve a ejecutar este comando.
- **Para borrarla:** Administrador de credenciales > Credenciales de Windows, o `cmdkey /delete:<servidor>` para cada servidor de la lista.

La contraseña **nunca** se escribe en ningún archivo del proyecto.

## Uso

En la carpeta del proyecto, con la VPN conectada:

```
python sisactscraper.py               # procesa todos los RUC pendientes
python sisactscraper.py --limite 3    # solo los 3 siguientes pendientes, útil para probar
```

Qué hace, paso a paso:

1. Abre Edge en modo IE en el portal de distribuidores y espera, sin límite de tiempo, a que aparezca la opción **SISACT Integrado**. Mientras espera, avisa cada 30 s.
2. Pulsa la opción y pasa a la ventana de SISACT que se abre.
3. Pulsa **Ingresar** y abre **Reportes > Tabla Planes**.
4. Por cada RUC pendiente, en el orden de `rucs_vacios.csv`:
   1. Elige **Nro. RUC** en *Buscar por*, escribe el RUC y pulsa **Buscar**.
   2. En la ventana **Consulta por RUC**, marca la primera fila y pulsa **Seleccionar**.
   3. Lee los Datos del Cliente y los guarda en el CSV que corresponda.
5. Al terminar, la pantalla de carga muestra **Proceso terminado** y el navegador queda abierto. Al cerrar la pantalla con la X se cierran el navegador y el programa.

**Para detenerlo** en cualquier momento, pulsa la X de la pantalla de carga o Ctrl+C en la consola. Lo ya guardado no se pierde.

**Duración:** unos 8 s por RUC, unos 450 RUC por hora. Los 16.529 RUC de la lista completa llevan unas 37 horas. En los primeros 1.814, uno de cada cuatro tuvo datos del cliente.

No se pueden lanzar dos copias a la vez: la segunda se niega a arrancar, porque duplicaría RUC en los CSV.

## Archivos

| Archivo | Qué es |
|---|---|
| `sisactscraper.py` | El robot. |
| `pantalla_carga.py` | La ventana que muestra el avance (ver [Pantalla de carga](#pantalla-de-carga)). |
| `requirements.txt` | Dependencias de Python. |
| `rucs_vacios.csv` | **Entrada**: los RUC a consultar. |
| `resultados_sisact.csv` | **Salida**: RUC con datos del cliente. Se crea al guardar el primero. |
| `vacios_sisact.csv` | **Salida**: RUC sin datos o con error de SISACT. Se crea al guardar el primero. |
| `sisactscraper.log` | Registro de todo lo que hace (ver [Registro](#registro)). |

Los CSV de salida se escriben en UTF-8 con BOM, así que Excel los abre con las tildes bien.

### Entrada: `rucs_vacios.csv`

Solo se usa la columna `ruc`, y se recorre en el orden del archivo. Las demás columnas se ignoran. Las filas con el `ruc` vacío se saltan.

### Salida: `resultados_sisact.csv`

Una fila por RUC con datos, con estas columnas, tal como las rotula SISACT (incluidas sus erratas):

`Razón Social`, `Número de Acuerdo PCS`, `Codigo Cliente`, `Dirección Facturación`, `Distrito`, `Provincia`, `Contacto para Facturas`, `Representante Legal`, `RUC`, `Contacto Cliente`, `Telefono Refernecia`, `Fax`, `Límite de Crédito`, `Email`, `Total Lineas Activas`, `Account Manager`, `Fecha de Activación`, `Envío de Recibo por Correo`

`Envío de Recibo por Correo` vale `SI` o `NO` según la casilla de SISACT.

### Salida: `vacios_sisact.csv`

Columnas `RUC`, `estado` y `detalle`. Los estados posibles son:

| Estado | Cuándo | `detalle` |
|---|---|---|
| `SIN_DATOS` | La ventana de clientes no trae filas, o la búsqueda no muestra ficha. | El mensaje de SISACT, por ejemplo *Error al obtener las cuentas del cliente…*, o "SISACT no mostró datos del cliente". |
| `ALERTA` | SISACT responde con un aviso sobre el RUC: *no existe*, *no tiene privilegios* o *superan la cantidad*. | El texto del aviso. |
| `ERROR_SISACT` | SISACT devuelve su página de error (*Server Error in…*) para ese RUC. | El mensaje del error. |

## Cómo retomar o repetir RUC

- **Punto de control:** cada RUC se escribe en su CSV en cuanto termina, y el archivo se cierra enseguida. Al arrancar, el robot salta todos los RUC que ya están en `resultados_sisact.csv` o en `vacios_sisact.csv`. Basta con volver a lanzarlo para continuar.
- **Repetir un RUC:** borra su fila del CSV donde esté.
- **Empezar de cero:** mueve o renombra los dos CSV de salida.
- **No los tengas abiertos en Excel mientras el robot trabaja:** Excel bloquea el archivo y el guardado falla. Si necesitas mirarlos, abre una copia.

## Qué hace cuando algo falla

| Situación | Qué hace |
|---|---|
| El driver no detecta la ventana de SISACT. Es un fallo conocido del modo IE de Edge: la ventana se ve, pero el driver no la registra. | Vuelve a pulsar la opción, hasta 3 veces, y cierra la ventana perdida entre intentos. Si no lo logra, abre SISACT por su dirección en la ventana del portal. |
| No aparece el botón Ingresar | Lo busca 3 veces, 20 s cada vez. Después entra directo al menú de SISACT (`Inicio.aspx`). |
| Ingresar no responde | Lo pulsa de 4 formas, una tras otra: clic normal, clic por JavaScript, tecla Enter y envío directo del formulario. Tras cada una espera hasta 20 s a que aparezca el menú, y solo pasa a la siguiente si Ingresar sigue en pantalla. Si ninguna funciona, entra directo al menú, hasta 3 veces y en otra ventana si la actual ya no responde. |
| SISACT da su página de error en un RUC | Guarda el RUC como `ERROR_SISACT`, vuelve a Tabla Planes y sigue. Solo lo guarda cuando el RUC siguiente sale bien. Si salen 5 seguidos, lo trata como una caída del servidor (fila siguiente). |
| **Cualquier otra caída**: SISACT no responde, un aviso desconocido, el navegador se cierra, etc. | **Reinicia el proceso** desde el RUC que falló: cierra el navegador, espera 60, 120 y 180 s en cada reintento, vuelve a entrar por el portal y sigue. Hace hasta **3 reintentos por RUC**, y cada RUC guardado reinicia la cuenta. Si en los 3 no logra guardar ninguno, se detiene y muestra un resumen, con el navegador abierto para ver qué pasó. |

En todos los casos, el RUC que falló no se guarda: se vuelve a intentar al reiniciar o al lanzar el robot otra vez.

## Pantalla de carga

Es una ventana pequeña, siempre encima, en la esquina inferior derecha. Se puede arrastrar y no le quita el foco al navegador. Muestra:

- la fase actual y el RUC en curso;
- el avance total (*guardados / total*);
- la velocidad en RUC por hora y los RUC avanzados en esta ejecución;
- los conteos por estado y la última línea del registro.

| Momento | Cómo se cierra |
|---|---|
| Mientras trabaja | La **X** detiene el proceso y se puede retomar después. |
| Al terminar ("Proceso terminado") | La **X** cierra el navegador y el programa. |
| Si se detiene por un fallo | Muestra **Proceso detenido** con lo guardado, el tiempo de trabajo, los conteos por estado y el motivo. **ACEPTAR**, Enter o Esc cierran el navegador y el programa. |

## Registro

Todo lo que se ve en la consola se añade también a `sisactscraper.log`, junto al script, con fecha y hora. El archivo acumula todas las ejecuciones.

Para saber por qué se detuvo, busca las líneas `WARNING` y `ERROR`. Por ejemplo:

```
WARNING | El proceso cayó: RuntimeError: SISACT no respondió la búsqueda del RUC 20562837575 en 60 s.
WARNING | Reinicio el proceso en 60 s desde el último RUC guardado (reintento 1 de 3).
```

El registro contiene RUC, estados y mensajes de SISACT, pero no los datos de los clientes.

## Problemas frecuentes

| Síntoma | Causa y solución |
|---|---|
| Windows pide usuario y contraseña, o el robot se queda en "Esperando el portal". | La credencial guardada no sirve: cambió la contraseña o falta algún servidor. Ejecuta `--guardar-password`. Comprueba también que la VPN esté conectada. |
| "Ya hay otra ejecución en marcha" | Hay otra copia abierta. Ciérrala con la X de su pantalla de carga antes de lanzar otra. |
| Se abren ventanas de SISACT que el robot no usa | Es el fallo del modo IE descrito arriba. El robot las cierra solo. Si quedaron ventanas de ejecuciones anteriores que acabaron mal, ciérralas a mano antes de lanzarlo: parecen hacer más frecuente el fallo. |
| Se detuvo con "Proceso detenido" | Lee el motivo en la pantalla o en `sisactscraper.log`. Si fue una caída larga de SISACT o de la VPN, basta con volver a lanzarlo cuando funcione. |
| Siempre se detiene en el mismo RUC | Ese RUC falla de una forma que el robot no reconoce. Pruébalo a mano en SISACT. Para saltarlo, añade a `vacios_sisact.csv` una fila con ese RUC, un estado y el motivo. |

## Configuración

Las constantes están al principio de `sisactscraper.py`, en el bloque `CONFIG`. Las que más se pueden querer cambiar:

| Constante | Valor | Para qué |
|---|---|---|
| `REINTENTOS` | 3 | Reinicios del proceso por RUC antes de detenerse. |
| `PAUSA_REINTENTO` | 60 | Segundos de espera antes de reiniciar, multiplicados por el número de reintento. |
| `MAX_ERRORES_SEGUIDOS` | 5 | Páginas de error seguidas que se toman como caída del servidor. |
| `PAUSA_ENTRE_RUCS` | 1 | Segundos entre RUC, para no saturar SISACT. |
| `ESPERA_BUSQUEDA` | 60 | Segundos máximos para que SISACT responda una búsqueda. |
| `INTENTOS` | 3 | Intentos para detectar la ventana de SISACT, encontrar Ingresar y entrar directo al menú. |
| `ESPERA_VENTANA` | 20 | Segundos esperando la ventana de SISACT en cada intento. |
| `ESPERA_INGRESAR` | 20 | Segundos por cada búsqueda de Ingresar y por cada forma de pulsarlo. |
| `ESPERA_CARGA` | 40 | Segundos máximos de carga de una página. |
| `AVISO_CADA` | 30 | Segundos entre avisos mientras espera el portal. |
| `ARCHIVO_RUCS`, `ARCHIVO_RESULTADO`, `ARCHIVO_VACIOS`, `ARCHIVO_LOG` | | Rutas de los archivos, junto al script. |
| `USUARIO`, `DOMINIO` | | Cuenta con la que se inicia sesión. |
| `RUTA_EDGE` | | Dónde está `msedge.exe`. |

## Cómo funciona por dentro

Notas para quien tenga que mantenerlo:

- **Navegador:** Selenium con el driver de Internet Explorer en modo `attach_to_edge_chrome`, es decir, Edge en modo IE. Se usa `pageLoadStrategy: none` para que `get()` no se bloquee si Windows llegara a pedir la contraseña. Cada espera es un sondeo con su propio tiempo límite.
- **Inicio de sesión:** NTLM con la credencial del Administrador de credenciales. `--guardar-password` la comprueba con una petición NTLM directa (`sspi`) antes de guardarla, para no gastar intentos de bloqueo desde el navegador.
- **Frames:** SISACT es un frameset. `Index.aspx` contiene `Inicio.aspx`, y dentro están `Include/Top.aspx` (el menú) y el frame de contenido. `buscar()` recorre todos los frames, también los anidados, y deja el driver en el frame donde encontró el elemento.
- **JavaScript antiguo:** SISACT y el portal cargan en modos de documento antiguos de IE, así que el JavaScript inyectado usa sintaxis de esa época: `var`, sin funciones flecha y `fireEvent` en lugar de `dispatchEvent`.
- **Menú:** es HierMenus, hecho de capas `<div id="HM_Item...">`. Se abre con `fireEvent('onmouseover')` y `click()` por JavaScript, porque el ratón simulado falla ahí (`MoveTargetOutOfBounds`).
- **Ingresar:** es un `<input type="image" id="imgIngresar">` que envía un formulario por POST a `Acceso.aspx`; no es un vínculo. El servidor solo reconoce el clic si el formulario lleva las coordenadas `imgIngresar.x` e `imgIngresar.y`, por eso el envío directo las añade. Entrar directo a `http://intranetsisact/sisact/Inicio.aspx` lleva al mismo menú.
- **Búsqueda:** antes de pulsar Buscar, el robot marca el `<body>` del frame. Así distingue la página recargada de la anterior. La respuesta puede ser una ventana nueva (*Consulta por RUC*), una recarga, una alerta o la página de error de ASP.NET.
- **Datos del cliente:** cada dato es una fila con tres celdas: etiqueta (`td.Arial10b`), dos puntos y valor. La casilla de envío por correo es `dtLista__ctl0_chk_Correo`.
- **Pantalla de carga:** Tkinter corre en su propio hilo. El hilo principal solo deja el estado en un diccionario protegido con un lock. La X llama a `_thread.interrupt_main()`, que lanza `KeyboardInterrupt` en el hilo principal. La ventana nunca se destruye dentro de un evento de clic: con Tcl/Tk 9 eso hace caer Python. Se marca para cerrar y se destruye en el siguiente ciclo.
- **Una sola copia:** un mutex con nombre de Windows (`sisactscraper_recorrido`), que se libera solo cuando termina el proceso, aunque termine mal.

## Limitaciones conocidas

- **Solo la primera fila:** de la ventana *Consulta por RUC* se toma solo la primera fila, aunque haya varias. Con algunos RUC esa primera fila da la página de error de SISACT, y no se prueban las demás.
- **Columnas siempre vacías:** `Account Manager` y `Fecha de Activación` salieron vacías en las 450 primeras fichas con datos. SISACT no parece llenarlas en esta pantalla.
- **`SIN_DATOS` por un error de SISACT:** los 1.358 `SIN_DATOS` de los primeros 1.814 RUC traen el mismo mensaje: *Error al obtener las cuentas del cliente : Length cannot be less than zero*. Es un error de SISACT, no del robot. No está comprobado a mano si esos RUC no tienen cuentas o si SISACT falla al leerlas.
- **El portal no tiene límite de espera:** si no carga nunca, el robot sigue esperando y avisando.
- **Solo Windows:** depende de Edge en modo IE, del Administrador de credenciales y de `pywin32`.

## Seguridad y datos

- **La contraseña** vive solo en el Administrador de credenciales de Windows. No la escribas en el código, en la consola ni en ningún archivo.
- **Los CSV contienen datos personales de clientes** (nombres, contactos, teléfonos, correos y direcciones). No los subas al repositorio ni los compartas fuera de quien los necesite.
- **El registro** no guarda datos de clientes, pero sí los RUC consultados.
