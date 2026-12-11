# CLAUDE.md — Manual completo de desarrollo para Arca-Facturacion

> **Version actual:** 1.19.2  
> **Repo:** `frodriguez77/Arca-Facturacion`  
> **Branch:** `claude/new-pc-download-setup-5AF1K`  
> **PC del usuario:** `D:\Arca-Facturacion`

---

## Regla principal: siempre AGREGAR, nunca romper

Antes de editar cualquier archivo, respondé estas preguntas:
1. ¿Este cambio toca funcionalidad que ya existe y funciona?  
2. ¿Si lo toca, estoy preservando exactamente el comportamiento actual?  
3. ¿El usuario me pidió **explícitamente** modificar esa parte?

Si la respuesta a 3 es "no", **no la toques**. Agregá código nuevo al lado, no sobre lo existente.

---

## Qué es Arca-Facturacion

Sistema de facturación electrónica para Argentina que se conecta con AFIP/ARCA. Corre como aplicación Flask local en la PC del usuario (Windows). Permite:

- Facturar electrónicamente (Facturas, Notas de Crédito, Notas de Débito tipos A/B/C/M/FCE)
- Generar PDFs de comprobantes con QR de AFIP
- Enviar comprobantes por email
- Importar comprobantes emitidos desde AFIP
- Gestionar múltiples empresas con certificados digitales
- Reportes de ventas con filtros por fecha, cliente y tipo
- Base de clientes con consulta al padrón AFIP
- Gestión de usuarios con roles (admin/usuario)

---

## Arquitectura general

| Componente | Descripción | Líneas aprox |
|---|---|---|
| `app.py` | Flask — todas las rutas API (68 rutas) y vistas | ~3216 |
| `factura_pdf.py` | Generación de PDF con ReportLab | ~343 |
| `wsaa.py` | Autenticación AFIP (TA/token) con cache | ~180 |
| `wsfe.py` | Web Service Factura Electrónica AFIP (SOAP) | ~121 |
| `wspadron.py` | Consulta padrón AFIP (datos del contribuyente) | ~94 |
| `repository.py` | Patrón Repository — lectura/escritura JSON | ~200 |
| `config.py` | URLs de AFIP (homo/prod) — 6 constantes | ~9 |
| `openssl_util.py` | Localiza OpenSSL en el sistema | ~38 |
| `templates/` | Jinja2 HTML — index, admin, reportes, login, error, clientes | 6 archivos |
| `static/logos/` | Logos de empresa subidos (no en git) | runtime |
| `static/clientes/` | Fotos de clientes (no en git) | runtime |
| `uploads/{CUIT}/{YYYY-MM}/` | Excel de entrada y resultado por empresa y mes | runtime |
| `certificados/{CUIT}/` | Claves `.key` y `.crt` de AFIP | runtime |
| `clientes/{empresa_id}.json` | Base de datos de clientes por empresa | runtime |
| `compras/{empresa_id}.json` | Datos de compras por empresa | runtime |

### Scripts de Windows (también en git)

| Archivo | Descripción |
|---|---|
| `actualizar.ps1` | PowerShell — descarga archivos específicos del branch (~116 líneas) |
| `actualizar.bat` | Wrapper batch para actualizar.ps1 |
| `iniciar_arca.vbs` | VBScript — launcher principal, auto-actualiza, inicia servidor (~202 líneas) |
| `iniciar_servidor.bat` | Inicia el servidor Flask |
| `instalar.bat` | Instalador completo (Python deps, etc.) |
| `crear_acceso_directo.bat` | Crea acceso directo en escritorio |
| `desinstalar.bat` | Desinstalador |

---

## Dependencias Python

No hay `requirements.txt` en el repo. Las dependencias que se usan:

```
flask
pandas
openpyxl
reportlab
qrcode
zeep
requests
urllib3
```

**Estándar (no instalar):** `base64, datetime, email.utils, functools, io, json, math, os, re, shutil, ssl, subprocess, tempfile, traceback, uuid, xml.etree.ElementTree, zipfile, urllib.request`

---

## Archivos de datos — NUNCA en git, NUNCA sobreescribir

| Archivo | Contenido | Regla |
|---|---|---|
| `empresas.json` | Config de cada empresa | Solo `Repository.update()`, nunca escribir directo |
| `usuarios.json` | Usuarios y contraseñas (hash) | Solo Repository |
| `email_config.json` | SMTP global (creado en runtime) | Solo a través de `/api/config-email` |
| `ai_config.json` | Config IA para extracción de documentos | Solo a través de `/api/config-ai` |
| `wsaa_cache.json` | Cache de tokens AFIP | Manejado por `wsaa.py` |
| `uploads/**/*.xlsx` | Excel del cliente con datos a facturar | **Solo append, NUNCA sobreescribir** |
| `uploads/**/facturas_resultado.xlsx` | Resultados de AFIP | **Solo append de filas nuevas** |
| `certificados/**` | Claves privadas AFIP | No tocar desde el código |
| `clientes/*.json` | Base de clientes por empresa | Vía funciones `_save_clientes()` |
| `compras/*.json` | Compras por empresa | Vía funciones `_save_compras()` |

---

## Configuración de app.py (líneas 27-50)

```python
app.secret_key = 'arca_2026_secret_key_change_in_prod'
BASE    = os.path.dirname(os.path.abspath(__file__))
UPLOAD  = os.path.join(BASE, 'uploads')
CERTS   = os.path.join(BASE, 'certificados')
CLIENTES_DIR = os.path.join(BASE, 'clientes')
COMPRAS_DIR  = os.path.join(BASE, 'compras')
FOTOS_CLI    = os.path.join(BASE, 'static', 'clientes')

# Leído de VERSION al inicio
APP_VERSION = open('VERSION').read().strip()

# Para chequeo de actualizaciones desde la app
_UPDATE_URL = 'https://raw.githubusercontent.com/frodriguez77/Arca-Facturacion/claude/new-pc-download-setup-5AF1K/VERSION'
```

### Columnas del Excel de facturación

```python
COLUMNAS = [
    'punto_venta', 'tipo_cbte', 'concepto',
    'doc_tipo', 'doc_nro', 'razon_social',
    'fecha', 'imp_neto', 'alicuota', 'imp_iva', 'imp_total',
]

# El Excel de resultado agrega estas columnas:
EXCEL_HEADERS = COLUMNAS + ['Nro_Cbte', 'Resultado', 'CAE', 'Vto_CAE', 'Observaciones']

# IMPORTANTE: La plantilla de upload también puede tener columnas extra
# como 'forma_pago' y 'email' después de COLUMNAS.
# El resultado se escribe SIEMPRE por nombre de columna, nunca por posición.
```

---

## Tipos de comprobante AFIP

```python
_TIPOS_FACTURA = {1, 6, 11, 51, 201, 206, 211}   # Facturas A/B/C/M/FCE
_TIPOS_NC      = {3, 8, 13, 53, 203, 208, 213}    # Notas de Crédito
_TIPOS_ND      = {2, 7, 12, 52, 202, 207, 212}    # Notas de Débito

# Mapeo nombre legible:
TIPO_NOMBRE = {
    1: 'Factura A',       2: 'Nota de Débito A',  3: 'Nota de Crédito A',
    6: 'Factura B',       7: 'Nota de Débito B',  8: 'Nota de Crédito B',
    11: 'Factura C',      12: 'Nota de Débito C', 13: 'Nota de Crédito C',
    51: 'Factura M',      52: 'Nota de Débito M', 53: 'Nota de Crédito M',
    201: 'Factura de Crédito Electrónica A',
    202: 'ND de Crédito Electrónica A',
    203: 'NC de Crédito Electrónica A',
    206: 'Factura de Crédito Electrónica B',
    207: 'ND de Crédito Electrónica B',
    208: 'NC de Crédito Electrónica B',
    211: 'Factura de Crédito Electrónica C',
    212: 'ND de Crédito Electrónica C',
    213: 'NC de Crédito Electrónica C',
}

# Mapeo factura → NC (para emitir NC asociada)
NC_TIPO_MAP = {1:3, 6:8, 11:13, 51:53, 201:203, 206:208, 211:213}

# Mapeo factura → ND (para emitir ND asociada)
ND_TIPO_MAP = {1:2, 6:7, 11:12, 51:52, 201:202, 206:207, 211:212}
```

Función helper: `_tipo_grupo(tipo_cbte) → 'factura' | 'nc' | 'nd'`  
**IMPORTANTE:** Si AFIP agrega tipos nuevos, agregar a los sets `_TIPOS_*` y a `TIPO_NOMBRE`.

---

## Rutas API — mapa completo (68 rutas)

### Autenticación y navegación
| Método | Ruta | Función | Línea | Decorador |
|---|---|---|---|---|
| GET,POST | `/login` | `login()` | 248 | ninguno |
| GET | `/logout` | `logout()` | 265 | ninguno |
| GET | `/` | `index()` | 273 | `login_required` |

### Empresa activa (session)
| Método | Ruta | Función | Línea | Decorador |
|---|---|---|---|---|
| POST | `/api/empresa-activa` | `api_set_empresa_activa()` | 283 | `login_required` |
| GET | `/api/empresa-activa` | `api_get_empresa_activa()` | 294 | `login_required` |

### Empresas CRUD
| Método | Ruta | Función | Línea | Decorador |
|---|---|---|---|---|
| GET | `/api/empresas` | `api_empresas()` | 301 | `login_required` |
| POST | `/api/empresas` | `api_empresa_add()` | 306 | `admin_required` |
| PUT | `/api/empresas/<id>` | `api_empresa_edit(id)` | 346 | `admin_required` |
| DELETE | `/api/empresas/<id>` | `api_empresa_delete(id)` | 390 | `admin_required` |
| POST | `/api/upload-logo` | `api_upload_logo()` | 400 | `admin_required` |
| POST | `/api/upload-cert` | `api_upload_cert()` | 417 | `admin_required` |
| GET | `/api/logo-preview` | `api_logo_preview()` | 455 | `login_required` |

### Facturación (flujo principal)
| Método | Ruta | Función | Línea | Decorador |
|---|---|---|---|---|
| POST | `/upload` | `upload()` | 574 | `login_required` |
| POST | `/procesar` | `procesar()` | 645 | `login_required` |
| GET | `/api/resultados-mes` | `api_resultados_mes()` | 810 | `login_required` |
| GET | `/api/meses-disponibles` | `api_meses_disponibles()` | 877 | `login_required` |
| GET | `/api/consultar-cuit` | `api_consultar_cuit()` | 897 | `login_required` |
| POST | `/api/registrar-manual` | `api_registrar_manual()` | 1038 | `login_required` |
| POST | `/api/nota-credito` | `api_nota_credito()` | 1117 | `login_required` |
| POST | `/api/nota-debito` | `api_nota_debito()` | 1131 | `login_required` |

### Descargas y PDF
| Método | Ruta | Función | Línea | Decorador |
|---|---|---|---|---|
| GET | `/descargar` | `descargar()` | 1145 | `login_required` |
| GET | `/descargar-pdfs` | `descargar_pdfs()` | 1163 | `login_required` |
| GET | `/plantilla` | `plantilla()` | 1220 | `login_required` |
| GET | `/pdf/<empresa_id>/<int:fila>` | `pdf_desde_resultado()` | 1241 | `login_required` |
| POST | `/imprimir` | `imprimir()` | 1288 | `login_required` |

### Correo
| Método | Ruta | Función | Línea | Decorador |
|---|---|---|---|---|
| GET | `/api/config-email` | `api_get_email_config()` | 1334 | `admin_required` |
| POST | `/api/config-email` | `api_set_email_config()` | 1344 | `admin_required` |
| POST | `/api/enviar-factura` | `api_enviar_factura()` | 1823 | `login_required` |
| POST | `/api/enviar-todos` | `api_enviar_todos()` | 2383 | `login_required` |

### Configuración IA
| Método | Ruta | Función | Línea | Decorador |
|---|---|---|---|---|
| GET | `/api/config-ai` | `api_get_ai_config()` | 1383 | `admin_required` |
| POST | `/api/config-ai` | `api_set_ai_config()` | 1394 | `admin_required` |
| POST | `/api/config-ai/test` | `api_test_ai()` | 1420 | `admin_required` |

### Clientes
| Método | Ruta | Función | Línea | Decorador |
|---|---|---|---|---|
| GET | `/clientes` | `clientes()` (vista) | 3194 | `login_required` |
| GET | `/api/clientes` | `api_clientes()` | 1938 | `login_required` |
| POST | `/api/clientes/importar` | `api_clientes_importar()` | 1951 | `login_required` |
| POST | `/api/clientes/sync` | `api_clientes_sync()` | 2022 | `login_required` |
| GET | `/api/clientes/ventas` | `api_clientes_ventas()` | 2074 | `login_required` |
| GET | `/api/clientes/compras` | `api_clientes_compras()` | 2092 | `login_required` |
| POST | `/api/clientes/foto` | `api_clientes_foto_upload()` | 2109 | `login_required` |
| POST | `/api/clientes/importar-ib` | `api_clientes_importar_ib()` | 2148 | `login_required` |
| POST | `/api/clientes/importar-compras` | `api_clientes_importar_compras()` | 2271 | `login_required` |
| POST | `/api/clientes/ib-pdf` | `api_clientes_ib_pdf()` | 1769 | `login_required` |

### Usuarios (admin)
| Método | Ruta | Función | Línea | Decorador |
|---|---|---|---|---|
| GET | `/api/usuarios` | `api_usuarios()` | 471 | `admin_required` |
| POST | `/api/usuarios` | `api_usuario_add()` | 476 | `admin_required` |
| PUT | `/api/usuarios/<uid>` | `api_usuario_edit(uid)` | 507 | `admin_required` |
| DELETE | `/api/usuarios/<uid>` | `api_usuario_delete(uid)` | 540 | `admin_required` |
| POST | `/api/usuarios/<uid>/cambiar-password` | `api_cambiar_password(uid)` | 550 | `login_required` |

### Reportes
| Método | Ruta | Función | Línea | Decorador |
|---|---|---|---|---|
| GET | `/reportes` | `reportes()` (vista) | 2715 | `login_required` |
| GET | `/api/reportes` | `api_reportes()` | 2729 | `login_required` |
| GET | `/api/reportes/exportar` | `api_reportes_exportar()` | 2776 | `login_required` |
| GET | `/api/reportes/diagnostico` | `api_reportes_diagnostico()` | 2652 | `admin_required` |

### AFIP Import
| Método | Ruta | Función | Línea | Decorador |
|---|---|---|---|---|
| POST | `/api/importar-afip` | `api_importar_afip()` | 2865 | `login_required` |
| POST | `/api/eliminar-por-pv` | `api_eliminar_por_pv()` | 3017 | `login_required` |

### Admin / Sistema
| Método | Ruta | Función | Línea | Decorador |
|---|---|---|---|---|
| GET | `/admin` | `admin()` (vista) | 3205 | `admin_required` |
| GET | `/admin/backup` | `admin_backup()` | 3130 | `login_required` (admin o `puede_backup`) |
| POST | `/admin/restore` | `admin_restore()` | 3169 | `admin_required` |
| POST | `/generar-csr` | `generar_csr()` | 2518 | `admin_required` |
| GET | `/api/check-update` | `api_check_update()` | 3094 | `login_required` |

---

## Funciones helper principales de app.py

| Función | Línea | Propósito |
|---|---|---|
| `_inject_version()` | 44 | Context processor: inyecta `app_version` en todos los templates |
| `_str_cae(v)` | 88 | Convierte CAE numérico a string limpio sin decimales |
| `_mes_actual()` | 100 | Retorna mes actual como `YYYY-MM` |
| `_carpeta_empresa(cuit, mes)` | 104 | Retorna y crea `uploads/{CUIT}/{YYYY-MM}/` |
| `_upload_path(empresa_id, mes)` | 113 | Path a `facturas.xlsx` de empresa/mes |
| `_resultado_path(empresa_id, mes)` | 118 | Path a `facturas_resultado.xlsx` de empresa/mes |
| `_empresa_urls(empresa)` | 131 | Retorna `(wsaa_url, wsfe_wsdl)` según flag `homologacion` |
| `_get_current_user()` | 136 | Lee `session['user_id']` y busca en UsuarioRepository |
| `_user_empresas(user)` | 142 | Lista empresas accesibles (admin=todas, otros=filtradas) |
| `_user_can_access(user, empresa_id)` | 148 | **SEGURIDAD**: chequeo de acceso obligatorio en todos los endpoints |
| `_unique_id(base, exists_fn)` | 154 | Genera ID único desde nombre, agrega UUID si hay colisión |
| `_clientes_path(empresa_id)` | 164 | Path a `clientes/{empresa_id}.json` |
| `_load_clientes(empresa_id)` | 167 | Carga base de clientes como dict `{cuit: {...}}` |
| `_save_clientes(empresa_id, clientes)` | 176 | Guarda clientes ordenados por nombre |
| `_get_cliente(empresa_id, doc_nro)` | 182 | Busca un cliente por CUIT/doc_nro |
| `_compras_path(empresa_id)` | 189 | Path a `compras/{empresa_id}.json` |
| `_load_compras(empresa_id)` | 192 | Carga datos de compras como lista |
| `_save_compras(empresa_id, compras)` | 199 | Guarda compras |
| `_init_admin()` | 207 | Crea usuario admin/admin123 si no hay usuarios |
| `_guardar_resultado(src, dest, resultados)` | 749 | **CRÍTICO**: Append de resultados al Excel con colores |
| `_emitir_comprobante_asociado(tipo_map, label, ...)` | 953 | Lógica compartida para emitir NC/ND asociada |
| `_load_email_config()` | 1322 | Carga SMTP global de `email_config.json` |
| `_save_email_config(cfg)` | 1329 | Guarda SMTP global |
| `_load_ai_config()` | 1365 | Carga config IA de `ai_config.json` |
| `_save_ai_config(cfg)` | 1378 | Guarda config IA |
| `_parse_ib_pdf_regex(text, tipo)` | 1488 | Parser regex para PDFs de AFIP Ingresos Brutos |
| `_extract_pdf_text(file_bytes)` | 1607 | Extrae texto de un PDF |
| `_ai_post_with_retry(...)` | 1625 | POST HTTP con reintentos para API de IA |
| `_call_ai_extract(text, tipo, file_bytes)` | 1649 | Llama servicio IA para extraer datos de documento |
| `_tipo_grupo(tipo_cbte)` | 2575 | Clasifica tipo → `'factura'` / `'nc'` / `'nd'` |
| `_leer_registros_reporte(empresa_id, desde, hasta, cliente, tipo)` | 2581 | Lee todos los resultados de todos los meses, filtra, deduplica por CAE |
| `_sf(v)` | dentro de 2581 | Helper para NaN: `float(v)` o `0.0` si NaN |
| `_afip_doc_tipo(s)` | 2847 | Parsea tipo de documento de string AFIP a int |
| `_afip_tipo_cbte(s)` | 2850 | Parsea tipo de comprobante de string AFIP a int |
| `_afip_alicuota(row)` | 2854 | Extrae alícuota IVA de fila de importación AFIP |

---

## Modelo de datos de empresa

Campos guardados en `empresas.json` por cada empresa:

```json
{
  "id": "string (slug del nombre)",
  "nombre": "string",
  "cuit": "11 dígitos sin guiones",
  "cert": "ruta al .crt (relativa a certificados/)",
  "key": "ruta al .key (relativa a certificados/)",
  "homologacion": false,
  "domicilio": "",
  "telefono": "",
  "localidad": "",
  "ing_brutos": "",
  "inicio_actividades": "",
  "matricula": "",
  "logo_path": "ruta absoluta o vacío",
  "smtp_server": "",
  "smtp_port": 587,
  "smtp_user": "",
  "smtp_password": "",
  "smtp_ssl": false,
  "nombre_remitente": ""
}
```

**Al agregar un campo nuevo a la empresa — 6 pasos obligatorios:**
1. Agregar en `api_empresa_add` (POST, línea 306)
2. Agregar en `api_empresa_edit` (PUT, línea 346) — si es contraseña: solo actualizar si NO viene enmascarada con `•`
3. Agregar el input en el form de empresa en `templates/admin.html`
4. Poblar en `editarEmpresa()` del JS en admin.html
5. Limpiar en `limpiarForm()` del JS en admin.html
6. Incluir en el `body` del submit del form en admin.html

---

## Modelo de datos de usuario

```json
{
  "id": "string (slug del username)",
  "username": "string",
  "password_hash": "werkzeug pbkdf2:sha256 hash",
  "nombre": "string (nombre visible)",
  "role": "admin | usuario",
  "empresas": ["empresa_id_1", "empresa_id_2"],
  "puede_backup": false
}
```

- `admin` puede acceder a todas las empresas y al panel de administración
- `usuario` solo accede a las empresas listadas en `empresas[]`
- `puede_backup` permite descargar backup sin ser admin
- Se crea automáticamente `admin/admin123` si no hay usuarios al iniciar

---

## Integración AFIP — Detalle completo

### Flujo de autenticación (wsaa.py)

```
1. get_ticket(service, cert_path, key_path, wsaa_url, cuit)
2. → Chequea cache (wsaa_cache.json + memoria)
3. → Si no hay token válido:
   a. _get_accurate_time() → obtiene hora precisa de internet (Google/Microsoft/Cloudflare)
   b. _generate_tra(service) → XML con generationTime/expirationTime (12h, zona AR -03:00)
   c. _sign_tra(tra, cert, key) → firma con OpenSSL smime SHA-256
   d. SOAP request a WSAA LoginCms
   e. Parsea XML → token, sign, expiry
   f. Guarda en cache (hasta 10 min antes del vencimiento)
4. → Retorna (token, sign)
```

**Cache:** Clave = `{cuit}_{service}`. Cada empresa tiene su propio token. Se guarda en archivo `wsaa_cache.json` y en memoria `_cache`.

**Corrección de reloj:** `_get_accurate_time()` consulta HTTP Date headers de servidores públicos. Si el reloj local difiere más de 30 segundos, usa la hora del servidor. Esto es **crítico** porque AFIP rechaza requests con timestamps desfasados.

**Errores comunes:**
- `generationTime posee formato o dato inválido` → Reloj de Windows desincronizado
- `alreadyAuthenticated` → Token todavía vigente, esperar unos minutos
- `Computador no autorizado` → Certificado no tiene el servicio autorizado en AFIP

### Facturación electrónica (wsfe.py)

```python
# Obtener último comprobante autorizado
get_ultimo_comprobante(client, auth, punto_venta, tipo_cbte) → int

# Procesar un comprobante
procesar_comprobante(client, auth, cuit, punto_venta, tipo_cbte, comp, nro, cbtes_asoc=None)
```

**Detalles de `procesar_comprobante`:**
- Facturas tipo C (11, 12, 13): monto va en `ImpNeto`, NO se envía sección IVA
- IVA 0%: monto va en `ImpOpEx` (operaciones exentas)
- Concepto 2 o 3 (servicios): agrega fechas `FchServDesde`, `FchServHasta`, `FchVtoPago`
- Para NC/ND: se envía `CbtesAsoc` con referencia al comprobante original
- `CondicionIVAReceptorId` se deriva del `doc_tipo` si no viene explícito

**Alícuotas IVA:**
```python
ALICUOTA_ID = {0: 3, 10.5: 4, 21: 5, 27: 6}
```

**TLS Legacy:** Usa `_LegacyTLSAdapter` con `SECLEVEL=1` porque los servidores de AFIP usan claves DH pequeñas.

### Padrón AFIP (wspadron.py)

```python
consultar_persona(token, sign, cuit_rep, cuit_consulta, wsdl) → dict
```

Retorna: `{cuit, tipo, razon_social, domicilio, estado, condicion_iva}`

**Condición IVA:**
- `datosMonotributo` → "Responsable Monotributo"
- `datosRegimenGeneral` con impuesto 30 → "IVA Responsable Inscripto"
- Impuesto 32 → "IVA Sujeto Exento"
- Default → "Consumidor Final"

### URLs AFIP (config.py)

```python
WSAA_URL_PROD    = "https://wsaa.afip.gov.ar/ws/services/LoginCms"
WSAA_URL_HOMO    = "https://wsaahomo.afip.gov.ar/ws/services/LoginCms"
WSFE_WSDL_PROD   = "https://servicios1.afip.gov.ar/wsfev1/service.asmx?WSDL"
WSFE_WSDL_HOMO   = "https://wswhomo.afip.gov.ar/wsfev1/service.asmx?WSDL"
PADRON_WSDL_PROD = "https://aws.afip.gov.ar/sr-padron/webservices/personaServiceA5?wsdl"
PADRON_WSDL_HOMO = "https://awshomo.afip.gov.ar/sr-padron/webservices/personaServiceA5?wsdl"
```

Selección automática en `_empresa_urls(empresa)`: si `empresa['homologacion']` es True → homo, sino → prod.

---

## Repository Pattern (repository.py)

Dos clases con `@classmethod`, todas operaciones sobre JSON files:

### EmpresaRepository (empresas.json)
```python
get_all() → list[dict]
get_by_id(empresa_id) → dict | None
get_by_cuit(cuit) → dict | None
filter_by_ids(ids) → list[dict]
cuit_exists(cuit, exclude_id) → bool
id_exists(empresa_id) → bool
add(empresa) → dict
update(empresa_id, fields) → dict | None
delete(empresa_id) → bool
```

### UsuarioRepository (usuarios.json)
```python
get_all() → list[dict]           # incluye password_hash
get_all_public() → list[dict]    # excluye password_hash
get_by_id(uid) → dict | None
get_by_username(username) → dict | None
username_exists(username, exclude_id) → bool
count() → int
add(usuario) → dict
update(uid, fields) → dict | None
delete(uid) → bool
```

**Diseño para migración:** Solo este archivo necesita reescribirse para pasar a base de datos.

---

## Generación de PDF (factura_pdf.py)

```python
generar_pdf(empresa, registro, resultado, cliente=None, forma_pago='') → io.BytesIO
```

**Genera un PDF A4 con dos páginas:** ORIGINAL y DUPLICADO.

**Secciones del PDF:**
1. Header: logo (si existe) + letra del comprobante en recuadro + número + fecha
2. Datos del emisor: nombre, CUIT, domicilio, condición IVA, IIBB
3. Datos del receptor: razón social, CUIT, domicilio, condición IVA
4. Detalle: descripción del concepto + montos
5. Totales: Neto, IVA, Total
6. "SON PESOS..." (monto en letras)
7. Matrícula (si la empresa tiene)
8. QR de AFIP + CAE + Vencimiento CAE

**Concepto de facturación personalizable:**
- Default: se usa `CONCEPTO_NOM = {1:'Productos', 2:'Honorarios profesionales', 3:'Productos y Servicios'}`
- Custom: se puede pasar `descripcion` en el registro para texto libre
- En el PDF endpoint (`/pdf/<empresa_id>/<fila>`): acepta `?descripcion=` como query param
- En `/imprimir`: acepta `descripcion` en el JSON body
- El frontend muestra un modal antes de imprimir donde el usuario puede editar el concepto

**Tablas de referencia internas:**
```python
TIPO_NOMBRE = {1:'Factura A', 6:'Factura B', ...}
TIPO_LETRA  = {1:'A', 2:'A', 3:'A', 6:'B', 7:'B', 8:'B', 11:'C', ...}
DOC_NOMBRE  = {80:'CUIT', 86:'CUIL', 96:'DNI', 99:'Doc. No Informado'}
CONCEPTO_NOM = {1:'Productos', 2:'Honorarios profesionales', 3:'Productos y Servicios'}
IVA_EMISOR  = {1:'IVA Responsable Inscripto', 6:'Responsable Monotributo', 11:'Responsable Monotributo'}
```

---

## Flujo de facturación completo (secuencia)

```
1. Usuario selecciona empresa  →  card-empresa  →  POST /api/empresa-activa
2. Upload Excel  →  POST /upload  →  valida columnas  →  preview en card-preview
3. Confirmar  →  POST /procesar:
   a. Para cada fila del Excel:
      - wsaa.get_ticket() → obtiene token
      - wsfe.get_ultimo_comprobante() → siguiente número
      - wsfe.procesar_comprobante() → envía a AFIP
      - Registra resultado (aprobado/rechazado/observado)
   b. _guardar_resultado() → append al Excel de resultados
   c. Retorna resultados al frontend → card-result
4. Desde card-result el usuario puede:
   - Imprimir PDF (con modal de concepto editable)
   - Enviar por email
   - Emitir NC asociada
   - Emitir ND asociada
   - Descargar Excel de resultados
5. "Nueva facturación"  →  vuelve a card-upload (con btn "Ver resultados" visible)
6. Selector de mes en card-result  →  GET /api/resultados-mes?mes=YYYY-MM
```

### Guardado de resultados (_guardar_resultado)

**CRÍTICO — Reglas:**
- Copia el Excel fuente como base si no existe el destino
- Escribe SIEMPRE por nombre de columna (nunca por posición)
- Colores: verde (APROBADO), rojo (RECHAZADO), amarillo (OBSERVADO)
- Las columnas extra del template (forma_pago, email) se preservan

---

## Importación desde AFIP (/api/importar-afip)

Permite importar comprobantes emitidos directamente en AFIP (no por nuestro sistema).

**Flujo:**
1. Usuario sube Excel "Mis_Comprobantes_Emitidos" descargado de AFIP
2. Sistema parsea cada fila: punto_venta, tipo_cbte, nro_cbte, doc, importes, CAE
3. Para cada fila:
   - Determina el mes del comprobante
   - Busca si ya existe en `facturas_resultado.xlsx` de ese mes (por CAE)
   - Si es duplicado → skip
   - Si es nuevo → append a la hoja correspondiente
4. **Escribe por NOMBRE de columna** (vals_map con dest_hdrs), no por posición
5. Retorna conteo de importados vs duplicados

**Bug histórico (corregido en v1.19.2):** La importación antes escribía por posición de columna (1-16), pero el Excel de resultados puede tener columnas extra (forma_pago, email) intercaladas. Esto causaba que los datos importados cayeran en columnas incorrectas y no aparecieran en reportes.

---

## Sistema de reportes

### Lectura de datos (_leer_registros_reporte)

1. Recorre TODOS los meses de la empresa (`uploads/{CUIT}/*/facturas_resultado.xlsx`)
2. Filtra por rango de meses `desde`-`hasta`
3. Lee cada Excel, extrae registros con `_sf()` para sanitizar NaN
4. Deduplica por CAE (un mismo CAE puede aparecer en dos meses por import)
5. Filtra por cliente y tipo si se especifican
6. Retorna lista de registros

### Cálculo de totales (api_reportes)

```python
sum_fc = sum(imp_total de facturas)
sum_nc = sum(imp_total de notas de crédito)
sum_nd = sum(imp_total de notas de débito)
neto = sum_fc - sum_nc + sum_nd
```

**Bug histórico (corregido en v1.19.1):** Celdas vacías en Excel se leían como NaN de pandas, que no es JSON válido. Se agregó `_sf()` que convierte NaN a 0.0.

### Exportación

`/api/reportes/exportar` genera un Excel con los mismos datos filtrados.

---

## Sistema de email

### Prioridad de configuración

1. **Por empresa** (`empresas.json` → campos `smtp_*`): tiene prioridad
2. **Global** (`email_config.json` vía `/api/config-email`): fallback

```python
if empresa.get('smtp_server') and empresa.get('smtp_user') and empresa.get('smtp_password'):
    cfg = {campos de la empresa}
else:
    cfg = _load_email_config()
```

### Envío individual vs masivo

- `/api/enviar-factura` → envía UN comprobante por email
- `/api/enviar-todos` → envía TODOS los comprobantes aprobados del mes que tengan email

---

## Sistema de clientes

Cada empresa tiene su propia base de clientes en `clientes/{empresa_id}.json`.

**Estructura de cliente:**
```json
{
  "cuit": "20123456789",
  "nombre": "Razón Social",
  "domicilio": "Dirección",
  "estado": "ACTIVO",
  "condicion_iva": "IVA Responsable Inscripto"
}
```

**Funcionalidades:**
- Importar desde ventas del sistema (sync automático)
- Importar desde Excel
- Consultar padrón AFIP por CUIT
- Importar retenciones IB desde PDF de AFIP
- Importar compras
- Ver ventas y compras por cliente
- Fotos de clientes (almacenadas en `static/clientes/`)

---

## Estructura de templates — cards y navegación

### index.html (facturación principal)

| Card ID | Cuándo se muestra |
|---|---|
| `card-empresa` | Al entrar / al cambiar empresa |
| `card-upload` | Después de elegir empresa / "Nueva facturación" |
| `card-preview` | Después de subir Excel exitosamente |
| `card-result` | Después de enviar a ARCA / al cargar resultados del mes |

**Modal `modal-pdf`:** Se muestra antes de imprimir un PDF. Permite editar el "Concepto de facturación" (default: según tipo de concepto AFIP). El texto editado se envía como `descripcion`.

**Funciones JS clave:**
- `cargarResultadosMes(mes='')` — carga resultados, actualiza selector de mes
- `cargarSelectorMeses()` — puebla `<select id="sel-mes">` con meses disponibles
- `renderResultados(data)` — dibuja la tabla de resultados
- `show(id)` / `hide(id)` — mostrar/ocultar cards
- `imprimirPDF(idx)` — abre modal de concepto antes de generar PDF
- `_CONCEPTO_NOM = {1:'Productos', 2:'Honorarios profesionales', 3:'Productos y Servicios'}`

### admin.html (administración)
- CRUD de empresas (con formulario completo)
- CRUD de usuarios
- Configuración de email SMTP global
- Configuración de IA
- Generación de CSR para AFIP
- Backup/Restore

### reportes.html
- Filtros: empresa, fecha desde/hasta, tipo, cliente
- Tabla de resultados con totales
- Exportar a Excel

### clientes.html
- Lista de clientes por empresa
- Importar, sincronizar, consultar padrón
- Detalle de ventas/compras por cliente

### login.html
- Login simple con usuario/contraseña

### error.html
- Muestra errores con código y mensaje

---

## Mecanismo de actualización

### Flujo automático (Windows)

```
1. Usuario ejecuta iniciar_arca.vbs (acceso directo)
2. VBS lee VERSION local y remota de GitHub
3. Si difieren → ejecuta actualizar.ps1 -AutoReiniciar
4. actualizar.ps1:
   a. Detiene procesos arca/py
   b. git fetch origin {BRANCH}
   c. git checkout origin/{BRANCH} -- {lista de archivos}
   d. Muestra nueva versión
   e. Si -AutoReiniciar: relanza servidor + abre browser
5. Si no hay actualización → inicia servidor normalmente
```

### Archivos actualizados por actualizar.ps1

```
VERSION, app.py, factura_pdf.py, wsfe.py, wsaa.py, config.py,
repository.py, openssl_util.py, wspadron.py, iniciar_arca.vbs,
crear_acceso_directo.bat, actualizar.bat, actualizar.ps1,
templates/admin.html, templates/index.html, templates/reportes.html,
templates/login.html, templates/error.html, templates/clientes.html
```

**IMPORTANTE:** Si agregás un archivo nuevo que debe actualizarse en la PC del usuario, **debés agregarlo a la lista de `actualizar.ps1`** (array `$archivos` aproximadamente línea 50).

### Los archivos de datos NUNCA se tocan por el actualizador

`empresas.json`, `usuarios.json`, `email_config.json`, `ai_config.json`, `wsaa_cache.json`, `uploads/`, `certificados/`, `clientes/`, `compras/` → NO están en git y NO se actualizan.

---

## Chequeo de versión desde la app

`GET /api/check-update` → compara `APP_VERSION` con la versión en GitHub (cacheada 24h). Retorna `{current, latest, update_available}`.

---

## Invariantes críticos — NUNCA violar

- **Excel: append-only.** Los archivos de resultados solo reciben filas nuevas. Nunca `df.to_excel()` sin primero verificar que es una fila nueva.
- **Escribir por NOMBRE de columna.** Nunca por posición. Las columnas extra (forma_pago, email) alteran las posiciones.
- **CUIT en rutas.** La carpeta de cada empresa es `uploads/{CUIT}/`. Si el CUIT cambia, los archivos históricos quedan en la carpeta vieja.
- **`_tipo_grupo()`** debe cubrir todos los tipos. Si AFIP agrega tipos nuevos, agregar a `_TIPOS_*` y `TIPO_NOMBRE`.
- **Contraseña SMTP enmascarada.** Si el campo llega con `•`, no sobreescribir la contraseña existente.
- **Seguridad en logo-preview.** Siempre `os.path.realpath(path).startswith(BASE)` antes de servir un archivo.
- **`_user_can_access(user, empresa_id)`** en TODOS los endpoints que operan sobre datos de una empresa.
- **NaN → 0.0.** Siempre sanitizar valores numéricos del Excel con `_sf()` antes de retornar como JSON.
- **No modificar datos de facturación que se envían a AFIP.** Solo el usuario decide qué va en la factura.

---

## Problemas conocidos y soluciones aplicadas

### Reloj desincronizado (v1.18.2)
- **Síntoma:** `generationTime posee formato o dato inválido` al facturar
- **Causa:** Windows Update desincroniza el reloj
- **Solución:** `_get_accurate_time()` en wsaa.py obtiene hora de internet

### NaN en reportes (v1.19.1)
- **Síntoma:** `SyntaxError: Unexpected token 'N'` al abrir reportes
- **Causa:** Celdas vacías en Excel → NaN de pandas → JSON inválido
- **Solución:** `_sf()` helper que convierte NaN a 0.0

### Importación AFIP en columnas incorrectas (v1.19.2)
- **Síntoma:** Comprobantes importados no aparecen en reportes, montos incorrectos
- **Causa:** Import escribía por posición de columna, pero el Excel tiene columnas extra
- **Solución:** Cambió a escritura por nombre de columna con `dest_hdrs` mapping

### Padrón "Computador no autorizado"
- **Síntoma:** `Computador no autorizado a acceder al servicio` al consultar padrón
- **Causa:** Certificado no tiene servicio `ws_sr_padron_a5` autorizado en AFIP
- **Solución:** El usuario debe autorizar el servicio en AFIP con clave fiscal

---

## Versionado

El archivo `VERSION` (en la raíz) contiene la versión actual en formato `MAJOR.MINOR.PATCH`.

| Tipo de cambio | Qué hacer |
|---|---|
| Solo bugs corregidos | Incrementar PATCH: `1.0.0 → 1.0.1` |
| Feature nueva / mejora visible | Incrementar MINOR: `1.0.0 → 1.1.0` |
| Cambio estructural / breaking | Incrementar MAJOR: `1.0.0 → 2.0.0` |

**Proceso para publicar una nueva versión:**

1. Editar el archivo `VERSION` con el número nuevo
2. Hacer commit: `git commit -am "Release vX.Y.Z"`
3. Crear tag: `git tag vX.Y.Z`
4. Push: `git push && git push --tags`
5. El actualizador en la PC descarga `VERSION` y muestra el número al terminar

**La versión aparece en:**
- Footer de cada pantalla (via `{{ app_version }}`)
- Mensaje de cierre de `actualizar.ps1`
- Variable de Flask: `APP_VERSION`

---

## Branch y despliegue

- Branch de desarrollo: `claude/new-pc-download-setup-5AF1K`
- Repo: `frodriguez77/Arca-Facturacion`
- PC del usuario: `D:\Arca-Facturacion`
- El actualizador SIEMPRE descarga del branch, NO de main
- **NO hacer merge a main** — el usuario solo trabaja con el branch

---

## Checklist antes de hacer un PR / push

- [ ] ¿Rompí alguna funcionalidad existente?
- [ ] ¿Agregué campos a empresa? → Seguí los 6 pasos del modelo de datos
- [ ] ¿Nuevo endpoint? → Agregarlo al mapa de rutas en este archivo
- [ ] ¿Nuevo archivo? → Agregarlo a `actualizar.ps1` si debe actualizarse en la PC
- [ ] ¿Toco Excel? → Solo append, siempre por nombre de columna
- [ ] ¿Toco logo/archivo? → Verificar path dentro de BASE
- [ ] ¿Toco autenticación? → `_user_can_access` en todos los endpoints
- [ ] ¿Python válido? → `python3 -c "import ast; ast.parse(open('app.py').read())"`
- [ ] ¿Valores numéricos del Excel? → Sanitizar con `_sf()` para evitar NaN
- [ ] ¿Es una nueva versión? → Actualizar `VERSION` y crear tag git
