# Automatización de WhatsApp con UiPath

Proyecto RPA en **UiPath Studio** para enviar mensajes personalizados de WhatsApp de forma automática leyendo los destinatarios y textos desde un archivo de Excel (`Numeros.xlsx`).

> 📺 **Video tutorial completo:** [Automatiza WhatsApp con UiPath (RPA gratis, 0 tokens)](https://youtu.be/F8CPb4tIgmI)

---

## Requisitos previos y descargas

Antes de ejecutar el proyecto, instala y configura lo siguiente:

1. **UiPath Automation Cloud / Studio Community**
   - **Windows:** [Descargar UiPathPlatform.msi](https://download.uipath.com/connected-installer/latest/community/UiPathPlatform.msi)
   - **macOS:** [Descargar UiPathPlatformCommunity.pkg](https://download.uipath.com/connected-installer-macos/latest/community/UiPathPlatformCommunity.pkg)
2. **Extensión de Chrome oficial de UiPath**
   - [UiPath Studio Web Automation (Chrome Web Store)](https://chromewebstore.google.com/detail/uipath-studio-web-automat/conkfbpnllelocpogdmbilgmnkabjfmf)
3. **Google Chrome** con la extensión anterior habilitada.
4. **WhatsApp Desktop** instalado y con la sesión iniciada.

---

## Configuración inicial

1. **Descarga o clona este repositorio** en tu equipo.
2. **Abre el proyecto en UiPath Studio** seleccionando `project.uiproj` (o `project.json`).
3. **Configura la ruta de tu archivo Excel:**
   - Abre `Main.xaml`.
   - En el panel de **Variables**, localiza la variable `RutaArchivo` (tipo `String`).
   - Reemplaza su valor predeterminado por la ruta absoluta donde tengas guardado `Numeros.xlsx` en tu computadora.
   - Ejemplo actual en el proyecto:
     ```text
     /Users/vruul/Documents/UiPath/Whatsapp/Numeros.xlsx
     ```
4. **Prepara el archivo `Numeros.xlsx`:**
   - Asegúrate de que los datos estén en la hoja **`Hoja1`** con encabezados en la primera fila (`AddHeaders = True`).
   - Estructura esperada de columnas:

   | Columna | Tipo | Descripción | Uso en `Main.xaml` |
   | :--- | :--- | :--- | :--- |
   | `ID` | Número | Identificador del registro | Referencia |
   | `Nombre` | Texto | Nombre del destinatario | Se concatena al inicio (`"Hola " + Nombre`) |
   | `Numero` | Número / Texto | Número de teléfono para el enlace `wa.me` | Construye la URL `https://wa.me/<Numero>` |
   | `Mensaje` | Texto | Cuerpo del mensaje a enviar | Se concatena después del nombre |
   | `Validacion` | Texto | Columna reservada para seguimiento | No modificada en esta versión |

   *Tip:* Para envíos internacionales o evitar errores de resolución en `wa.me`, incluye el código de país en `Numero` (por ejemplo, `52` para México seguido de los 10 dígitos).

5. **Verifica la aplicación de destino (si usas Windows):**
   - Este proyecto fue creado en **macOS** (`Target: Portable`, `.NET 10`) y los selectores de WhatsApp Desktop apuntan a `/Applications/WhatsApp.app/Contents/MacOS/WhatsApp` usando atributos de accesibilidad de macOS (`AXWindow`, `ChatBar_ComposerTextView`, `ChatBar_SendButton`).
   - Si ejecutas el bot en **Windows**, vuelve a indicar el destino en la tarjeta `Use Application/Browser` de WhatsApp, así como en las actividades `Type Into` y `Click` para actualizar los selectores a la interfaz de Windows.

---

## Cómo funciona el flujo (`Main.xaml`)

1. **Lectura de Excel (`Read Range`):** Lee la hoja `Hoja1` desde la ruta definida en `RutaArchivo` y guarda los registros en la variable `DataTable` llamada `tb_Clientes`.
2. **Iteración (`For Each Row in Data Table`):** Recorre cada fila (`Registro`) de `tb_Clientes`.
3. **Apertura de chat (`Use Application/Browser` - Chrome):** Navega a `https://wa.me/` concatenado con `Registro("Numero").ToString` para abrir la conversación correspondiente.
4. **Enlace con WhatsApp (`Use Application/Browser` - WhatsApp):** Adjunta la ventana activa de WhatsApp Desktop en modo `HardwareEvents`.
5. **Escritura del mensaje (`Type Into`):** Escribe `"Hola " + Registro("Nombre").ToString + " " + Registro("Mensaje").ToString` en el campo de texto (`ChatBar_ComposerTextView`).
6. **Envío (`Click`):** Hace clic en el botón de enviar (`ChatBar_SendButton`, con ancla en `ChatBar_EmojiButton`).

---

## Detalles técnicos

Información tomada de `project.json`:

- **Nombre del proyecto:** `Whatsapp`
- **Versión:** `1.0.2`
- **Tipo:** `Process`
- **Punto de entrada:** `Main.xaml`
- **Lenguaje de expresiones:** `VisualBasic`
- **Target Framework:** `Portable` (`net10.0`)
- **UiPath Studio:** `26.0.204.0`

### Dependencias

- `UiPath.Excel.Activities` (`[3.6.0-preview]`)
- `UiPath.MicrosoftOffice365.Activities` (`[3.12.11]`)
- `UiPath.System.Activities` (`[26.6.0]`)
- `UiPath.Testing.Activities` (`[25.10.2]`)
- `UiPath.UIAutomation.Activities` (`[26.10.4]`)
- `UiPath.WebAPI.Activities` (`[2.4.0]`)

---

## Estructura del repositorio

```text
Whatsapp/
├── Main.xaml            # Flujo principal de automatización
├── Numeros.xlsx         # Plantilla de Excel con los datos de ejemplo
├── project.json         # Manifiesto y dependencias del proyecto
├── project.uiproj       # Descriptor del proyecto para UiPath Studio
├── entry-points.json    # Definición de puntos de entrada
├── .objects/            # Object Repository (versionar en Git)
├── .screenshots/        # Capturas de referencia de selectores (versionar en Git)
├── .settings/           # Configuración del proyecto (versionar en Git)
├── .gitignore           # Exclusiones de archivos locales/temporales
└── README.md            # Documentación del proyecto
```

---

## Notas y consideraciones

- **Datos de ejemplo:** El archivo `Numeros.xlsx` incluido contiene registros de demostración. Sustitúyelos antes de ejecutar un envío real.
- **Uso responsable:** Evita envíos masivos no solicitados o ráfagas continuas en intervalos muy cortos para reducir el riesgo de restricciones o bloqueos en tu cuenta de WhatsApp.
- **Columna `Validacion`:** Existe en la plantilla de Excel, pero en esta versión `Main.xaml` no escribe el estado de envío de vuelta en el archivo.

---

## Recurso adicional

Si necesitas ver el paso a paso de la instalación, configuración y ejecución, revisa el video:
**[Automatiza WhatsApp con UiPath (RPA gratis, 0 tokens)](https://youtu.be/F8CPb4tIgmI)**
