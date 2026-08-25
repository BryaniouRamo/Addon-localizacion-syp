# Addon Localización Ramo EC - Generador ATS y Carga XML

Este proyecto es un **Add-on para SAP Business One (versión para SAP HANA)** desarrollado en **C# y .NET Framework** utilizando el SDK de SAP (UI API y DI API). Está diseñado específicamente para cubrir los requerimientos de localización fiscal de **Ecuador (SRI)**, ofreciendo automatización en la generación de anexos transaccionales y la importación de comprobantes electrónicos.

---

## 🚀 Características Principales

### 1. Generador ATS (Anexo Transaccional Simplificado)
* **Extracción Automatizada**: Consulta y procesa datos directamente desde SAP HANA utilizando procedimientos almacenados específicos (como `SYP_SP_SRI_ATS_REPORTE_COMPRAS` y similares).
* **Módulos Soportados**:
  * **Compras**: Detalle de adquisiciones, retenciones y reembolsos.
  * **Ventas y Exportaciones**: Resumen y desglose de transacciones comerciales y exportaciones.
  * **Anulados**: Registro de comprobantes físicos o electrónicos que fueron anulados en el periodo.
* **Estructura XML SRI**: Genera y valida el archivo XML final conforme a las especificaciones vigentes del Servicio de Rentas Internas (SRI).

### 2. Carga y Descarga de XML (Comprobantes Electrónicos)
* **Descarga Automatizada**: Integra automatización con **Selenium WebDriver** para conectarse al portal del SRI y descargar de manera automatizada los comprobantes recibidos/emitidos.
* **Procesamiento e Importación**: Lee y procesa archivos XML de facturas, notas de crédito y retenciones electrónicas para ingresarlos de manera ágil a SAP Business One.
* **Conexión Web Service**: Incluye conexión por Web Service con los servidores de autorización del SRI (`AutorizacionComprobantesOfflineService`) para la validación y consulta de comprobantes en tiempo real.

---

## 🛠️ Tecnologías y Librerías Utilizadas

* **Lenguaje**: C# (.NET Framework)
* **SDK de SAP B1**: SAPbouiCOM (UI API) y SAPbobsCOM (DI API) usando el Framework de formularios `.b1f`.
* **Base de Datos**: SAP HANA (Cliente e integración mediante `Sap.Data.Hana`).
* **Automatización**: Selenium WebDriver (`OpenQA.Selenium`, `OpenQA.Selenium.Chrome`).
* **Formatos**: XML, Serialización XML de clases C#.

---

## 📂 Estructura del Proyecto

* **`Ats/`**: Directorio principal del Add-on.
  * **`Ats.csproj`**: Archivo de proyecto de Visual Studio.
  * **`Form1.b1f` / `Form1.b1f.cs`**: Formulario del Generador ATS en SAP.
  * **`CargaXML.b1f` / `CargaXML.b1f.cs`**: Formulario de carga y automatización de descarga de XML.
  * **`AutorizacionForm.b1f` / `AutorizacionForm.b1f.cs`**: Gestión y consulta de autorizaciones de documentos.
  * **`Entities/`**: Clases que representan el modelo de datos para serialización del XML del ATS (Compras, Ventas, Exportaciones, Iva, etc.).
  * **`SRI/`**: Lógica de integración y automatización con el portal del SRI utilizando Selenium (`SriUtil.cs`).
  * **`Utils/`**: Clases de utilidad para conexión a bases de datos (`Database.cs`), validaciones y logs.
  * **`Connected Services/`**: Web Services configurados para la consulta y autorización offline con el SRI.

---

## ⚠️ Requisitos Importantes para el Despliegue

### 1. Base de Datos (SAP HANA)
El Add-on depende de la existencia de procedimientos almacenados en la base de datos del tenant (por ejemplo, `SYP_SP_SRI_ATS_REPORTE_COMPRAS`). Asegúrate de que estos SP estén creados y actualizados en la base de datos de SAP HANA.

### 2. Tabla de Parámetros (`@LVS_PARAMS`)
El Add-on almacena y lee su configuración desde la tabla definida por usuario (UDT) `@LVS_PARAMS` en SAP Business One. Esta tabla debe estar creada e inicializada con los parámetros correspondientes para el correcto funcionamiento del Add-on (URLs de Web Services, rutas por defecto, etc.).

### 3. Automatización de Chrome (Selenium)
La funcionalidad de descarga desde el portal del SRI requiere de una versión portátil de Google Chrome y su correspondiente `chromedriver.exe`.
* **Nota de repositorio**: Por temas de espacio (límite de archivos de GitHub), la carpeta `GoogleChromePortable` ha sido excluida del repositorio (añadida al archivo `.gitignore`).
* **Instalación**: Debes colocar la carpeta `GoogleChromePortable` y el ejecutable `chromedriver.exe` compatible con la versión de Chrome en el directorio de ejecución del Add-on (`StartupPath` de la aplicación).

---

## 💻 Ejecución y Depuración

1. Abre la solución `Ats.sln` en **Visual Studio**.
2. Para ejecutar localmente desde Visual Studio, asegúrate de tener el cliente de SAP Business One abierto.
3. Configura el proyecto `Ats` como proyecto de inicio.
4. Pasa la cadena de conexión de desarrollo provista por SAP Business One en los argumentos de depuración (o ejecuta el proyecto y el SDK se conectará automáticamente al cliente de SAP activo en la sesión).
5. Compila en modo `Release` para empaquetar y generar el instalador del Add-on (`.ard`) para su distribución final.
