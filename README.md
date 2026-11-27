# Matriz SST · Ciclorrutas

Aplicativo web para la toma de información SST en campo del proyecto de ciclorrutas (contrato ICCU 1246 de 2023):

- **Encuesta** paso a paso para el celular: personal en campo, reuniones y recorridos, y señalización PMT.
- **Dashboard** del estado del proyecto, que se actualiza cada 30 segundos.
- **Matriz** con las tres hojas, edición de registros y exportación a Excel.
- **Mapa** de tramos y subtramos con el trazado del KMZ y los subtramos de la programación de obra.

Funciona en el navegador y no requiere cuenta de Claude ni de GitHub. Los registros se guardan en un **Google Sheet** a través de un Apps Script. Para entrar se pide el nombre de la persona y la **clave del equipo**.

## Puesta en marcha (una sola vez)

### 1. Google Sheet y Apps Script
1. Crea un Google Sheet nuevo, por ejemplo con el nombre «Matriz SST – registros».
2. Ve a **Extensiones → Apps Script**, borra el contenido y pega el archivo [`apps-script/Code.gs`](apps-script/Code.gs).
3. En la función `configurar()`, cambia las dos claves:
   - `CLAVE_EQUIPO`: la usa el personal de campo.
   - `CLAVE_ADMIN`: la usa coordinación; además permite cambiar la estructura (campos, subtramos, tramos en stand by).
4. Ejecuta `configurar` (botón ▶) y acepta los permisos. Se crean las hojas *Campo SST*, *Reuniones y recorridos*, *PMT* y *_config*.
5. Ve a **Implementar → Nueva implementación → Aplicación web** y configúrala así:
   - **Ejecutar como:** Yo
   - **Quién tiene acceso:** Cualquier usuario
6. Copia la URL que termina en `/exec`.

### 2. Conectar el aplicativo
Pega esa URL en [`config.js`](config.js):

```js
window.SST_CONFIG = { apiUrl: "https://script.google.com/macros/s/XXXX/exec" };
```

Guarda el cambio en el repositorio. GitHub Pages publica la nueva versión en uno o dos minutos.

### 3. Cargar registros anteriores (opcional)
Entra con la clave de coordinación y ve a **Matriz → ⚙ Estructura → Importar registros (.xlsx)**. Acepta dos tipos de archivo:
- La matriz original (*MATRIZ SST – VARIOS.xlsx*).
- Un Excel exportado desde el aplicativo.

## Uso diario
- Comparte el enlace de GitHub Pages y la clave del equipo con el personal de campo.
- Cada encuesta agrega una fila en el Google Sheet, con el nombre de quien la reportó en `_createdBy`.
- Para cambiar la clave, edítala en `configurar()` y vuelve a ejecutar la función. Quienes tengan la clave anterior deberán ingresar de nuevo.

## Archivos
| Archivo | Qué es |
|---|---|
| `index.html` | El aplicativo, generado con `build.ps1` a partir de `matriz-sst.html` |
| `config.js` | URL del Apps Script |
| `apps-script/Code.gs` | API que guarda y lee los registros en el Google Sheet |
| `build.ps1` | Regenera `index.html` cuando cambia el aplicativo |

## Privacidad
Este repositorio es público: cualquiera puede ver el código, los subtramos y el trazado. Los **registros** quedan solo en el Google Sheet y únicamente se pueden leer o escribir con la clave del equipo.
