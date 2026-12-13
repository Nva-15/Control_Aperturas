# Control Aperturas · Buscador

Página para buscar al instante cualquier dato del Excel **CONTROL APERTURAS TI.xlsx** (Equipo de Infraestructura NGR), en **todas sus hojas, incluidas las ocultas**: históricos 2018–2025, detenidas/canceladas, copias antiguas y hojas de referencia.

Pensada para el día a día de TI: encontrar en segundos el segmento de red, el código AWS, «Tienda Sistemas», el usuario de interface, el storenum, el código SAP, etc., para configurar los servidores de las tiendas.

## Cómo funciona

- Es una página HTML independiente con el estilo del sistema Control NGR (colores vino/oro, Inter, Bootstrap Icons, modo claro y oscuro).
- **El Excel se lee solo en el navegador.** No se sube a ningún servidor y el repositorio no guarda datos (el `.gitignore` bloquea `.xlsx` y `.csv`).
- Los datos llegan **directo desde SharePoint** con el favorito «Enviar al buscador», o desde un Excel del equipo.
- No usa librerías: el lector de `.xlsx` está escrito a mano (`assets/lector-xlsx.js`).

## Puesta en marcha (recomendado: Microsoft 365)

1. Abre **https://nva-15.github.io/Control_Aperturas/** (Edge o Chrome).
2. Pulsa **Iniciar sesión con Microsoft 365**, pega el enlace del Excel la primera vez y entra con tu cuenta de NGR.
3. Desde entonces, al abrir la página el Excel se descarga solo y, mientras está abierta, revisa cambios cada minuto (solo descarga de nuevo si el archivo cambió).

Usa la aplicación **«Buscador de Aperturas TI»** registrada en Microsoft Entra ID (aplicación de página única, inquilino único, permiso delegado `Files.Read.All`, solo lectura). El inicio de sesión es OAuth 2.0 con PKCE: no hay secretos en el código. El Excel se pide a Microsoft Graph por su enlace compartido, así que basta con tener acceso al archivo. Microsoft renueva la sesión de las aplicaciones de página cada 24 h; la página lo hace sola con un redireccionamiento rápido.

## Alternativa: favorito «Enviar al buscador»

Basta con tener acceso al Excel en SharePoint (aunque sea solo al archivo y no a su carpeta). Se lee en modo lectura con tu propia sesión de Microsoft 365; no hace falta registrar aplicaciones ni pedir permisos.

1. Abre el buscador desde su dirección web: **https://nva-15.github.io/Control_Aperturas/** (Edge o Chrome).
2. Pulsa **Conectar con SharePoint** y pega el enlace del Excel (la dirección del navegador al abrirlo, o *Compartir → Copiar vínculo*).
3. Muestra la barra de favoritos (<kbd>Ctrl</kbd>+<kbd>Shift</kbd>+<kbd>B</kbd>) y **arrastra** el botón **Enviar al buscador** hasta ella. Solo la primera vez.
4. Para traer datos: pulsa **Actualizar desde SharePoint** → en la pestaña del Excel pulsa el favorito **Enviar al buscador** → los datos aparecen en el buscador.

El favorito también funciona al revés: si ya tienes el Excel abierto en SharePoint, púlsalo y se abre el buscador con los datos.

Los últimos datos recibidos se guardan en el navegador de tu equipo (IndexedDB) para verlos al instante la próxima vez; se puede desactivar en el diálogo de conexión.

> Al abrir `index.html` con doble clic (como archivo local) la conexión con SharePoint no funciona: el navegador no deja que SharePoint le envíe datos a un archivo local. En ese modo solo se puede usar un Excel del equipo.

### Alternativa: un Excel del equipo

**Usar un archivo del equipo** permite elegir un `.xlsx` (por ejemplo, una carpeta sincronizada con OneDrive). El buscador lo recuerda y lo vuelve a leer cuando cambia. Ojo: un «acceso directo» de OneDrive a un archivo es un enlace web (`.url`), no el Excel.

## Búsqueda

| Ejemplo | Qué hace |
|---|---|
| `dunkin puntamar` | Todas las palabras deben aparecer (sin importar tildes ni mayúsculas). |
| `"km 40"` | Frase exacta. |
| `base:112` | Base 112 (también encuentra `DES-112`). |
| `marca:dunkin` | Marca (unifica «DUNKIN DONUTS» y «DUNKIN»). |
| `ip:10.90` | Segmento de red. |
| `aws:109` | Código Tienda AWS. |
| `sap:T7211`, `sistemas:7112`, `interface:ADMPJ`, `storenum:1112` | Otros campos. |
| `hoja:detenidas`, `estado:finalizada`, `año:2024` | Hoja, estado o año. |

Otros prefijos: `local`, `formato`, `fecha`, `lugar`, `direccion`, `vlan`, `radius`, `pixel`, `enlace`, `operador`, `usap`, `centro`, `cebe`, `sunat`, `serie`, `ubigeo`, `codint`, `sian`, `correo`, `qimi`, `optimus`, `proveedor`.

Atajos: <kbd>/</kbd> enfoca la búsqueda y <kbd>Esc</kbd> cierra el detalle.

## Pantalla

- **Filtros** por estado (en curso, finalizada, detenida/cancelada, copia antigua), marca y hoja. Las hojas ocultas llevan el ícono <i>ojo tachado</i>.
- **Vistas de columnas:** Servidor / Red (la inicial), General, Códigos y Accesos.
- **Detalle de la tienda:** ficha de servidor destacada, todos los campos agrupados por área, botón para copiar cada valor y **Copiar ficha** completa. También muestra la **misma base en otras hojas** (historial, detenidas y posibles conflictos).
- **Hojas de referencia** (TIEMPOS, FORMATOS, tablas dinámicas): sus filas aparecen aparte cuando coinciden con la búsqueda.
- **Exportar resultados** a CSV (separado por `;`, se abre directo en Excel).

## Archivos

```
index.html             Estructura de la página
assets/estilos.css     Estilo Control NGR (claro y oscuro)
assets/lector-xlsx.js  Lector de .xlsx (ZIP + XML) sin dependencias
assets/indice.js       Reconoce columnas por su título y arma el índice de búsqueda
assets/app.js          Interfaz: archivo vinculado, filtros, tabla, detalle y exportación
assets/logo-ngr.svg    Logo
```

Las columnas se reconocen por su título y no por su posición, así que el buscador sigue funcionando aunque cada año el Excel cambie el orden o el nombre de las columnas. Para reconocer una columna nueva, agrega una entrada en `CAMPOS` dentro de `assets/indice.js`.
