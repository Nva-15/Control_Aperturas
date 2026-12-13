# Control Aperturas · Buscador

Página para buscar al instante cualquier dato del Excel **CONTROL APERTURAS TI.xlsx** (Equipo de Infraestructura NGR), en **todas sus hojas, incluidas las ocultas**: históricos 2018–2025, detenidas/canceladas, copias antiguas y hojas de referencia.

Pensada para el día a día de TI: encontrar en segundos el segmento de red, el código AWS, «Tienda Sistemas», el usuario de interface, el storenum, el código SAP, etc., para configurar los servidores de las tiendas.

## Cómo funciona

- Es una página HTML independiente con el estilo del sistema Control NGR (colores vino/oro, Inter, Bootstrap Icons, modo claro y oscuro).
- **El Excel se lee solo en el navegador.** No se sube a ningún servidor y el repositorio no guarda datos (el `.gitignore` bloquea `.xlsx` y `.csv`).
- El archivo se **vincula una vez**: el buscador recuerda cuál es y, cada vez que se abre, lee la versión más reciente que OneDrive sincronizó desde SharePoint. Mientras la página está abierta, revisa cambios cada minuto y al volver a la ventana.
- No usa librerías: el lector de `.xlsx` está escrito a mano (`assets/lector-xlsx.js`).

## Puesta en marcha

1. En SharePoint, abre la biblioteca del sitio **AperturasSistemas** donde está el Excel y pulsa **Sincronizar**. OneDrive crea la carpeta en tu PC y la mantiene al día.
2. En el Explorador de Windows, clic derecho sobre `CONTROL APERTURAS TI.xlsx` → **Mantener siempre en este dispositivo**.
3. Abre `index.html` en **Microsoft Edge** o **Google Chrome**.
4. Pulsa **Vincular archivo** y elige ese Excel.

Al volver a abrir la página, el navegador puede pedir un clic en «Abrir archivo vinculado» para dar permiso de lectura.

> Firefox no permite recordar el archivo: ahí hay que elegirlo o arrastrarlo cada vez.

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
