# Visor de Ventas de Proyectos

Dashboard web para el equipo de seguimiento. Al construir el proyecto lee el Excel que está en la carpeta `DATOS_BASE`, extrae las columnas necesarias y publica un visor estático (sin servidor ni base de datos).

```
visor-ventas/
├── DATOS_BASE/              ← aquí va "Ventas Proyectos.xlsx"
├── build/
│   ├── build.mjs            ← lee el Excel y genera public/data/ventas.json
│   └── config.mjs           ← nombre del archivo, hoja y encabezados esperados
├── public/
│   └── index.html           ← el visor (lo único que se publica, junto con data/ventas.json)
├── package.json
├── vercel.json
└── .gitignore
```

## Cómo funciona

1. `npm run build` abre `DATOS_BASE/Ventas Proyectos.xlsx`, hoja `Ventas Proyectos`.
2. Busca la fila de encabezados (no importa si está en la fila 5 o en otra) y toma solo estas columnas: Comercial, País, Estado de proyecto, Cliente, Facturación, MES, AÑO, Valor Venta Soles, Costo Soles, Utilidad y Utilidad Operativa.
3. Unifica variantes de mayúsculas y espacios en los textos (por ejemplo `cerrado` y `Cerrado`) y escribe `public/data/ventas.json`.
4. `public/index.html` carga ese JSON y dibuja el dashboard. Los filtros (comercial, país, estado, cliente y, si el Excel tiene más de un año, año) quedan guardados en la dirección de la página: copia el enlace para compartir la misma vista, por ejemplo `https://tu-visor.vercel.app/?comercial=Carlos%20Damian`.

Si el Excel no tiene el archivo, la hoja o los encabezados esperados, el build falla con un mensaje claro y Vercel no publica una versión vacía: la anterior sigue activa.

## Probarlo en tu computadora

Requiere Node 18 o superior.

```bash
npm install
# copia "Ventas Proyectos.xlsx" dentro de DATOS_BASE/
npm start        # genera los datos y abre un servidor local (normalmente http://localhost:3000)
```

Solo reconstruir los datos: `npm run build`.

## Publicar en Vercel

**Opción A: desde GitHub (recomendada, se actualiza sola)**

1. Crea un repositorio **privado** en GitHub y sube todo el proyecto, incluido `DATOS_BASE/Ventas Proyectos.xlsx`. Vercel construye desde el repositorio, así que el Excel debe estar ahí.
2. En vercel.com: **Add New → Project**, importa el repositorio y pulsa **Deploy**. La configuración ya viene en `vercel.json` (comando `npm run build`, carpeta de salida `public`).
3. Vercel te da una dirección `*.vercel.app` para compartir con el equipo.

**Opción B: con la CLI**

```bash
npm i -g vercel
vercel          # primer despliegue (vincula el proyecto)
vercel --prod   # publicación a producción
```

## Actualizar los datos

1. Reemplaza `DATOS_BASE/Ventas Proyectos.xlsx` por la versión nueva (con el mismo nombre).
2. Opción A: haz commit y push; Vercel vuelve a construir y publica. Opción B: ejecuta `vercel --prod`.

La fecha de publicación que se ve al pie de la página es la del build.

## Si cambia el Excel

Todo se ajusta en `build/config.mjs`: nombre del archivo, nombre de la hoja y los encabezados que se buscan para cada campo. Para mostrar una columna nueva hay que agregarla ahí y usarla en `public/index.html`.

## Privacidad: qué queda público

- El Excel **no** se publica: solo se sirve la carpeta `public`.
- Sí queda público `public/data/ventas.json`, con las columnas indicadas arriba, incluidos costos y utilidades. Cualquiera que tenga la dirección del visor puede leerlo. La página lleva `noindex` para que los buscadores no la listen, pero eso no la hace privada.
- Si el visor debe ser solo para el equipo, activa la protección de despliegues de Vercel (**Settings → Deployment Protection** del proyecto). Las opciones disponibles dependen del plan de tu cuenta.
- Mantén el repositorio privado: el Excel completo está en él.

## Problemas frecuentes

| Mensaje | Qué hacer |
|---|---|
| `No existe la carpeta de datos` | Revisa que `DATOS_BASE` esté en la raíz del proyecto, junto a `package.json`. |
| `No encuentro "Ventas Proyectos.xlsx"` | Cambia el nombre del archivo o ajusta `archivo` en `build/config.mjs` (con `null` usa el .xlsx más reciente). |
| `El archivo no tiene la hoja ...` | Ajusta `hoja` en `build/config.mjs`. |
| `No encontré la fila de encabezados` | Los encabezados Cliente y Valor Venta Soles deben existir en las primeras 40 filas de la hoja. |
| La página dice que no se pudieron cargar los datos | Si abriste `index.html` con doble clic, usa `npm start`. En Vercel, revisa el registro del build. |
