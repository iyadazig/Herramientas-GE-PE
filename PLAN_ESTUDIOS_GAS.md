# Plan · Módulo «Estudios» con solicitudes y análisis de ofertas de gas

Fecha: 30-11-2026. Fuentes revisadas: esta app (`inicio.py`, `estilo.py`, `ofertas/`, `analisis_ofertas/`,
`estudio_potencia/`, `almacen.py`, `datos_regulados.py`, `datos_mercado.py`, `mi_espacio/`, `supervision/`) y
`..\Plantilla_estudios_gas` (`CLAUDE.md`, `GUIA_INTEGRACION.md`, `motor_gas.py` v8, `parametros_gas.json`,
`importar_plantilla.py`, `tests/`, `ejemplos/`).

## Decisiones tomadas

| Tema | Decisión |
|---|---|
| Duración de las ofertas de gas | **Libre en meses**, como en electricidad (el motor v8 solo llega a 12/24/36: se amplía) |
| Informes de la 1.ª versión | **PDF** para el cliente + **Excel de resultados en valores** (el Excel con fórmulas vivas, más adelante) |
| Gestores comerciales | Página **común al final de «Estudios»**, para electricidad y gas |
| Catálogo de ofertas de gas | **Desde la primera versión** |
| Paquete | `analisis_gas/` aparte (el motor y el modelo son distintos); se reutilizan los componentes de pantalla de `analisis_ofertas` |
| Tablas | Las de electricidad (`analisis_ofertas`, `catalogo_ofertas`) con una columna nueva `producto` (por defecto `electricidad`): Supervisión, Mi espacio, borrar y adjudicar siguen funcionando sin duplicar código |
| Regulados de gas | Fichero y tabla propios **por año de gas** (oct–sep): `datos_regulados_gas.py`, `regulados/regulados_gas.json`, tabla `datos_regulados_gas` |
| Curva de mercado | `datos_mercado.py` lee también el instrumento **FGE** (PVB-ES) del mismo `omip_history.xlsx` (comprobado: tiene FGE hasta la sesión del 27-11-2026) |

## Menú final (opción A · por tarea)

El producto (electricidad o gas) **no es una rama del menú**: se elige dentro de la página o viene de la solicitud.
Los pasos de electricidad y de gas son los mismos, así que no se duplican enlaces.

```
Estudios
  Nueva solicitud                    solicitud-ofertas            [Electricidad | Gas]
    Solicitudes guardadas            solicitudes-guardadas        filtro y columna de producto
  Nuevo análisis                     analisis-ofertas             producto de la solicitud, o elegido al empezar
    Análisis guardados               analisis-guardados           filtro y columna de producto
    Catálogo de ofertas              catalogo-ofertas             filtro de producto
  Estudio de potencia                estudio-potencia
    Estudios de potencia guardados   estudios-potencia-guardados
  Estudio de reactiva                reactiva                     (en preparación)
  Gestores comerciales               gestores-comerciales         común
  Parámetros utilizados              parametros-utilizados        pestañas Electricidad | Gas
```

10 enlaces y dos niveles, con la misma sangría que hoy (`estilo.GRUPOS_MENU`). No hace falta tocar el script del menú
plegable. Todas las rutas actuales se conservan, así que los favoritos y los botones de Mi espacio siguen funcionando.
Potencia y reactiva son solo de electricidad y no llevan selector.

## Fases

### Fase 0 · Reorganizar el menú (hecha)
- `inicio.py`: `OFERTAS` + `POTENCIA` pasan a un solo módulo `ESTUDIOS = "Estudios"` con el orden de arriba. Cambian
  los títulos «Crear nueva solicitud» → «Nueva solicitud», «Nuevo estudio» → «Estudio de potencia» y «Estudios
  guardados» → «Estudios de potencia guardados». Se añade «Estudio de reactiva» (página «En preparación»).
- `estilo.py`: `GRUPOS_MENU` con el grupo de potencia; icono del módulo (hoy `estilo.py:34` asocia «Estudio de
  potencia» → `potencia`).
- Comprobar: todas las rutas existen, los favoritos guardados siguen abriéndose y el menú plegable funciona.

### Fase 1 · Producto en las páginas de solicitudes (hecha)
- «Nueva solicitud» ya tiene el desplegable «Producto», preseleccionado con `tipus_submin` de Gemweb. Se pasa al
  principio de la página como selector visible (Electricidad | Gas) y todo lo de debajo se adapta.
- «Solicitudes guardadas»: filtro de producto (la columna ya existe). «Cargar en el formulario» fija el producto.
- Mi espacio: «Crear solicitud» y «Nuevo análisis» pasan el producto del suministro a la página.

### Fase 2 · Datos de gas: regulados y mercado (hecha)
- `regulados/regulados_gas.json`: semilla = `parametros_gas.json` v8 (peajes por cliente y por capacidad, cargos,
  cuota GTS, tasa CNMC por año de gas; IEH; IVA; fuentes).
- `datos_regulados_gas.py` (sin Streamlit): años de gas, `datos_anio_gas(ag)` (un año sin publicar copia el último),
  validar, guardar con historial (`datos_regulados_gas` + `datos_regulados_gas_historial`), exportar JSON.
- Administración → «Datos regulados»: pestañas **Electricidad** y **Gas** (la de gas, con las 7 tarifas RL.1–RL.7,
  por cliente y por capacidad, GTS, CNMC e IEH).
- `datos_mercado.py`: `omip(..., producto="Gas natural", instrumento="FGE")` con la misma regla M > Q > YR que el
  motor (`curva_omip_meses`), caché propia y aviso de desactualizado. Se ignoran los diarios («FGE D …») y el spot.
  Meses más allá de lo cotizado: el último año cotizado, con aviso; se puede corregir a mano en el análisis.

### Fase 3 · Motor de gas en la app (`analisis_gas/`) (hecha)
- `motor.py`: copia de `motor_gas.py` v8 (sin la lectura de OMIP, que ya hace `datos_mercado`). Ampliaciones:
  1. **Duración libre**: ventanas de 12 meses desde el inicio de la oferta y una última parcial; precios y
     coberturas por año de contrato para tantos años como haga falta (vacío = el del año anterior); el contrato
     actual se proyecta a toda la duración (fijo mantiene precio, indexado sigue la curva) y se compara en los
     mismos meses; €/año del periodo = total × 12 / meses (igual que electricidad). Con 12/24/36 tiene que dar
     exactamente lo mismo que la plantilla.
  2. **IEH exento y mixto** (% al tipo reducido), que ya pide la solicitud.
  3. Ofertas TTF y Brent: se pueden anotar pero no se calculan; Controles lo avisa.
- `modelo.py`: estudio de gas (cliente, ref, solicitud de origen, inicio, alquiler, suministros, ofertas con
  comercializadora, gestor, email, ronda, condiciones y origen de catálogo) con **regulados y curva congelados** y
  JSON de ida y vuelta con versión.
- `servicio.py` (sin Streamlit):
  - crear el estudio desde una **solicitud de gas** guardada (tarifa «RL06»/«RLTB.6» → «RL.6», `perfil_gas` → 12
    consumos, Qd, telemedida o término «Variable» → por capacidad, IEH, inicio y duraciones pedidas);
  - crear desde la **plantilla de suministros** o desde un **Excel de la plantilla de gas** (`importar_plantilla.leer_estudio`);
  - congelar datos, controles (falta Qd, telemedida obligatoria > 5 GWh, consumo fuera del rango del RL, posible
    doble cobro de GTS/CNMC, ofertas parciales, TTF/Brent sin calcular), resumen para la tabla, adjudicar.
- `resultados.py`: comparativa año 1 y periodo total, fijas e indexadas por separado, rankings y mejor oferta,
  rondas, coste por suministro y por concepto, coste mensual y escenarios de MIBGAS ±X %.
- `catalogo.py`: lo genérico de una oferta de gas (precios por tarifa RL, tipo, unidad, modos de TV y TF, fee,
  GTS/CNMC aparte, duración); sin puntos, coberturas ni fechas de inicio. Misma tabla con `producto = 'gas'`.
- `almacen.py`: `_migrar` añade `producto` a `analisis_ofertas` y `catalogo_ofertas`; las funciones de listar,
  guardar y borrar reciben el producto. Electricidad filtra `producto = 'electricidad'`.

### Fase 4 · Páginas de gas (dentro de las mismas páginas) (hecha)
- **Nuevo análisis** pregunta primero el producto (o lo toma de la solicitud elegida) y sigue con el flujo de
  `analisis_ofertas` o de `analisis_gas`. Los pasos del de gas son: 1 Origen (solicitud de gas, plantilla, Excel de la plantilla de gas o en blanco) · 2 Suministros
  (tabla editable: nombre, CUPS, tarifa, telemedida, Qd, IEH, alquiler, consumo mensual o anual) · 3 Mercado (curva
  FGE editable con sesión y origen M/Q/YR) · 4 Contrato actual por suministro · 5 Ofertas (precios por tarifa y por
  suministro, años de contrato, coberturas, suministros excluidos, gestor, catálogo) · 6 Controles · 7 Resultados
  (año 1, periodo total, coste por suministro, detalle mensual y gráfica) · 8 Guardar y descargas.
- **Análisis guardados** y **Catálogo de ofertas**: filtro y columna de producto; «Cargar» abre el flujo del producto.
- **Parámetros utilizados**: pestaña **Gas** con los regulados por año de gas, el IEH y la curva OMIP FGE, con su
  fuente («OMIP - www.omip.pt»), la sesión y el Excel.
- Se reutilizan de `analisis_ofertas.paginas` los componentes comunes (editor de tablas con números españoles,
  gestor, carga y guardado en catálogo, guardados); si hace falta, se sacan a un módulo común sin cambiar
  su comportamiento en electricidad.
- Formato español (`estilo.tabla_es`, `estilo.casilla_decimal`), descargas con `estilo.boton_descarga`, borrar solo
  lo propio con `estilo.borrar_mios`, textos nuevos de Streamlit en `estilo.TRADUCCIONES`.

### Fase 5 · Informes (hecha)
- **PDF** sobre el papel de GE&PE (`assets/papel_*`), como el de electricidad: resumen de fijas e indexadas,
  relación de suministros (o ficha en monopunto con su perfil mensual), coste por suministro, gráfica del coste
  mensual, condiciones de las ofertas y quién lo ha hecho.
- **Excel de resultados en valores**: Resumen, Suministros, Parámetros utilizados, una hoja por oferta (por
  suministro, concepto y año) y detalle mensual.

### Fase 6 · Integración con el resto de la plataforma (hecha)
- Mi espacio: «Mis análisis en curso», ficha de cliente y calendario incluyen los de gas.
- Supervisión: la tabla de trabajo distingue «Análisis de electricidad» y «Análisis de gas»; abrir y descargar.
- Actividad: módulos «Solicitud de ofertas de gas» y «Análisis de ofertas de gas».
- Al adjudicar un análisis de gas, su solicitud pasa a «Adjudicada».

### Fase 7 · Pruebas y verificación (hecha)
- Copiar a `tests/` las pruebas de la plantilla (`test_motor_gas.py`, `caso_completo.py`; datos ficticios) y añadir:
  duración libre (12/24/36 = plantilla; 6, 18, 30 y 60 meses), IEH exento y mixto, curva FGE, regulados por año de
  gas, catálogo, y recorrido completo de las páginas con AppTest.
- `herramientas/comparar_plantilla_gas.py`: un estudio real hecho con la plantilla de gas tiene que dar los mismos
  importes (solo en local; esos Excel no van a git).
- Pruebas del menú: rutas, favoritos antiguos y páginas de electricidad y potencia sin cambios.
- Actualizar `CLAUDE.md`.

## Orden de trabajo
Rama `estudios-gas` desde `mi-espacio` (lleva trabajo que aún no está en `main`), un commit por fase. Las fases 0 y 1 se pueden publicar solas (solo cambian
el menú y las solicitudes). La opción «Gas» de «Nuevo análisis» se activa cuando esté terminada; hasta entonces sale
deshabilitada con «En preparación».

## Datos guardados en la oficina (todas las fases)
- La base de datos no está en git (`*.db` en `.gitignore`): instalar la rama no la sustituye.
- Antes de actualizar, copia manual (`python almacen.py --copia …`, `servidor/GUIA_SERVIDOR.md` § 9).
- Los cambios de tablas solo **añaden** columnas o tablas en `almacen._migrar` (`ALTER TABLE … ADD COLUMN`,
  `CREATE TABLE IF NOT EXISTS`), con valor por defecto para lo ya guardado (`producto = 'electricidad'`).
  Nunca se borran, renombran ni reescriben tablas o filas existentes.
- Lo guardado sigue leyéndose igual: las solicitudes sin producto son de electricidad; los análisis y el
  catálogo de electricidad no cambian de formato.
- Cada fase que toque tablas se prueba antes con una **copia** de la base de datos de la oficina (abrirla, listar
  solicitudes, análisis, estudios y catálogo, y comparar recuentos antes y después de la migración).
- Fases 0 y 1: no cambian ninguna tabla.

## Supuestos (confírmalos o corrígelos)
1. Con duración libre, los años de contrato que no tengan precio usan el del año anterior (como hoy años 2 y 3).
2. «Estudio de reactiva» queda como página «En preparación».
3. TTF y Brent quedan fuera del cálculo en esta versión (la solicitud los sigue pudiendo pedir).
4. No se hace el borrador de correo a las comercializadoras para gas en esta versión.

## Pendiente para fases posteriores
Excel con fórmulas vivas, indexados TTF y Brent, revisión por IPC, RL.8–RL.11, capacidad de temporada, FNEE
estructurado, TUR como referencia, banda de flexibilidad, condiciones estructuradas y borrador de correo.
