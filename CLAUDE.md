# Herramientas GE&PE — contexto del proyecto

Plataforma web interna de GE&PE (Streamlit) para el equipo, con acceso por usuario y
contraseña. Secciones:
- **Seguimiento y Control** (primer módulo; su cuadro es la página de inicio): ver abajo.
- **Revisión de SSAA**: revisa el concepto de servicios de ajuste de facturas eléctricas
  (lee la factura en PDF o a mano, aplica la cláusula del contrato con los datos de ESIOS y
  dice si lo facturado es correcto). Viene del proyecto `..\Comprobación_SSAA_facturas`.
- **Gemweb**: consultas a la API de Gemweb (viene de `..\API_Gemweb`).

**Coste cero**: todo corre en local. Nada de Streamlit Cloud, APIs de IA ni servicios de
pago. La factura y la curva no salen del PC.

## Estructura de la plataforma

`inicio.py` es la entrada única: configuración de página, estilo, acceso
(`paginas.acceso`), barra de usuario y menú `st.navigation` por grupos:
- **Mi espacio** (`mi_espacio/`, primer grupo; «Mi panel» es la página de entrada). Vista
  personal según el **rol** del usuario (`usuarios.rol`: Técnico, Auxiliar o ambos; sus
  suministros, por la tabla del equipo de Seguimiento `sgc_equipo.usuario`). Paquete
  `mi_espacio` (no `panel`: choca con la librería HoloViz Panel de Anaconda).
  - `datos.py` (sin Streamlit): fecha clave de cada licitación (lanzamiento previsto > denuncia
    > fin − margen), semáforo, licitación = cliente + fecha clave, estado cruzando CUPS con
    solicitudes y análisis, carga por mes y técnico, informes por vencer y facturas pendientes
    según la periodicidad (misma regla M+2 que `seguimiento/retraso.py`; un mes vacío solo
    cuenta si el suministro tiene estados ese año), calendario, ficha de cliente, bloques del
    panel y avisos.
  - `paginas.py`: Mi panel (bloques personalizables por usuario: cuáles, orden, filas,
    umbrales propios y qué suma el contador del menú), Próximas licitaciones (gráficas
    Altair, acciones «Crear solicitud» / «Nuevo análisis» / «Estudio de potencia» con los
    CUPS), Ficha de cliente, Calendario y los umbrales generales (Administración).
  - Preferencias de cada usuario en la tabla `preferencias` (panel, umbrales, contador,
    favoritos, filtros); umbrales generales en `sgc_ajustes["panel_umbrales"]`. Favoritos:
    estrella ☆ en la cabecera de cada página y accesos en la barra lateral.
- **Seguimiento y Control** (`seguimiento/`). Sustituye al Excel combinado de cuadros de seguimiento, al Excel de
  contactos de envío y a los programas de escritorio de envío de informes y de avisos de
  incidencias. **Todos sus datos son confidenciales**: solo en la base de datos local, nunca en
  el código ni en GitHub; las pruebas usan un Excel ficticio (`tests/test_seguimiento.py`).
  - `columnas.py`: columnas de cada tabla (clave, títulos del Excel, tipo, lista) y estados
    con sus colores. Los datos de cada suministro se guardan en JSON con esas claves.
  - `datos.py`: importar los Excel (columnas por título, meses por la fecha de la cabecera; lo
    que no encaja va a «Otros» con su título), DataFrame del cuadro por año, guardar solo lo
    cambiado, bajas, marcar «Inf enviado» y exportar a Excel. Los textos se guardan tal cual
    (solo sin espacios en los extremos): los envíos cruzan por texto exacto.
  - `retraso.py`: la macro `GenerarDashboardRetraso` del Excel de retraso (bloques naturales
    por cadencia, control el día 1 de M+2, solo «Sgto. y Control»). Comprobado con los datos
    reales: mismos bloques y resultados que la macro.
  - `informes.py` e `incidencias.py`: la lógica de los dos programas de envío, igual que ellos
    (comprobado con datos reales: mismas filas del modo prueba). Contactos desde «Contactos de
    envío»; técnicos y auxiliares con su email en la tabla Equipo (Administración).
  - `correo.py`: envío desde la cuenta de Microsoft 365 de quien envía (Microsoft Graph,
    permisos delegados, código de dispositivo, sin secreto; refresh token cifrado con DPAPI en
    `sgc_outlook`). Registro de la aplicación: `servidor/GUIA_OUTLOOK.md`; sus IDs se guardan en
    Administración → «Seguimiento y Control» → Outlook.
  - `estados_gemweb.py`: comprueba que las facturas de Gemweb con periodo de este año (las
    del año anterior, para más adelante) estén señaladas en el cuadro y **propone** los
    cambios; no se aplica nada hasta aceptarlos en el cuadro (todos o los seleccionados), y
    no se pisa una celda cambiada después de la búsqueda. Busca con el botón «Buscar cambios
    en Gemweb» y a las 7:00 y a las 12:00 (tarea del servidor, deja la propuesta en
    `sgc_ajustes`). Las facturas cuentan en los meses que cubren en más de la mitad de sus
    días (sin anuladas, simuladas, abonos ni complementarias). **Único cambio que se recoge:**
    el cuadro dice que no hay factura (vacío o «Sin fra») y en Gemweb sí la hay → «Recibida»;
    ningún otro estado se toca. Además, si la Obs del mes está vacía (o «-»), se proponen las
    siglas de las incidencias de sus facturas: P (`import_pot_exces` > 0), R (`import_react` > 0)
    y LE (`tipus_lectura` = E), p. ej. «P/R»; una Obs escrita a mano no se toca. Al importar
    el Excel se anula la propuesta (cambian los ids). Solo suministros «Sgto. y Control».
    Cambios propuestos y facturas encontradas se ven y se descargan en Excel. Otro
    botón saca los suministros del cuadro cuyo CUPS no está en Gemweb (es normal que haya).
    `--aplicar` aplica todo desde la línea de comandos.
  - `paginas.py` (cuadro, retraso, contactos de envío, contactos y claves de clientes, SMAC,
    telemedida, bajas y administración) y `envios.py` (enviar informes, avisos de incidencias,
    historial y conexión con Outlook). Envíos con modo prueba por defecto; tras enviar informes
    se marca «Inf enviado» en los meses del periodo que estaban en «Recibida», «Pdte inf» o
    «Inf no enviado».
  - Tablas `sgc_*` de `almacen` (suministros, estados por año y mes, tablas auxiliares, listas,
    equipo, ajustes, envíos, cuentas de Outlook y cambios de Gemweb).
  - **Mejoras pendientes** (aplazadas por la usuaria; recordárselas si pregunta por mejoras):
    historial de cambios del cuadro (quién, cuándo y valor anterior) y avisos de incidencias con
    las facturas directamente de la API de Gemweb, sin el Excel y recordando las ya avisadas.
- **Revisión de SSAA**: `app_revision_ssaa.py` (página de fichero, por defecto),
  `paginas.pagina_historial`, `paginas.pagina_fichas`.
- **API de Gemweb**: `gemweb_extractor/paginas.py`, convertido de `API_Gemweb/app.py` (una función por
  operación: inventario, consumo por periodo, telelecturas, descarga masiva por CUPS,
  coste/consumo mensual, optimización de potencia, incoherencias, factura calculada).
- **Estudios**, en tres módulos del menú:
  - **Estudios de electricidad y gas**: Nueva solicitud de oferta (→ Solicitudes de ofertas
    guardadas), Nuevo análisis (→ Análisis guardados, Catálogo de ofertas), Gestores
    comerciales y Parámetros utilizados. El producto (electricidad o gas) se elige dentro de
    cada página, no en el menú.
  - **Estudios de potencia**: Nuevo estudio de potencia (→ Estudios de potencia guardados).
  - **Estudios de reactiva**: Estudio de reactiva (`estudio_reactiva/`, en preparación). Se conservan
  las rutas de antes (favoritos y enlaces de Mi espacio). La actividad sigue anotando
  «Solicitud de ofertas», «Análisis de ofertas» y «Estudio de potencia» por separado. Plan del
  gas: `PLAN_ESTUDIOS_GAS.md`.
- **Solicitud de ofertas**: `ofertas/paginas.py` (consulta Gemweb con las funciones de
  `gemweb_extractor/paginas.py`), `ofertas/solicitud.py` (formato del Excel) y `ofertas/correo.py`
  (texto del correo a las comercializadoras). Sección propia
  porque se le van a añadir más funciones. «Solicitudes guardadas»
  (`ofertas.paginas.pagina_solicitudes_guardadas`): las solicitudes se guardan en la base de
  datos (`almacen`, tabla `solicitudes_ofertas`: Excel, texto, datos del formulario y
  seguimiento); todos las ven y pueden volver a cargarlas en el formulario.
  **Electricidad o gas natural** (desplegable «Producto», preseleccionado con `tipus_submin` de
  Gemweb; una solicitud no mezcla los dos). Gas:
  - El perfil sale de `consum_tot` y `qd_aplicada` de las facturas.
  - Aspectos técnicos editables: Qd, telemedida, término fijo «Cuota fija» (por cliente) /
    «Variable» (por capacidad), presión, cogeneración, planta satélite, días de uso e
    interrumpible.
  - Tipologías MIBGAS (PVB), TTF y Brent, cada una sin y con coberturas.
  - Impuesto sobre Hidrocarburos (reducido, general o exento, con %) y GdO de gas renovable.
  - Reglas normativas en `ofertas/solicitud.py`:
    - telemedida obligatoria y término variable con más de 5 GWh/año (Orden IET/2446/2013);
    - con cogeneración no cabe el tipo reducido del impuesto;
    - avisos: RL.x según el consumo (Circular CNMC 6/2020), factor de carga mayor del 80 %,
      plazos de menos de un año sin telemedida y requisitos del interrumpible.
  - La telemedida de gas no está en Gemweb: Datadis no tiene gas.
  - **Plantilla Excel** (`ofertas/plantilla.py`, sin Streamlit), para otros consumos o
    suministros que no están en Gemweb:
    - pestañas Suministros (datos, tarifa y potencias P1-P6 o Qd) y Consumos (12 meses × P1-P6,
      o kWh en gas), prellenadas con lo de Gemweb y con los CUPS que Gemweb no encuentra;
    - en los de Gemweb manda lo relleno en la plantilla, pero el consumo solo se marca
      `origen_consumo="Plantilla"` si cambia; los CUPS nuevos son fichas `origen="Manual"` con
      las mismas claves que `ficha_solicitud`, así que el Excel, el correo y el guardado no
      cambian;
    - se puede hacer una solicitud solo con la plantilla («Solicitud sin Gemweb») y mezclar
      suministros de Gemweb y manuales;
    - en el Excel, bajo el perfil de los consumos de plantilla, sale `so.NOTA_CONSUMO`.
    - la columna Tarifa lleva una lista desplegable del producto (`pl.TARIFAS_ELECTRICIDAD`:
      2.0TD a 6.4TD; `pl.TARIFAS_GAS`: RL.1 a RL.11); lo que viene de Gemweb no se cambia.
  - **Duración libre**: tantas alternativas de duración como se quiera (hasta 12), en meses
    desde el inicio o con fecha fin. Se guardan como fechas fin en
    `consideraciones["duraciones"]`; `so.plazos(c)` las lee y entiende las solicitudes antiguas
    (`duracion`, `duracion2`, `duracion3`). El Excel y el correo muestran también los meses.
- **Análisis de ofertas** (`analisis_ofertas/`): valora las ofertas de electricidad recibidas
  frente al contrato actual con la metodología de la plantilla Excel multipunto
  (`Documents\Noelia\Plantilla_estudios_electricidad\generar_plantilla.py`, que es la
  especificación de cálculo). Comprobado con dos estudios reales hechos con la plantilla (un
  multipunto con CUPS en Canarias y otro de 4 CUPS): mismos importes por oferta, año y concepto
  con diferencia 0 (`python -m herramientas.comparar_plantilla ESTUDIO.xlsx`, solo en local:
  esos Excel no van a git).
  - `modelo.py`: Estudio, Suministro, Oferta (fijo, Pass-Pool, Pass-Through; precios por grupo
    tarifa+sistema o grupo propio y año de contrato; cierres OMIP por % o por MW; 5 modos de
    SSAA; FNEE/GdO/fee neto o barras; K/IM; condiciones; **comercializadora, gestor y email**;
    ronda) y JSON de ida y vuelta. **Duración libre en meses**, independiente de la solicitud.
  - `calculo.py`: coste mes a mes por CUPS y periodo (potencia del año natural de cada mes,
    IEE por año de contrato con mínimo y reducción). El contrato actual se proyecta a toda la
    duración y cada oferta se compara con él **en sus mismos meses** (€/año = total × 12 /
    meses). Con 12/24/36 meses da lo mismo que la plantilla; con otras duraciones es más exacto
    (la plantilla redondeaba a años). Apuntamiento de cada CUPS: el propio de la oferta, el del
    cliente (si tiene curva válida y se eligió «Del cliente», solo en indexadas) o el estimado.
    **Canarias indexado al Ph demanda** (`Oferta.indice_ph`; precio horario de adquisición de
    la demanda, Orden TEC/1172/2018): en los CUPS de Canarias el mercado es (previsto + «Ph −
    diario» del mes) × apuntamiento «Canarias Ph»; el Ph ya lleva los costes de ajuste, así
    que Controles avisa de «posible doble cobro» si la oferta añade SSAA. **Pass-Pool**:
    `ci_media_mensual` (por defecto) = media mensual de OMIE × Ci, sin apuntamiento (el Ci ya
    lleva el perfil). **Cierres por MW** en carga base y en **carga
    pico** (8-20 h de lunes a viernes, liquidada contra previsto × apuntamiento del pico).
  - `apuntamientos.py`: «Profile» del mercado diario (precio medio de las horas del periodo ÷
    precio medio del mes) por sistema (Península, Baleares, Canarias, Ceuta, Melilla) y
    calendario (6P y 2.0TD), **calculado por la app** con la columna «Mercado diario» de las
    hojas `PFMHORAS_COM` del Excel de ESIOS y, de respaldo, la matriz día × hora de los Excel
    mensuales de `Datos de mercado\Omie\AAAA` (el año sale del nombre del fichero). Se usan
    los 12 últimos meses completos (tabla `apuntamientos_calculados`); cada valor lleva su mes,
    año y fuente («sep-26 (ESIOS)»), y se puede cambiar a mano («manual»). Tarea del servidor:
    `python -m analisis_ofertas.apuntamientos` (una vez al día; solo calcula meses nuevos). Ya
    no se usa la carpeta «Profile factors». Contrastado con las filas «Profile» de los Excel de
    OMIE (6P ±0,0014); los Excel de OMIE de jun-26 (2.0TD con los factores de Baleares) y
    ago-26 (P2 de la 2.0TD) traen errores. Además calcula, con la API de ESIOS (indicador
    573, Canarias; clave del script ESIOS_Scraper en `config.FICHERO_TOKEN_ESIOS`, nunca en
    git), el **Ph demanda de Canarias**: «Canarias Ph|6P/3P» (forma del Ph en el mes) y
    «Canarias Ph|dif» (media del Ph − media del diario, unos 15-30 €/MWh); y «Península|pico»
    (8-20 h laborables ÷ media del mes). Los meses ya guardados sin el Ph se recalculan cuando
    hay clave.
  - Curva del cliente: con un año completo (≥ 360 días y los 12 meses) se calcula su
    apuntamiento (precio ponderado por su consumo; en Canarias también con el Ph); las curvas
    se guardan comprimidas con el análisis. `curva_consumo.leer_curva` pasa a kWh las columnas
    de potencia («Activa (kW)»: × 0,25 h en cuartohoraria).
  - Datos regulados: desvíos de referencia (`desvios_coste_ref`, `desvios_saldo_ref`, C2; solo
    informativos, ayuda del campo «Desvíos» de la oferta).
  - `resultados.py` (comparativa, oferta mínima, cuadro de mercado, escenarios OMIP ±X %,
    estimado frente a cliente, rondas), `informes.py` (formatos, notas, relación de
    suministros y coste por CUPS para la app), `informe_pdf.py` (PDF para el cliente con el
    formato de la hoja «Informe» de la plantilla: resumen, relación de suministros —o ficha del
    suministro con gráficas de consumo mensual y por periodo en monopunto—, quién lo ha hecho
    con su email del perfil de usuario y condiciones de las ofertas; A4 apaisado y A3 si no
    caben las columnas con letra legible), `informe_excel.py` (Excel de cálculo con fórmulas
    vivas como la plantilla original: Resumen con formato «Informe», Info suministro,
    Parámetros utilizados, contrato actual y una hoja por oferta con su resultado, el total de
    la cartera y por tarifa, los precios unitarios de cada mes y periodo y el cálculo de cada
    CUPS; mismo resultado que el motor, comprobado con Excel), `correo.py` (borrador con plantillas y reglas,
    sin IA), `parametros.py` («Parámetros utilizados»), `servicio.py` (crear desde una
    solicitud o la plantilla de suministros, congelar regulados/mercado/apuntamientos,
    controles, adjudicar) y `paginas.py` («Nuevo análisis», «Análisis guardados»,
    «Catálogo de ofertas», «Parámetros utilizados»).
  - `catalogo.py` + tabla `catalogo_ofertas`: ofertas de catálogo (solo lo genérico: sin gestor,
    CUPS, grupos propios, cierres ni inicio), con ventanas de vigencia y de inicio de suministro,
    una entrada por duración y versiones. Se cargan como copia que recuerda su origen; solo el
    autor o un administrador las cambia, da de baja o borra.
  - `ayudas.py`: textos del «?» de cada campo, guías (grupos propios, cierres OMIP), avisos de
    coherencia y la fórmula de la oferta en LaTeX.
  - El PDF va sobre el papel de GE&PE con marca de agua (`assets/papel_<vertical|horizontal>_<n>.pdf`,
    sin datos de clientes): los datos quedan entre el logo y el pie (pueden ir sobre el «GE&PE»
    gris) y todas las hojas salen del mismo tamaño.
  - Cada análisis guarda **congelados** los datos regulados, el mercado y los apuntamientos que
    usó (tabla `analisis_ofertas` de `almacen`, con curvas e informes). Al adjudicar, la
    solicitud de origen pasa a «Adjudicada» con la comercializadora añadida.
  - `almacen.contactos_comercializadoras()`: último gestor y email de cada comercializadora,
    para proponerlos en una oferta nueva.
  - Pruebas: `tests/test_analisis_calculo.py` (una rama de fórmula por caso, duraciones de 6,
    18, 33 y 60 meses), `test_apuntamientos.py`, `test_analisis_parametros.py`,
    `test_analisis_paginas.py` (tablas y recorrido completo con AppTest), con datos ficticios.
- **Análisis de ofertas de gas** (`analisis_gas/`; plan en `PLAN_ESTUDIOS_GAS.md`). Especificación: `..\Plantilla_estudios_gas`
  (plantilla Excel v8 y `motor_gas.py`).
  - `motor.py`: copia de `motor_gas.py` con **duración libre** (ventanas de 12 meses hasta la
    duración, la última cortada; media anual del periodo = total × 12 / meses; años sin precio
    = el anterior), IEH «Exento» y mixto (`pct_ieh`, el resto al tipo general) y el nº de cada
    oferta en el resultado (`n`). Con 12/24/36 meses da lo mismo que el motor de la plantilla
    (`tests/test_motor_gas.py` lo compara si está la carpeta; también los importes del Excel).
  - `modelo.py`: `EstudioGas` (regulados y curva congelados, curva cambiada a mano) y
    `OfertaGas` (nombre propio, gestor, ronda, índice MIBGAS/TTF/Brent —solo MIBGAS se
    calcula—, condiciones, origen de catálogo); JSON de ida y vuelta; `calcular()`.
  - `servicio.py`: desde una solicitud de gas o fichas de la plantilla (RL06/RLTB.6 → RL.6,
    término «Variable» = por capacidad, IEH y su % de la solicitud), congelar regulados y
    OMIP FGE, controles y resumen. `resultados.py`: comparativa, mejores, coste por
    suministro, detalle mensual, coste mensual, escenarios MIBGAS ±X %, rondas.
    `catalogo.py`: lo genérico de una oferta de gas. Pruebas: `tests/test_analisis_gas.py`.
  - `paginas.py`: se abre desde las páginas de electricidad según el producto elegido
    («Nuevo análisis» → 1. Origen → Gas natural; «Análisis guardados», «Catálogo de ofertas» y
    «Parámetros utilizados» con su selector). Secciones: cabecera (cliente, inicio, alquiler),
    suministros (tarifa, telemedida, Qd, IEH y su %, alquiler; consumo mensual), mercado (curva
    editable, «Tomar la última sesión»), **contrato actual y ofertas con la misma ficha que
    electricidad** (`_ficha`): Configuración (comercializadora, gestor, nombre de la oferta,
    modalidad Fijo / Indexado MIBGAS y, comunes a la oferta, unidad, descuento, multiplicador,
    término variable y fijo, GTS y CNMC; recuadro «Fórmula» de `analisis_gas/ayudas.py`),
    Precios (tabla por tarifa con las columnas de la modalidad —fijo por año, o coef. + spread
    por año— y TV/TF ofertados solo si la ficha los pone así; precio propio de algún
    suministro), Suministros incluidos, Coberturas (solo indexadas) y Condiciones. El contrato
    actual es `EstudioGas.actual` (una OfertaGas; los análisis guardados antes, con un precio por
    suministro, se leen como precios propios). «7. Resultados» igual que electricidad: métricas,
    tabla, mejor oferta, **gráfica del coste mensual** con las ofertas elegidas (las mismas del
    PDF y del Excel; `graficos.grafico_coste_mensual`, también en electricidad tras su tabla) y
    pestañas Mercado previsto, Escenarios MIBGAS, Rondas y Coste por suministro. Sesión con claves `ag_`; empezar uno de gas quita el de
    electricidad y al revés. Pruebas: `tests/test_analisis_gas_paginas.py` (tablas y AppTest).
  - `informes.py`: PDF para el cliente con el formato del de electricidad (mismas tablas del
    resumen con `informe_pdf._tabla_ofertas`, sobre el papel de GE&PE, A4 apaisado o A3 si no
    cabe): relación de suministros y consumo mensual; resumen (fijas e indexadas con contrato
    actual y mejor oferta, precio de MIBGAS estimado por trimestre y notas); evolución del coste
    mensual; y condiciones solas en la última hoja. Ofertas nombradas como en electricidad
    («Nombre · N meses» y entre paréntesis cómo van los peajes y si hay coberturas). El Excel
    (`informe_excel.py`) tiene las hojas, colores y estilo del de electricidad, con **fórmulas
    vivas**: Resumen (formato «Informe», cuadro de MIBGAS por trimestre y notas), Gráfica, Info
    suministro, Parámetros utilizados (IEH, cuota GTS y tasa CNMC y peajes por año de gas, tarifa
    y modo, MIBGAS por mes), Contrato actual (y uno por cada otra fecha de inicio de oferta) y una
    hoja por oferta (condiciones, coberturas, precios por grupo y año, resultado, total de la
    cartera, total por tarifa y cálculo de cada suministro). Cada fila es un **tramo**: mes
    natural partido por las ventanas de 12 meses y el final del contrato, como el motor; un
    suministro sin precio en la oferta suma el contrato actual en esas fechas. Recalculado con
    Excel da lo mismo que el motor al céntimo (`tests/test_excel_gas.py`, con Excel solo en
    local); el coste mensual de la gráfica (`resultados.coste_mensual`) va por días en las ofertas
    que empiezan a mitad de mes. Sin casilla «Incluir el alquiler» (como electricidad: alquiler 0
    en el suministro; los análisis guardados con «No» se leen así). Nombres de las ofertas: ver
    «Nombres de las ofertas» más abajo. `correo.py`:
    borrador del correo como el de electricidad (contrato actual, resultados por Fijo/Indexado
    y 12 / más de 12 meses, conclusiones, recomendación y notas). La fórmula de la ficha
    (`ayudas.formula_latex`) usa símbolos cortos (E, TV, O, Q, TF…) explicados en la leyenda.
    Informes y correo se preparan en
    «8. Guardar», como electricidad: «Ronda del informe» (con varias rondas), «Ofertas que entran
    en el informe» (`resultados.solo_ofertas`: ranking y mejor oferta entre ellas) y la fila
    «Mejora frente a la ronda anterior» (`resultados.mejora_ronda_anterior`); PDF y Excel se
    guardan con el análisis. `parametros.py`: tablas de «Parámetros utilizados»
    sin Streamlit. Las variaciones del motor son fracciones: en pantalla, `paginas.pct`.
  - Comprobado con la plantilla Excel: `python -m herramientas.comparar_plantilla_gas ESTUDIO.xlsx`
    lee un estudio de la plantilla (con `importar_plantilla` de `..\Plantilla_estudios_gas`), lo
    calcula con el motor y con el modelo de la app y lo compara con la hoja «Cálculo» (actual por
    suministro y total, cada oferta por año, actual en sus fechas y por suministro). Su prueba
    (`tests/test_comparar_plantilla_gas.py`, solo en local con Excel) rellena la plantilla con el
    caso ficticio, la recalcula con Excel y todo cuadra al céntimo.
  - Supervisión y Mi trabajo: «Análisis de gas» / «de electricidad», «Alta en el catálogo de
    gas»…; Mi panel («Mis análisis en curso») con la columna Producto.
  - Datos de ejemplo (ficticios): `python -m herramientas.datos_ejemplo --carpeta CARPETA` guarda
    una solicitud completa de electricidad y otra de gas y un análisis de cada una con informes
    (pide `--forzar` si la carpeta es la de datos por defecto).
  - Mismas tablas que electricidad con la columna `producto` (`analisis_ofertas`,
    `catalogo_ofertas`; lo antiguo es «electricidad»; no cambia al actualizar). Las páginas de
    electricidad solo listan y cargan lo de electricidad.
- **Nombres de las ofertas (electricidad y gas):** en la app (selector de ofertas, ficha) sale
  el «Nombre de la oferta» que escribe cada uno; en el PDF, el Excel (hojas incluidas) y la
  gráfica de coste mensual, `comercializadoras.nombre_informe`: nombre corto de la
  comercializadora (`CORTOS`, revisables; uno que no esté, entero si tiene hasta 18 letras) ·
  modalidad (Fijo, index. PP, index. PT, index. MIBGAS) · duración («ENDESA · index. PP · 24M»;
  «· R2» desde la 2.ª ronda). El contrato actual, sin duración («ENDESA · Fijo»).
- **Datos regulados** (`datos_regulados.py` + `regulados/regulados.json`): peajes y cargos de las
  8 tarifas (2.0TD, 3.0TD, 3.0TDVE, 6.1TD, 6.1TDVE, 6.2-6.4TD), pagos por capacidad, pérdidas
  por tarifa (y por sistema si se quieren otras), SRAD, IEE y mínimos, impuesto municipal, FNEE,
  OS/OM, % OMIP y años de la media de OMIE, temporadas y periodos por sistema (Circular 3/2020,
  igual que `potencia/calendario.py`). Por año; un año sin publicar copia el último. Lo guardado
  en Administración → «Datos regulados» (tabla `datos_regulados`, con historial) prevalece
  sobre la semilla. `precios_potencia()` da la forma de `potencia/precios.json`.
- **Datos regulados de gas** (`datos_regulados_gas.py` + `regulados/regulados_gas.json`, copia
  del `parametros_gas.json` v8 de `..\Plantilla_estudios_gas`): peajes y cargos RL.1-RL.7 por
  cliente y por capacidad, cuota GTS y tasa CNMC **por año de gas** (1-oct a 30-sep; un año sin
  datos copia el último anterior, como el motor de gas); IEH, IVA y fuentes, comunes («generales»).
  Lo guardado en Administración → «Datos regulados» → Gas natural (`analisis_gas/paginas_regulados.py`,
  tabla `datos_regulados_gas` con clave «2027»… o «generales», e historial) prevalece.
  `parametros_motor()` da el formato que lee el motor de gas.
- **Datos de mercado** (`datos_mercado.py`, solo lectura, `config.CARPETA_MERCADO`, variable
  `SSAA_CARPETA_MERCADO`): OMIP de `OMIP\OMIP_Scraper\data\omip_history.xlsx` (FTB, última
  sesión, M > Q > YR; gas natural PVB-ES con el instrumento FGE: `omip_gas`, `curva_gas`,
  `congelar_gas`, misma regla que la plantilla de gas, y los meses sin cotización repiten el último
  precio con aviso) y medias de `precios omel\PRECIO MEDIO OMIE.xls` (hoja «desde 2019»,
  cabecera «mes/año»). Copia temporal con reintentos, caché por fecha de modificación y avisos
  si están desactualizados.
- **Estudio de potencia**: optimización de la potencia contratada (6.1TD y 3.0TD > 50 kW)
  con la curva de carga, individual o multipunto.
  - `potencia/` es copia del cálculo del programa de escritorio EstudioPotencia
    (`..\estudio_potencia_cuartohorario`, sin su interfaz tkinter): `calculo`, `calendario`,
    `lector_curva`, `graficos` (matplotlib) e `informe_pdf` (reportlab).
  - Sus precios regulados salen de Administración → «Datos regulados»
    (`datos_regulados.precios_potencia`), con `potencia/precios.json` de respaldo. Para el
    programa de escritorio, esa página descarga el `precios.json` del año.
  - `estudio_potencia/servicio.py`: lógica sin Streamlit (curvas subidas o de Gemweb, cálculo,
    tablas, PDF, empaquetar para guardar).
  - `estudio_potencia/paginas.py`: «Estudio de potencia» y «Estudios de potencia guardados».
  - Lo primero son los CUPS: con 1 es individual y con varios, multipunto. Se buscan en el
    inventario de Gemweb, que rellena titular (razón social), denominación, dirección,
    tarifa, potencias y zona, y se descarga su curva. Los que no están se completan a mano y
    su curva se sube en un fichero (también para sustituir la de Gemweb).
  - La zona sale del código postal de cada suministro en Gemweb (`servicio.zona_de`: el del
    suministro, el del centro, uno escrito en la dirección o la población) y se puede cambiar
    a mano. Así un multipunto mezcla zonas.
  - Los estudios se guardan en `almacen` (tabla `estudios_potencia`: datos, suministros con
    sus curvas ya leídas en pickle comprimido y PDF), solo en local.
  - Pruebas en `tests/test_potencia.py` (las del programa) y `tests/test_estudio_potencia.py`,
    con curvas sintéticas de `tests/generador_curvas.py`.
- **Supervisión** (`supervision/`, solo supervisores y administradores,
  `almacen.puede_supervisar`): «Panel del equipo», de solo consulta.
  - Filtros: periodo, usuarios y módulos.
  - Indicadores frente al periodo anterior de la misma duración.
  - Resumen por usuario con gráficos por módulo y por mes.
  - Tabla única del trabajo guardado: revisiones, altas y cambios de fichas, solicitudes y su
    seguimiento, análisis de ofertas y sus actualizaciones, estudios y consultas de «Descarga datos API Gemweb» (de la actividad). Al
    pulsar una fila se abre y se descarga su informe, Excel o PDF.
  - Pestaña de actividad. Los intentos de acceso con un usuario que no existe se anotan sin
    usuario (el nombre tecleado va en el detalle), así no aparecen como alguien del equipo.
  - Exportación a Excel con tres hojas (Resumen, Trabajo y Actividad).
  - La lógica está en `supervision/datos.py`, sin Streamlit. Pruebas en
    `tests/test_supervision.py`.
- **Mi trabajo** (`supervision.pagina_mi_trabajo`, para todos): el mismo panel limitado al
  usuario conectado, sin filtro de usuarios ni datos de otros.
  - Se abre con el botón «Mi trabajo» de la barra lateral, encima del nombre.
  - Su página va en la sección sin título (`menu[""]`) y su enlace se oculta por CSS.
- **Equipo de Seguimiento:** la primera importación crea la tabla con los nombres de todas las
  pestañas; al reimportar se respeta tal como se ha dejado en Administración y solo se añaden
  nombres nuevos que lleven suministros activos en el cuadro (`datos._equipo_al_reimportar`).
- **Borrar:** cada usuario puede borrar solo lo que ha creado él (revisiones de SSAA,
  solicitudes y análisis de ofertas, estudios de potencia y envíos de Seguimiento), con
  `estilo.borrar_mios` y `almacen.borrar_*` (comprueban el usuario en la consulta).
- **Fichas e historial de SSAA:** la denominación y el titular de cada CUPS salen del cuadro de
  Seguimiento y Control (`seguimiento.datos.nombres_por_cups`).
- **Menú plegable:** cada módulo tiene una flecha.
  - Al entrar, todos están recogidos salvo el de la página abierta.
  - Lo que cada uno recoge o despliega se guarda en el `localStorage` del navegador
    (`gpMenuEstado`).
  - Script en `estilo.traducir`. El manejador del clic se inserta como `<script>` en la
    página, porque lo que registra el iframe de `components.html` deja de funcionar cuando
    Streamlit lo sustituye.
- **Administración** (solo administradores): `paginas.pagina_usuarios`,
  `paginas.pagina_credenciales` (credenciales de Gemweb comunes) y
  `seguimiento.paginas.pagina_admin` (importar los Excel de seguimiento, equipo, listas de
  valores y los IDs de la aplicación de Outlook) y
  `analisis_ofertas.paginas_regulados.pagina_datos_regulados` (datos regulados por año).
Las páginas de función reciben la cabecera corporativa con `_pagina()` de `inicio.py`, que
además anota en la actividad que se ha abierto la página (una vez por sesión).

**Registro de actividad** (tabla `actividad`). Recoge lo que no queda en otra tabla:
- inicios de sesión y accesos fallidos, en `almacen.comprobar`;
- páginas abiertas;
- consultas a Gemweb, con `registrar_consulta` en `gemweb_extractor/paginas.py`;
- descargas.

**Toda descarga nueva debe usar `estilo.boton_descarga(modulo, contenedor, ...)`** en lugar de
`st.download_button`, para que quede anotada. El detalle es solo texto breve (nombre de
fichero, nº de suministro, periodo). Empezó a registrarse en octubre de 2026.
Arranque: `python lanzador.py --servidor` (puerto 8501) o `streamlit run inicio.py`.

## Uso en equipo (servidor)

Pensado para 9 compañeros en la oficina y por VPN: la app corre en un servidor
(`python lanzador.py --servidor`, puerto 8501, cortafuegos limitado a oficina + VPN) y se
usa desde el navegador. Instalación: `servidor/GUIA_SERVIDOR.md` y
`servidor/instalar_servidor.ps1` (cortafuegos, arranque automático, descargas de ESIOS y
copia diaria de la base de datos). Tarea diaria recomendada para los apuntamientos:
`python -m analisis_ofertas.apuntamientos` (si no está, se calculan al abrir el análisis).

- `almacen.py`: SQLite `revisor_ssaa.db` en `config.CARPETA_DATOS` (variable
  `SSAA_CARPETA_DATOS`), modo WAL y escrituras con `BEGIN IMMEDIATE` para varios usuarios a
  la vez. Tablas: usuarios (PBKDF2-SHA256 con sal, bloqueo 15 min tras 5 fallos, siempre
  queda un admin), contratos + contratos_historial (quién y cuándo), revisiones (cada
  «Revisar SSAA» con su informe Excel). La primera vez importa `contratos_ssaa.json`.
  Copias: `python almacen.py --copia CARPETA`.
- `paginas.py`: inicio de sesión (la primera vez crea el administrador), cambio de
  contraseña obligatorio con la provisional, Historial de revisiones, Fichas de contrato
  (con sus cambios) y Usuarios (solo administradores: altas con contraseña provisional,
  restablecer, desactivar, admin, supervisor). El rol supervisor (columna `supervisor`,
  añadida por `_migrar`) solo da acceso al panel del equipo.
- Las credenciales de Gemweb solo las ve y cambia un administrador.
- La base de datos y sus copias tienen datos de clientes: no van a git (`*.db`).

## Ejecutable

Ya no se genera `.exe`: la plataforma corre en el PC de la oficina y se usa desde el
navegador. `lanzador.py` conserva el soporte de PyInstaller por si se recupera.

## Imagen corporativa

`estilo.py` (CSS, cabecera con logo, secciones numeradas, pie y traductor de los textos
fijos de Streamlit al español) y `.streamlit/config.toml` (tema: granate del logo #970000,
texto #1E1E1E, fondos beis, Arial; sin menú ni botón «Deploy»). Logo e icono en `assets/`
(copiados de `estudio_potencia_cuartohorario/assets`). El informe Excel usa los mismos
colores, Arial, el logo en «Resumen» y páginas ajustadas al ancho. Toda la interfaz en
español: si se añade un widget con textos propios de Streamlit, añadirlos a
`estilo.TRADUCCIONES` (solo se sustituyen textos que coinciden exactamente).

**Números en formato español en todo el programa** (`numeros.py`): los decimales se ven con
coma y los miles con punto (1.234,5678), y lo que se escribe o se pega se entiende con coma o
con punto decimal (un único punto es decimal; el punto escrito pasa a coma al salir de la
casilla). Para mostrar tablas: `estilo.tabla_es(df)` (no `st.dataframe` con floats, que salen
con punto). Para escribir un número con decimales: `estilo.casilla_decimal(...)` (no
`st.number_input`, que solo muestra punto; los enteros —años, meses, ids— sí pueden usar
number_input). Si el número tiene que seguir en `st.session_state[clave]` (otras partes lo leen
o lo fijan, como las `c_*` de Revisión de SSAA): `estilo.casilla_decimal_ss(...)`. Formatos
fijos en tablas: `tabla_es(df, formatos={"€/año": 0, "€/kWh": 4, "Var.": lambda v:
numeros.porcentaje(v, 2, signo=True)})`. En tablas editables con decimales, columnas de texto
(sin punto de miles, para que «1.234» no se confunda) leídas con `numeros.leer` (como
`analisis_ofertas.paginas.editor`), no `NumberColumn` (al pegar «16,56» da 1656). El cuadro
de seguimiento sí muestra miles al editar: `_texto_a_numeros` conserva el número de las
celdas no tocadas.

## Datos

Lee, sin modificarlos, los Excel históricos del proyecto hermano
`..\Descarga_datos_ESIOS` (ruta en `config.CARPETA_ESIOS`, variable `SSAA_CARPETA_ESIOS`):
`AAAA_Historico_PVPC_horario.xlsx` (Total SAH, PERD PVPC) y
`AAAA_Historico_componentes_ESIOS.xlsx` (SSAA QH por componente, `Pérdidas mmm-aa`,
`Pérdidas QH mmm-aa`). Se compara siempre con el último dato publicado que haya en ellos.
Para actualizarlos se usan los scripts de aquel proyecto, no se duplica la descarga.

Claves internas con la convención ESIOS: `(fecha, hora 1..25)` y `(fecha, hora, cuarto)`;
así los días de cambio de hora no necesitan zona horaria.

## Ficheros

| Fichero | Qué hace |
|---|---|
| `inicio.py` | Entrada de la plataforma (acceso, menú, estilo) |
| `app_revision_ssaa.py` | Página «Revisar factura» |
| `ssaa_motor.py` | Cálculo: `Contrato` (índice, agregación, mecanismo, pérdidas, factor), `revisar()`, `diagnostico()` |
| `ssaa_datos_esios.py` | Lectura de los Excel de ESIOS a series |
| `curva_consumo.py` | Lectura de curvas CSV/XLSX/XLS (horaria o QH) y reparto de los días de cambio de hora |
| `gemweb.py` | API de Gemweb (adaptado de `estudio_potencia_cuartohorario/potencia/gemweb.py`): CUPS → id, curva cuartohoraria |
| `lectores_factura/` | `base.py`: `DatosFactura`, `LineaSSAA` y lector genérico (PyMuPDF + regex). Lectores `endesa.py` y `naturgy.py` (grandes cuentas), elegidos por CIF de la comercializadora y registrados en `LECTORES` |
| `graficos.py` | Gráficos Altair en español: serie horaria/QH del índice con la media (SSAA reales) y las referencias del contrato en la leyenda, etiqueta del punto más cercano (fecha, hora y valor); barras de consumo |
| `informe.py` | Excel de revisión y fichas de contrato (`contratos_ssaa.json`, clave CUPS). Hojas: Resumen (factura, cláusula, fórmulas, líneas), «Cálculo N» por línea (parámetros + pasos con fórmula, sustitución, **fórmula viva de Excel** y valor del programa), «Detalle N» (datos horarios; en cláusulas hora a hora cada fila con su fórmula) y Diagnóstico |
| `tests/` | `python -m unittest discover tests`. Incluye las medias reales del Total SAH abr-jun 2026 y una API de Gemweb simulada |
| `facturas_ejemplo/` | Facturas reales de muestra y `esperado.json` con lo que debe leer cada una (fuera de git; lo usa `tests/test_lectores.py`) |
| `revisiones_ssaa/` | Informes guardados `AAAA-MM_CUPS_nºfactura.xlsx` |

## Gemweb

Un solo cliente para toda la plataforma: `gemweb_extractor/cliente.py` (copia de
`API_Gemweb/gemweb_client.py` con un candado al renovar el token). `gemweb.obtener_api()`
devuelve un único objeto por credenciales; `gemweb.ClienteGemweb` (CUPS → suministro y curva
cuartohoraria de la revisión de SSAA) trabaja sobre él. Verificado: mismas respuestas que el
cliente original (inventario y telelecturas).

`https://api.gemweb.es`, XML. Fechas con la hora de FIN del cuarto y siempre 96 cuartos
por día: en marzo lo de las 02:xx se suma a la hora 3 de ESIOS y en octubre se reparte a
medias entre las horas 3 y 4 (`curva_consumo.curva_reloj_a_esios`).

Credenciales, nunca en el repositorio, por este orden: variables `GEMWEB_CLIENT_ID` /
`GEMWEB_CLIENT_SECRET`; `%APPDATA%\ValidadorSSAA\gemweb.json` (guardadas desde la app,
cifradas con DPAPI); `%APPDATA%\EstudioPotencia\gemweb.json`;
`..\API_Gemweb\.streamlit\secrets.toml`.

## GitHub

`origin` = github.com/iyadazig/Herramientas-GE-PE. Se sube cada commit. **Nunca**
datos de clientes (facturas, curvas, CUPS reales, condiciones de contrato, informes) ni
credenciales: están en `.gitignore`. Las pruebas usan CUPS ficticios y bandas genéricas.

## Cálculo paso a paso

`ssaa_motor.formula_clausula(c)` da las fórmulas en texto y `pasos_calculo(r)` los pasos
(clave, fórmula, sustitución, valor). El informe convierte cada clave en una fórmula de
Excel sobre «Detalle N» y los parámetros; verificado recalculando en Excel que coincide
con el programa en techo, banda, media ponderada e indexado cuartohorario.

## Facturas

Una factura puede traer varias líneas de SSAA de periodos distintos (Naturgy regulariza
en la factura de julio los meses de abril, mayo y junio, cada uno con su consumo). Cada
`LineaSSAA` lleva su periodo, kWh, precio €/kWh e importe y se revisa por separado.
Al añadir una factura de muestra, añadir su entrada en `facturas_ejemplo/esperado.json`.
Las pruebas que van a git usan textos sintéticos con la maqueta y cifras inventadas.

## Mecanismos soportados

Regularizaciones sobre un SSAA ya incluido en el precio (las de Endesa grandes cuentas):
- **techo**: cobertura hasta una Referencia de SSAA; cargo = MWh × (SSAA reales − ref.)
  × (1+perd) × 1,015 solo si se supera. Sin abono.
- **banda**: cargo por encima de la ref. superior y abono por debajo de la inferior.

Naturgy — regularización trimestral (banda): Σ meses n [Dif. SSAA n × (1+pérdidas) ×
Ap × Consumo n × HL]. SSAA reales = media aritmética del PFMHORAS_COM (C2_PrecioFinal)
de cada mes; la ficha dice si el contrato **indica la suma de componentes** (por defecto
Restricciones + Procesos OS + Desvíos + REER + Importe participación servicios) o **no
la especifica**. En ambos casos `comprobar_componentes()` prueba todas las combinaciones
de términos del fichero y da la referencia implícita que haría cuadrar cada línea.
Pérdidas estándar 7 % AT (6.xTD) / 17 % BT, Ap 1,02, HL 1,015. Cada mes natural se calcula
aparte (`periodo_calculo="mensual"`: una línea de varios meses se parte; consumo del mes de
la curva o prorrateado por días) y se suma por trimestre natural.
Los resultados de las facturas de muestra no se apuntan aquí (datos de clientes).
El script de descarga guarda la C2 aparte en «PFMHORAS_COM C2 mmm-aa» (no se sustituye
cuando sale la C5); si el contrato fija la C2 se lee esa pestaña, y si falta, la principal
con aviso de la liquidación que tiene.

Además: indexado (+prima), indexado con precio máximo, con mínimo y máximo, y fijo.
Agregación: media aritmética, media ponderada por consumo u hora a hora (QH si curva e
índice son QH). `importe = MWh × precio × (1+perd/100) × factor`.

Cláusulas tipo en `ssaa_motor.PLANTILLAS` (la ficha de cada CUPS guarda cuál es, el tipo
techo/banda y sus referencias; nombres antiguos en `ALIAS_PLANTILLAS`):
- «Endesa grandes cuentas — techo (PVPC)» y «— banda (PVPC)»: Total SAH del
  PVPC_DETALLE_DD, media aritmética, PERD de la tarifa del liquicomún (media aritmética) y
  1,015. Comprobado con una factura real de Endesa 6.2TD: cuadra al céntimo.
- «Endesa grandes cuentas — banda (componentes OS, C2)»: NO usa el PVPC. SSAA reales =
  media aritmética de RT3 [806] + RT6 [807] + BS3 [811] + BALX [1368] + CFP [1286] del
  Excel de componentes en liquidación C2 (copia «Componentes C2 mmm-aa»), cálculo por mes,
  mismas pérdidas y 1,015. Si la factura es anterior a la publicación de la C2, la app avisa
  de que Endesa usó una publicación anterior y debe regularizar en la factura siguiente
  (`revisar(..., fecha_emision=)`). Los meses que ya pasaron a C3+ antes de guardar la copia
  (ene–jun 2026) solo tienen la última liquidación: se avisa.

## Pendiente

- Más comercializadoras y tipologías de factura según lleguen muestras.
- Condiciones de SSAA de los contratos de las dos facturas de muestra: con variantes
  simples (SAH/SSAA ESIOS, pérdidas, 1,015) no sale una referencia constante en Naturgy.
- El 30/09/2026 del Excel de componentes (avance A2) trae valores imposibles (Total SSAA
  ~588 €/MWh, RT3 ~21.645): el motor lo avisa como anómalo.
