# CLAUDE.md — Registro de Auditorías y Base de OPs (lives-registro-auditorias)

Las reglas generales de trabajo están en el repo privado `lives-instrucciones` (CLAUDE.md). Este archivo solo describe esta herramienta.

## Qué hace
Calidad Manufactura registra aquí sus auditorías. Además, este repo mantiene la base de OPs y los programas de PCP, que usan otras herramientas.
- `registro.html` — **formulario** "Registro de auditorías".
  - Tipos LINEAS, SERVINSP, EMPAQUE y CLIENTE (desde el 09/11/2026 FINAL ya no se ofrece: se registra en el sistema de LIVES; las auditorías Final antiguas tampoco salen en «Buscar y corregir»). `?tipo=` fija el tipo.
  - Carga individual o por hoja de varias filas.
  - También busca, corrige y anula registros.
  - Quien digita (11/12/2026, pedido de Christian): la casilla «Digita» ya no se ve; se llena sola con el usuario que entró (sesión del portal o `?usuario=`), con su nombre de Sistemas (`nombre_sistemas`), y ya no se recuerda en el equipo.
  - Resultado de Empaque y Cliente (11/12/2026, pedido de Christian): dos botones APROBADO / RECHAZADO en vez de lista. El `<select id="resultado">` sigue escondido y es el que guarda el valor (`pintarResBtns()` pinta los botones).
  - `?editar=ID` (10/12/2026) abre directo la corrección de esa auditoría de la app (id `A…`); lo usa el botón Modificar de la tabla de Auditorías de Planta.
- `registro-movil.html` — **formulario para celular** (10/12/2026, rama `entrada-tabla-celular`): para las auditoras en planta. Arriba fijo el tipo (Líneas, Serv. Inspección, Empaque; Cliente no sale en celular desde el 10/12/2026 porque lo digita Athina en PC con los formatos del cliente, salvo al modificar una de Cliente) y la OP; pestañas Lote / Defectos / Cierre con ‹ Anterior y Siguiente ›; abajo fijo el veredicto y GUARDAR. Defectos con frecuentes por tipo, buscador y botones −/+. Usa las mismas funciones que `registro.html` (`registro_buscar`, `registro_guardar_directo`, `registro_corregir_directo` con `?editar=`, `registro_leer`) y la misma forma de datos; guarda captura «EN VIVO» (Cliente «DIGITADO», como `registro.html`). Borrador en el equipo (`lives_regmovil_borrador`). «Registrar otra» conserva tipo, fecha, auditora(s), inspectora y línea. No tiene cola sin señal: si falla, el formulario queda y pide reintentar. Sin barra de filtros: siempre en claro (`data-ls-claro`).
  - 11/12/2026 (pedido de Christian): la OP se elige de una lista de la base de OPs mientras se escribe (`publico_ref_ops`, se lee una vez al tocar la casilla), con grupo y estilo; en Líneas y Serv. Inspección una fila por OP y color, y al tocarla el color queda elegido. Cada proceso guarda su propio avance (OP, lote, muestra, cajas, defectos, resultado, reproceso, comentarios): al cambiar de proceso no se arrastra nada y al volver se recupera; fecha, auditora(s), inspectora y línea se comparten. El borrador del equipo guarda todos los procesos (`porTipo`). Empaque tiene «Comentarios» en Cierre (va como `observacion`, que `registro_guardar_directo` ya guarda; al corregir lo actualiza solo con Rx04). La auditora sale sola según el usuario que entró (nombre de la sesión → `nombre_sistemas` → catálogo de personal) y queda fija; si quien entra no está en el catálogo (ej. Datos e IA), elige de la lista; al modificar se respeta la original. Si la sesión llega tarde, se reintenta hasta 4 veces cada 1,5 s. Bloque por inspectora en Líneas y Serv. Inspección (11/12/2026, pedido de Christian): al guardar, «+ Otra de <inspectora>» sigue en el mismo bloque (misma inspectora; OP y color quedan puestos, se cambian con «Cambiar») y «Otra inspectora» cierra el bloque. Cada auditoría se guarda sola; las del bloque comparten el inicio del token (`M<hora>-…`), que es como `registro_reprocesar_directo` y `registro_por_reprocesar` reconocen el bloque. Arriba de la pestaña Lote se ve la lista de lo guardado en el bloque. Cambiar la inspectora a mano también cierra el bloque.
- Empaque como el FO-234 (11/12/2026, pedido de Christian; `Rx05`; rama `empaque-checklist-cajas` hasta su «sube»), en `registro-movil.html` y en `registro.html`: línea de producto («Usuario» del papel; lista `cat_lineas_producto`, por ahora solo WOMENS), check list OPCIONAL de 16 ítems (`cat_checklist_empaque` → `auditoria_checklist`) y detalle por caja OPCIONAL (n° caja, color de la OP, talla, cantidad, A/R obligatorio por fila, comentario → `auditoria_cajas`). La talla sale de las tallas de la OP en Packing (`publico_ref_tallas_op`, de `encajado_detalle`) y luego de la lista general `cat_tallas`. En el celular va en la pestaña «Cajas» (solo Empaque; las 4 pestañas caben en 360 px). Viajan como `checklist`, `cajasDetalle` y `lineaProducto`; al corregir solo se reemplazan si el formulario los manda (en PC, solo si se cargaron), así no se borra lo que guardó el celular. En Líneas y Serv. Inspección los frecuentes del celular siguen el orden del FO 291; los demás defectos se buscan. El celular tiene «Marcar rechazos como reprocesados (R/A)» en la lista del bloque (interruptor RAU-REP, el mismo de Reprocesar).
- `catalogos.html` — **mantenimiento** de las listas: personal, talleres, destinos, clientes, líneas y defectos.
- `carga/cargar_base.py` — **carga** de la base de OPs y de la base de partidas (desde el 13/11/2026). Ya no hay pantallas para subir: `ops.html` y `partidas.html` se retiraron (decisión de Christian; quedan en el historial de GitHub). Christian deja el Excel en Descargas y dice «sube OPs» o «sube partidas»; Claude corre el script en la PC: primero revisa y compara con la base (`--comparar`, no cambia nada) y, con el «procede», carga. El script no es una pantalla y no lleva los bloques LIVES. El Excel nunca va a GitHub.
  - Acepta dos formas de archivo: el export del sistema de producción (títulos en la fila 1) y los reportes con formato LIVES del sistema de la empresa «Consulta de OPs» y «Consulta de Partidas» (títulos en la fila 3 y un pie «Generado el…» que se salta). En el reporte de OPs la columna Color es el combo. En el de partidas, desde el 13/11/2026, Color y Cód. color son el combo de la OP y su código (ya no el color textil): antes de cargar partidas se comprueba que el Color coincide con los combos de `ops`.
  - Las reglas de lectura son las que tenían las dos pantallas (siguen abajo).
- Reglas de la carga de OPs (eran de `ops.html`): Excel de OPs exportado del sistema de producción (columnas `Cod_GrupoPro`, `Est_Prop`, `OP`, `fec_creacion_op`…). Desde el 04/11/2026 el color de la OP (`ops.color`) sale de la columna `combo` del archivo (colores reales y actuales), ya no de `des_present`; un archivo sin `combo` se rechaza. Todas las herramientas que leen `ops.color` usan ese color. Desde el 27/10/2026 las OPs que vienen en el archivo se reemplazan y las que no vienen se MANTIENEN: una carga nunca borra OPs de la tabla `ops` (ya no hay aviso de "faltan").
  - Desde el 12/11/2026, al terminar la carga dice cuántos cambios se detectaron para Alertas LIVES (`cambios` de la respuesta) y, si la comparación falla (`cambios_error`), lo muestra en rojo: las OPs igual se cargan.
- `consulta-ops.html` — **consulta** "Base de OPs", con Excel.
- Reglas de la carga de partidas (eran de `partidas.html`, desde el 23/10/2026): solo filas visibles; primera pestaña del Excel "Partidas" del sistema ("Desagrupado por OP y OC"). Columnas con los nombres de la fila 1 (PARTIDA, CODIGO DE TELA, NOMBRE DE TELA, CODIGO DE COLOR, NOMBRE DE COLOR, GRUPO, PESO PROGRAMADO, OP, OC); acepta también los del sistema de la fila 2 (`cod_ordprov`, `cod_tela`, `des_tela`, `cod_color`, `des_color`, `cod_grupotex`, `Peso_Progr`, `OP`, `Orden_Corte`) y salta esa segunda fila si viene. Desde el 27/10/2026 las partidas que vienen en el archivo se reemplazan y las que no vienen se mantienen (sin aviso de "faltan"). Sirve para cruzar con otras bases por OP (el grupo es el textil y puede no ser el de la OP, ej. `RES-THY`).
- `consulta-partidas.html` — **consulta** "Base de partidas" (desde el 10/11/2026), igual que la de OPs: buscador, filtros (partida, OP, O/Corte, grupo, cód. tela, cód. color, color), orden por columna, regla 500, filtros en la dirección, Excel LIVES con lo filtrado. Lee la tabla `partidas` directo y la fecha de carga de `publico_estado_copia` (tabla `partidas`). Sin fechas ni cliente (el grupo de la partida es el textil y puede no ser el de la OP).
- `prendas-por-pedido.html` — **análisis** de prendas promedio por pedido según cliente, tipo de pedido, grupo, estilo, etc. Tiene Excel.
- `programas/subir.html` — **carga** de los programas de PCP:
  - Costura: archivo .xlsm, pestaña DESTINO.
  - Acabados: archivo .xlsx, pestaña SERVICIOS.
  - El programa anterior queda guardado.
- `programas/index.html` — **consulta** "Programas de Costura y Acabados". Tiene Excel.

## Base de datos (Supabase lives-datos)
- Auditorías (`registro.html`):
  - Guardar: `registro_guardar_directo`, `registro_corregir_directo` y `registro_anular_directo`. Escriben en `auditorias`, `auditoria_defectos`, `auditoria_colores`, `auditoria_auditoras` y `auditoria_destinos`. Son las mismas tablas de `lives-auditoria-final`.
  - Consultar: `registro_buscar`, `registro_buscaraud`, `registro_leer`, `registro_recientes` y `registro_sugerir`.
  - Aviso «Ya hay N auditoría(s) de este mismo pedido» (`registro_buscar`): Líneas y Servicios juntan por grupo + estilo + color + lote; Empaque por grupo + estilo + color + PO + destino (y OP, desde el 12/11/2026); Cliente por grupo + estilo + PO + destino y, desde el 13/11/2026, solo las que comparten al menos un color (una auditoría de varios colores «A + B» sale con cualquiera de ellos). Registro: `Ra01`.
  - `es_tipo_directo` lee `auditorias_ajustes`.
  - `sync_agregar_cat` agrega un valor al catálogo sobre la marcha.
  - Catálogos: vistas `publico_ref_*`, que salen de las tablas `cat_*` y de `ops`.
- Catálogos (`catalogos.html`): lee directo `cat_personal`, `cat_talleres`, `cat_destinos`, `cat_clientes`, `cat_lineas` y `cat_defectos`. Cambia con `sync_cat_nuevo`, `sync_cat_editar`, `sync_cat_activar` y `sync_defecto_editar`.
  - Pestaña «Personal de Desarrollo» (27/11/2026): lee la vista `publico_des_personal` (sale de `des_personal`; los cortadores se muestran con su código adelante). Usa las mismas tres funciones con `p_que` = `DESPERSONAL`, que derivan a `des_personal_nuevo`, `des_personal_editar` y `des_personal_activar` (solo superusuario). El alta reparte a las listas del WIP (`wm_personas`), Encogimiento (`encog_costureras`, `encog_modelistas`, `encog_cortadores`) y Contramuestras (`cm_listas` ANALISTAS); renombrar mantiene el código y cambia el nombre en lo ya guardado del WIP y Contramuestras; desactivar saca a la persona de las listas. Un cortador se escribe con su código (ej. A999 JUAN PEREZ) y su código no se cambia. En `catalogos.html` esta pestaña va al final de `CATS` (el código usa `CATS[5]` para Defectos).
- OPs:
  - La carga usa `sync_ops_reemplazar`, que reemplaza solo las OPs que vienen en el archivo y mantiene las demás (BD03). Dentro de ella corren la comparación para Alertas LIVES (`opcambios_comparar_`) y la propagación de colores.
  - Esa función exige `es_superusuario()` (sesión de ctalepcio) y el puente de sesión no se la da a un programa fuera del portal (ctalepcio está en `puente_excluidos`, a propósito; no se rodea). Por eso el script deja el archivo ya leído en la tabla de espera `sync_carga_archivo` (BD04, 13/11/2026; lectura e inserción libres) y Claude lo aplica desde su conexión a la base, firmando como ctalepcio dentro de la misma operación, y borra la fila de espera. Los pasos están en el registro `BD04 sync carga archivo`.
  - A Sistemas: `sync_carga_archivo` es solo del banco de pruebas; en SQL Server la base de OPs y la de partidas salen directo de su sistema.
  - Las consultas leen `publico_ref_ops` y la fecha de la última copia en `publico_estado_copia` (de `sync_estado`).
  - La tabla `ops` la usan también Auditoría Final, Captura de Auditorías de Taller y otras.
- Partidas: la carga usa `sync_partidas_reemplazar` (security definer, carga libre para pruebas firmando con el nombre; supervisión no guarda), que reemplaza solo las partidas que vienen en el archivo, mantiene las demás (BD03) y anota la carga en `sync_estado` (fila `partidas`). Lectura libre. Registro: `BD02 base de partidas`.
- Programas:
  - `prog_validar_ops` y `prog_publicar` escriben en `programas_filas`, `programas_filas_ant`, `programas_cols`, `programas_publicaciones` y `sync_estado`.
  - Las consultas leen las vistas `publico_programas` y `publico_programas_estado`.
- Este repo no usa Storage.

## Quién la usa
Según las entradas por el portal de los últimos 30 días al 21/10/2026: 13 personas. Son auditoras de calidad (7), la digitadora de Calidad Manufactura, supervisoras de calidad y de Top Sample, y gerencia.

## Quién puede guardar
- Catálogos y carga de OPs: solo el área de Datos e IA (`es_superusuario()` en la base).
- Carga de partidas: la función sigue libre mientras se prueba, pero desde el 13/11/2026 solo la carga Claude a pedido de Christian (nadie más la subía). En SQL Server, Sistemas exige usuario.
- Publicar programas: lo decide la función de permiso `prog_puede_subir`, con la tabla `permisos`.
- Registrar auditorías: la OP tiene que existir en la base y la auditora tiene que estar en el catálogo de personal.
- A Sistemas: `prog_puede_subir` y `es_superusuario` son las piezas que reemplazan con su seguridad, junto con su control de roles (ver o registrar).

## Pendientes vistos al escribir esto (21/10/2026)
- `registro.html` lee la vista `publico_alias_personal`, que no existe en la base.
- Quedan nombres heredados del Apps Script: la pasarela `jsonp(...)` con acciones guardar, editar y anular. Si se llega por ese camino, sale "Esta acción ya no está disponible".

## Botones por persona (desde el 02/12/2026)
Bloque `lives-botones` (id `lsBotJs`) en `registro.html`, `programas/subir.html`, `programas/index.html`, `catalogos.html`; cada pantalla declara sus botones en `window.LS_BOT`. Códigos `CAT-`, `DIG-`, `PRG-` en `registra_herramientas` (modo `boton`); quién los tiene, en `bot_permisos`; puerta `bot_api`. Se manejan en el Administrador de usuarios. Mientras `libre_hoy` sea verdadero solo anotan el uso, no bloquean. Es candado de pantalla: lo que guarda conserva además su permiso. Si se cambia el texto, id u `onclick` de un botón, revisar su selector.

## Se abre también desde Resultados de Auditorías (03/12/2026)
`registro.html` se abre en una ventana desde `lives-dashboards-calidad/index.html` (botón «+ Registrar»). Expone `lsSinGuardar()` y `lsGuardados()`, que esa ventana consulta al cerrar. Guardar no cambió.

## Subir programas dentro de la consulta (03/12/2026)
`programas/index.html` lleva «+ Subir archivos» (bloque lives-subir): abre `subir.html` en una ventana y al cerrar se vuelve a leer. Sale solo con `prog_puede_subir()` (interruptor `prog`). En celular no le sale a nadie (solo PC). `subir.html` expone `lsTrabajoPendiente` (archivo leído sin publicar). Publicar no cambió; el link directo sigue.
