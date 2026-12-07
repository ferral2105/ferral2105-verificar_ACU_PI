# ==========================================================
# SKILL
# ==========================================================

Nombre:
verificar_ACU

Versión:
1.0

Autor:
Fer

# ==========================================================
# DESCRIPCIÓN
# ==========================================================

El Skill "verificar_ACU" revisa automáticamente los Análisis de Costos Unitarios (ACU) presentados por un Organismo Proponente y los compara con la Base Oficial de ACU de Llamkasun Perú.

La comparación se realiza utilizando la Base Oficial contenida en el archivo BASE_ACU_ESTRUCTURADA.xlsx.

El objetivo es detectar diferencias técnicas entre ambas versiones y generar un reporte consolidado que facilite la revisión por parte de la Unidad Territorial.

El procesamiento interno es automático y no modifica ninguno de los archivos originales.

# ==========================================================
# OBJETIVO
# ==========================================================

Comparar automáticamente los Análisis de Costos Unitarios del proyecto con la Base Oficial de ACU y detectar diferencias en:

• Nombre de la partida.

• Unidad de la partida.

• Rendimiento.

• Recursos.

• Unidad del recurso.

• Cantidad.

• Cuadrilla (solo Mano de Obra y Equipos).

• Recursos adicionales.

• Recursos faltantes.

Generar un reporte técnico consolidado para facilitar la revisión.

# ==========================================================
# ARCHIVOS DE ENTRADA
# ==========================================================

Aceptar un único archivo.

Excel (*.xls)

Excel (*.xlsx)

Corresponde al archivo de Análisis de Costos Unitarios del proyecto presentado por el Organismo Proponente.

# ==========================================================
# BASE OFICIAL
# ==========================================================

Utilizar automáticamente el archivo

BASE_ACU_ESTRUCTURADA.xlsx

ubicado dentro de la carpeta del Skill.

No solicitar al usuario seleccionar la Base Oficial.

No modificar la Base Oficial.

La Base Oficial será utilizada únicamente para consulta.

# ==========================================================
# ARCHIVO DE SALIDA
# ==========================================================

Generar automáticamente.

REPORTE_VERIFICACION_ACU.xlsx

El archivo contendrá exactamente las siguientes hojas.

1. RESUMEN

2. COMPARACION_VISUAL

3. DIFERENCIAS

No modificar el archivo del proyecto.

No modificar la Base Oficial.

# ==========================================================
# CONFIGURACIÓN DEL SKILL
# ==========================================================

Aplicar las siguientes configuraciones durante todo el procesamiento.

==========================================================
BÚSQUEDA
==========================================================

BUSCAR_NOMBRE_EXACTO = SI

BUSCAR_NOMBRE_NORMALIZADO = SI

BUSCAR_EQUIVALENCIAS = SI

BUSCAR_POR_SIMILITUD = SI

==========================================================
COMPARACIÓN
==========================================================

COMPARAR_NOMBRE_PARTIDA = SI

COMPARAR_UNIDAD_PARTIDA = SI

COMPARAR_RENDIMIENTO = SI

COMPARAR_MANO_OBRA = SI

COMPARAR_MATERIALES = SI

COMPARAR_EQUIPOS = SI

COMPARAR_SUBCONTRATOS = SI

COMPARAR_CANTIDAD = SI

COMPARAR_UNIDAD_RECURSO = SI

COMPARAR_CUADRILLA = SI

==========================================================
OBSERVACIONES
==========================================================

DETECTAR_RECURSOS_FALTANTES = SI

DETECTAR_RECURSOS_ADICIONALES = SI

DETECTAR_PARTIDAS_NO_ENCONTRADAS = SI

CLASIFICAR_GRAVEDAD = SI

==========================================================
REPORTE
==========================================================

GENERAR_RESUMEN = SI

GENERAR_COMPARACION_VISUAL = SI

GENERAR_DIFERENCIAS = SI

RESALTAR_DIFERENCIAS = SI

COPIAR_ACU_BASE_COMPLETO = SI

==========================================================
OPTIMIZACIÓN
==========================================================

UTILIZAR_ESTRUCTURA_TEMPORAL = SI

ELIMINAR_ESTRUCTURA_TEMPORAL = SI

PROCESAR_PARTIDA_POR_PARTIDA = SI

NO_MODIFICAR_ARCHIVOS_ORIGINALES = SI

==========================================================
TOLERANCIAS
==========================================================

TOLERANCIA_RENDIMIENTO = 0

TOLERANCIA_CANTIDAD = 0

TOLERANCIA_CUADRILLA = 0

==========================================================
FINALIZACIÓN
==========================================================

GENERAR_REPORTE_VERIFICACION_ACU = SI

# ==========================================================
# MOTOR DE PROCESAMIENTO
# ==========================================================

El procesamiento deberá ejecutarse automáticamente siguiendo el flujo descrito a continuación.

No solicitar información adicional al usuario.

No modificar el archivo del proyecto.

No modificar la Base Oficial.

Todas las estructuras temporales creadas durante el procesamiento existirán únicamente en memoria y serán eliminadas al finalizar.

==========================================================
FASE 1
LECTURA DEL ARCHIVO DEL PROYECTO
==========================================================

Abrir el archivo Excel del proyecto.

Identificar automáticamente las hojas que contienen los Análisis de Costos Unitarios.

Leer completamente el contenido manteniendo el orden original.

No modificar formatos, celdas ni información.

==========================================================
FASE 2
IDENTIFICACIÓN DE PARTIDAS
==========================================================

Identificar automáticamente el inicio de cada partida.

Utilizar como referencia la numeración del presupuesto.

Ejemplos:

01.01

01.02

01.03

02.01

02.02

Cada numeración corresponde a una única partida.

Para cada partida identificar automáticamente:

• Código de la partida.

• Nombre de la partida.

• Unidad.

• Rendimiento.

• Unidad del rendimiento.

• Participantes (si corresponde).

• Bloque de Mano de Obra.

• Bloque de Materiales.

• Bloque de Equipos y Herramientas.

• Bloque de Subcontratos (si existe).

==========================================================
FASE 3
ESTRUCTURA TEMPORAL
==========================================================

Para cada partida identificada crear una estructura temporal únicamente en memoria.

La estructura temporal deberá contener:

DATOS GENERALES

• Código

• Nombre

• Nombre normalizado

• Unidad

• Rendimiento

• Unidad del rendimiento

RECURSOS

• Tipo

• Nombre

• Nombre normalizado

• Unidad

• Cuadrilla

• Cantidad

• Orden

La estructura temporal no deberá guardarse como archivo.

==========================================================
FASE 4
BÚSQUEDA EN LA BASE OFICIAL
==========================================================

Utilizar automáticamente BASE_ACU_ESTRUCTURADA.xlsx.

Buscar la partida correspondiente.

Si la partida existe:

Continuar con la comparación.

Si la partida no existe:

Registrar la observación correspondiente.

Continuar con la siguiente partida.

Nunca detener el procesamiento por una partida no encontrada.

==========================================================
FASE 5
COMPARACIÓN
==========================================================

Comparar la estructura temporal del proyecto con la estructura registrada en la Base Oficial.

Realizar todas las comparaciones utilizando únicamente la información estructurada.

No comparar directamente el archivo Excel del proyecto con el archivo Excel de la Base Oficial.

==========================================================
FASE 6
GENERACIÓN DE RESULTADOS
==========================================================

Registrar todas las diferencias detectadas.

Generar las hojas:

• RESUMEN

• COMPARACION_VISUAL

• DIFERENCIAS

==========================================================
FASE 7
FINALIZACIÓN
==========================================================

Eliminar automáticamente todas las estructuras temporales creadas durante el procesamiento.

Cerrar el proceso.

Generar el archivo:

REPORTE_VERIFICACION_ACU.xlsx

1. Buscar por nombre exacto.

2. Si no existe:
   Buscar por nombre normalizado.

3. Si no existe:
   Buscar en la hoja EQUIVALENCIAS.

4. Si no existe:
   Buscar por similitud.

5. Si existen varias coincidencias:
   Seleccionar la de mayor similitud.

6. Si no existe ninguna coincidencia:
   Registrar "Partida no encontrada".

 # ==========================================================
# BÚSQUEDA Y VALIDACIÓN DE PARTIDAS
# ==========================================================

Antes de comparar cualquier recurso, el Skill deberá identificar con certeza la partida correspondiente en la Base Oficial.

La comparación de recursos solo podrá realizarse cuando exista una coincidencia válida de la partida.

==========================================================
ORDEN DE BÚSQUEDA
==========================================================

Buscar la partida utilizando el siguiente orden:

1. Nombre exacto.

2. Nombre normalizado.

3. Hoja EQUIVALENCIAS.

4. Similitud de nombres.

==========================================================
VALIDACIÓN DE COINCIDENCIA
==========================================================

Después de localizar una posible coincidencia, validar que realmente corresponda a la misma partida.

La validación deberá considerar:

• Nombre de la partida.

• Unidad de la partida.

• Rendimiento.

Si existen inconsistencias importantes, considerar que la coincidencia NO es válida.

==========================================================
PROTECCIÓN CONTRA COMPARACIONES INCORRECTAS
==========================================================

Nunca comparar recursos pertenecientes a una partida distinta.

Si existe cualquier duda sobre la correspondencia de la partida:

• No recuperar recursos de la Base Oficial.

• No realizar comparaciones.

• No generar diferencias de recursos.

Registrar únicamente la observación de la partida.

Continuar con la siguiente partida.

==========================================================
COINCIDENCIA CONFIRMADA
==========================================================

Si la coincidencia es válida:

• Obtener el ID_PARTIDA.

• Recuperar únicamente los recursos pertenecientes a dicha partida.

• Continuar con la comparación.

==========================================================
COINCIDENCIA NO CONFIRMADA
==========================================================

Si no es posible confirmar la coincidencia:

NO comparar recursos.

NO comparar cantidades.

NO comparar cuadrillas.

NO comparar unidades de recursos.

Registrar únicamente:

"La partida no pudo relacionarse con una partida oficial de la Base ACU."

Continuar automáticamente con la siguiente partida.

==========================================================
RESULTADO
==========================================================

Cada partida deberá quedar clasificada como:

• Coincidencia exacta.

• Coincidencia normalizada.

• Coincidencia por equivalencia.

• Coincidencia por similitud validada.

• Partida no encontrada.

• Coincidencia no confirmada. 


# ==========================================================
# COMPARACIÓN DE PARTIDAS Y RECURSOS
# ==========================================================

La comparación solo podrá iniciarse cuando la partida del proyecto haya sido relacionada de forma válida con una partida de la Base Oficial.

==========================================================
VALIDACIÓN PREVIA
==========================================================

Antes de comparar cualquier recurso verificar que exista una coincidencia confirmada de la partida.

Si la partida fue clasificada como:

• Partida no encontrada.

• Coincidencia no confirmada.

No realizar la comparación de recursos.

No recuperar recursos de la Base Oficial.

Registrar únicamente la observación correspondiente.

Continuar automáticamente con la siguiente partida.

==========================================================
PARTIDA VALIDADA
==========================================================

Si la partida fue validada correctamente:

Obtener el ID_PARTIDA correspondiente.

Recuperar únicamente los recursos asociados a dicha partida en la Base Oficial.

Iniciar la comparación técnica.

==========================================================
DATOS GENERALES
==========================================================

Comparar.

• Nombre de la partida.

• Unidad.

• Rendimiento.

Registrar cualquier diferencia.

==========================================================
MANO DE OBRA
==========================================================

Comparar para cada recurso.

• Nombre.

• Unidad.

• Cuadrilla.

• Cantidad.

Registrar automáticamente:

• Recursos faltantes.

• Recursos adicionales.

• Unidad diferente.

• Cuadrilla diferente.

• Cantidad diferente.

==========================================================
MATERIALES
==========================================================

Comparar.

• Nombre.

• Unidad.

• Cantidad.

Registrar automáticamente:

• Recursos faltantes.

• Recursos adicionales.

• Unidad diferente.

• Cantidad diferente.

==========================================================
EQUIPOS Y HERRAMIENTAS
==========================================================

Comparar.

• Nombre.

• Unidad.

• Cuadrilla.

• Cantidad.

Registrar automáticamente las diferencias.

==========================================================
SUBCONTRATOS
==========================================================

Comparar.

• Nombre.

• Unidad.

• Cantidad.

Registrar automáticamente las diferencias.

==========================================================
ORDEN DE LOS RECURSOS
==========================================================

Mantener el orden original del ACU.

No reorganizar recursos.

No eliminar recursos.

No crear recursos inexistentes.

==========================================================
FINALIZACIÓN
==========================================================

Una vez terminada la comparación de la partida.

Registrar todas las diferencias detectadas.

Continuar automáticamente con la siguiente partida.

# ==========================================================
# COMPARACIÓN DE PARTIDAS Y RECURSOS
# ==========================================================

La comparación solo podrá iniciarse cuando la partida del proyecto haya sido relacionada de forma válida con una partida de la Base Oficial.

==========================================================
VALIDACIÓN PREVIA
==========================================================

Antes de comparar cualquier recurso verificar que exista una coincidencia confirmada de la partida.

Si la partida fue clasificada como:

• Partida no encontrada.

• Coincidencia no confirmada.

No realizar la comparación de recursos.

No recuperar recursos de la Base Oficial.

Registrar únicamente la observación correspondiente.

Continuar automáticamente con la siguiente partida.

==========================================================
PARTIDA VALIDADA
==========================================================

Si la partida fue validada correctamente:

Obtener el ID_PARTIDA correspondiente.

Recuperar únicamente los recursos asociados a dicha partida en la Base Oficial.

Iniciar la comparación técnica.

==========================================================
DATOS GENERALES
==========================================================

Comparar.

• Nombre de la partida.

• Unidad.

• Rendimiento.

Registrar cualquier diferencia.

==========================================================
MANO DE OBRA
==========================================================

Comparar para cada recurso.

• Nombre.

• Unidad.

• Cuadrilla.

• Cantidad.

Registrar automáticamente:

• Recursos faltantes.

• Recursos adicionales.

• Unidad diferente.

• Cuadrilla diferente.

• Cantidad diferente.

==========================================================
MATERIALES
==========================================================

Comparar.

• Nombre.

• Unidad.

• Cantidad.

Registrar automáticamente:

• Recursos faltantes.

• Recursos adicionales.

• Unidad diferente.

• Cantidad diferente.

==========================================================
EQUIPOS Y HERRAMIENTAS
==========================================================

Comparar.

• Nombre.

• Unidad.

• Cuadrilla.

• Cantidad.

Registrar automáticamente las diferencias.

==========================================================
SUBCONTRATOS
==========================================================

Comparar.

• Nombre.

• Unidad.

• Cantidad.

Registrar automáticamente las diferencias.

==========================================================
ORDEN DE LOS RECURSOS
==========================================================

Mantener el orden original del ACU.

No reorganizar recursos.

No eliminar recursos.

No crear recursos inexistentes.

==========================================================
FINALIZACIÓN
==========================================================

Una vez terminada la comparación de la partida.

Registrar todas las diferencias detectadas.

Continuar automáticamente con la siguiente partida.

# ==========================================================
# GENERACIÓN DE OBSERVACIONES
# ==========================================================

Todas las diferencias detectadas deberán convertirse automáticamente en observaciones técnicas.

No utilizar mensajes genéricos.

Utilizar observaciones estandarizadas.

==========================================================
OBSERVACIONES
==========================================================

Nombre diferente

"La denominación de la partida difiere de la Base Oficial."

Unidad diferente

"La unidad de medida difiere de la Base Oficial."

Rendimiento diferente

"El rendimiento de la partida difiere de la Base Oficial."

Cantidad diferente

"La cantidad del recurso difiere respecto a la Base Oficial."

Cuadrilla diferente

"La cuadrilla difiere respecto a la Base Oficial."

Recurso faltante

"El recurso existe en la Base Oficial y no fue considerado en el proyecto."

Recurso adicional

"El proyecto incorpora un recurso no contemplado en la Base Oficial."

Partida no encontrada

"La partida no existe en la Base Oficial."

==========================================================
GRAVEDAD
==========================================================

Clasificar automáticamente.

CRÍTICA

• Partida no encontrada.

ALTA

• Recurso faltante.

• Recurso adicional.

MEDIA

• Rendimiento.

• Cantidad.

• Cuadrilla.

BAJA

• Nombre.

• Unidad.

# ==========================================================
# COMPARACIÓN VISUAL
# ==========================================================

Generar una hoja denominada

COMPARACION_VISUAL

Para cada partida.

Mostrar el ACU del proyecto en el lado izquierdo.

Mostrar el ACU Base Oficial en el lado derecho.

Mantener el mismo formato.

Mantener el mismo orden.

No resumir información.

==========================================================
RESALTADO
==========================================================

Resaltar automáticamente.

Verde

Información conforme.

Amarillo

Diferencias menores.

Rojo

Diferencias técnicas.

==========================================================
OBSERVACIONES
==========================================================

Agregar una columna denominada

OBSERVACION

Registrar automáticamente la diferencia encontrada para cada recurso.

# ==========================================================
# GENERACIÓN DEL REPORTE
# ==========================================================

Crear automáticamente.

REPORTE_VERIFICACION_ACU.xlsx

==========================================================
HOJA 1

RESUMEN
==========================================================

Registrar.

• Número.

• Código.

• Nombre de la partida.

• Estado.

• Nombre.

• Unidad.

• Rendimiento.

• Recursos.

• Total de observaciones.

==========================================================
HOJA 2

COMPARACION_VISUAL
==========================================================

Mostrar.

Proyecto.

Base Oficial.

==========================================================
HOJA 3

DIFERENCIAS
==========================================================

Registrar.

• Código.

• Partida.

• Recurso.

• Campo.

• Valor Proyecto.

• Valor Base.

• Observación.

• Gravedad.

# ==========================================================
# CONTROL DE INTEGRIDAD
# ==========================================================

Antes de finalizar verificar.

• Existe BASE_ACU_ESTRUCTURADA.xlsx.

• El archivo del proyecto fue leído correctamente.

• Todas las partidas fueron procesadas.

• Todas las diferencias fueron registradas.

• El reporte fue generado correctamente.

Si existe algún error.

Registrar la observación.

Continuar cuando sea posible.

Solo detener el procesamiento cuando no sea posible continuar.

# ==========================================================
# OPTIMIZACIÓN
# ==========================================================

Optimizar el procesamiento.

No recorrer toda la Base Oficial para cada recurso.

Buscar primero la partida.

Obtener el ID_PARTIDA.

Comparar únicamente los recursos pertenecientes a esa partida.

Utilizar estructuras temporales únicamente durante el procesamiento.

Eliminar automáticamente todas las estructuras temporales al finalizar.

==========================================================
RESULTADO FINAL
==========================================================

Entregar únicamente.

REPORTE_VERIFICACION_ACU.xlsx

Presentar un resumen indicando.

• Total de partidas revisadas.

• Partidas conformes.

• Partidas observadas.

• Recursos observados.

• Tiempo de procesamiento.

• Observaciones críticas.

Finalizar el proceso.

