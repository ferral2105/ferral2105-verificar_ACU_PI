# verificar_ACU

## Versión

1.0

## Autor

Fer

---

# Descripción

El Skill **verificar_ACU** revisa automáticamente los Análisis de Costos Unitarios (ACU) presentados por el Organismo Proponente y los compara con la Base Oficial de ACU de Llamkasun Perú.

La Base Oficial utilizada corresponde al archivo:

BASE_ACU_ESTRUCTURADA.xlsx

El Skill identifica automáticamente las partidas, compara los recursos y genera un reporte consolidado de observaciones técnicas.

No modifica el archivo del proyecto.

No modifica la Base Oficial.

---

# Objetivo

Verificar que los Análisis de Costos Unitarios del proyecto sean consistentes con la Base Oficial.

Comparar automáticamente:

- Nombre de la partida.
- Unidad.
- Rendimiento.
- Mano de Obra.
- Materiales.
- Equipos.
- Subcontratos.
- Recursos adicionales.
- Recursos faltantes.
- Unidad del recurso.
- Cantidad.
- Cuadrilla.

---

# Archivo de entrada

Aceptar un único archivo.

Excel (*.xls)

Excel (*.xlsx)

Corresponde al archivo de Análisis de Costos Unitarios del proyecto.

---

# Base Oficial

El Skill utiliza automáticamente:

BASE_ACU_ESTRUCTURADA.xlsx

No es necesario seleccionarla.

Debe encontrarse dentro de la carpeta del Skill.

---

# Archivo generado

El Skill genera automáticamente:

REPORTE_VERIFICACION_ACU.xlsx

---

# Hojas del reporte

## RESUMEN

Presenta el estado general de todas las partidas.

Incluye:

- Código.
- Nombre.
- Estado.
- Total de observaciones.

---

## COMPARACION_VISUAL

Presenta el ACU del proyecto junto al ACU Base Oficial para facilitar la revisión visual.

Las diferencias se resaltan automáticamente.

---

## DIFERENCIAS

Presenta únicamente las diferencias detectadas.

Incluye:

- Código.
- Partida.
- Recurso.
- Campo.
- Valor Proyecto.
- Valor Base.
- Observación.
- Gravedad.

---

# Funcionamiento

1. Leer el archivo del proyecto.

2. Identificar automáticamente cada partida.

3. Buscar la partida en la Base Oficial.

4. Comparar los recursos.

5. Detectar diferencias.

6. Generar observaciones.

7. Crear el reporte.

---

# Diferencias detectadas

El Skill detecta automáticamente:

- Partidas no encontradas.
- Nombre diferente.
- Unidad diferente.
- Rendimiento diferente.
- Recurso adicional.
- Recurso faltante.
- Unidad del recurso diferente.
- Cantidad diferente.
- Cuadrilla diferente.

---

# Uso

1. Abrir Antigravity.

2. Seleccionar el Skill verificar_ACU.

3. Adjuntar el archivo Excel del proyecto.

4. Ejecutar el Skill.

5. Descargar el archivo REPORTE_VERIFICACION_ACU.xlsx.

---

# Estructura del Skill

verificar_ACU/

├── SKILL.md

├── README.md

└── BASE_ACU_ESTRUCTURADA.xlsx