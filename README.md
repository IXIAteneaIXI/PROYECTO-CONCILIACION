# Herramienta de conciliación bancaria con Python

## 1. Descripción del proyecto

Aplicación desarrollada en Python para automatizar la conciliación de movimientos contables con extractos bancarios mediante el análisis y procesamiento de archivos Excel.

El objetivo es reducir el trabajo manual de conciliación, identificar coincidencias entre apuntes contables y movimientos bancarios, detectar pagos parciales y separar las operaciones que necesitan revisión.

El proyecto está orientado a procesos administrativos, financieros y contables de empresas y autónomos.

## 2. Funcionalidades

La aplicación contempla los siguientes escenarios:

- **Conciliación 1:1:** correspondencia entre un apunte contable y un movimiento bancario.
- **Conciliación 1:N:** correspondencia entre un movimiento bancario y varios apuntes contables, como en el caso de una remesa de cobros.
- **Conciliación N:1:** correspondencia entre varios movimientos bancarios y un único apunte contable.
- **Pagos parciales:** identificación de facturas cuyo importe se ha cobrado solo parcialmente.
- **Revisión manual:** clasificación de registros con información incompleta, inválida o que requiere comprobación.
- **Detección de operaciones pendientes:** identificación de apuntes contables sin correspondencia bancaria y movimientos bancarios sin correspondencia contable.

La aplicación utiliza criterios de coincidencia basados en importes, fechas, referencias y datos descriptivos de las operaciones.

## 3. Tecnologías utilizadas

- **Python:** lenguaje de programación
- **Pandas:** manipulación, transformación y análisis de datos
- **OpenPyXL:** lectura y generación de archivos Excel
- **NumPy:** dependencia utilizada por el entorno de análisis de datos


## 4. Dependencias necesarias para ejecutar el proyecto.

El proyecto necesita dos archivos Excel ubicados en el mismo directorio que el script:

- `movimientos_sinteticos.xlsx`: datos contables ficticios para pruebas.
- `banco_sintetico.xlsx`: movimientos bancarios ficticios para pruebas.

Para ejecutar la aplicación:

```bash
python conciliacion.py'''


## 5. Limitaciones y alcance

Este proyecto constituye una primera versión funcional y un ejercicio de aplicación de Python al ámbito financiero y contable.

Antes de utilizarlo en un entorno empresarial real, sería necesario ampliar las pruebas y validar el comportamiento con diferentes formatos de extractos bancarios y programas contables.

Entre los aspectos que requieren validación adicional se encuentran:

- Diferentes convenciones de signos para cargos, abonos y devoluciones.
- Operaciones duplicadas.
- Casos ambiguos de coincidencia entre terceros y conceptos.
- Pagos parciales y combinaciones de movimientos complejas.
- Formatos de fechas e importes de distintos sistemas de origen.

La clasificación automática no sustituye la supervisión contable. Los casos dudosos deben revisarse antes de dar por cerrada una conciliación.

## 6. Objetivo de desarrollo

El proyecto forma parte de una línea de aprendizaje y desarrollo de soluciones de automatización aplicadas a procesos administrativos, financieros y empresariales.

La evolución prevista contempla mejorar la precisión de los criterios de conciliación, ampliar la cobertura de pruebas y desarrollar nuevas funcionalidades de análisis y automatización de procesos contables.

Autora: Ana Cristina 
Repositorio: https://github.com/IXIAteneaIXI/PROYECTO-CONCILIACION
Tecnologías principales: Python · Pandas · OpenPyXL
