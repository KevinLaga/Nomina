<h1 align="center">Nómina</h1>

<p align="center">
  Programa de escritorio que convierte la asistencia del reloj checador en la nómina lista para CONTPAQi.
</p>

<p align="center">
  <img alt="Python" src="https://img.shields.io/badge/Python-3-3776AB?logo=python&logoColor=white">
  <img alt="pandas" src="https://img.shields.io/badge/pandas-150458?logo=pandas&logoColor=white">
  <img alt="Tkinter" src="https://img.shields.io/badge/Tkinter-interfaz-2563EB">
  <img alt="Excel" src="https://img.shields.io/badge/Excel-openpyxl-217346?logo=microsoftexcel&logoColor=white">
</p>

## Por qué lo hice

Cada periodo de pago alguien tenía que sacar las checadas del reloj BioTime (ZKTime), buscar a cada persona en CONTPAQi para ver su salario y calcular a mano días trabajados, séptimo día, IMSS e ISR. Se tardaba mucho y era fácil equivocarse en algo pequeño. Lo hice para el área de nómina de la empresa donde trabajo.

## Qué hace

1. Lee el archivo de asistencia que exporta BioTime.
2. Relaciona a cada persona del reloj con la lista de empleados de su empresa. Los nombres no siempre vienen igual en los dos sistemas, así que la primera vez el programa te enseña las coincidencias y tú las confirmas una sola vez. Después ya las recuerda.
3. Calcula el periodo: días trabajados, séptimo día, IMSS e ISR. Los trabajadores permanentes y los eventuales usan fórmulas de ISR distintas.
4. Genera un Excel con la nómina completa.

Tiene una ventana sencilla (Tkinter) para dar de alta empresas y empleados, y también se puede usar desde la terminal cuando solo quieres correr un periodo rápido.

## Cómo usarlo

Solo necesitas Python 3 en Windows.

1. Descarga o clona el repositorio.
2. Copia los archivos de la carpeta `ejemplos/` a la carpeta principal para probarlo. Son datos inventados.
3. Abre `ABRIR NOMINA.bat`. Instala pandas y openpyxl si faltan y abre el programa.

O desde la terminal:

```bash
pip install pandas openpyxl
python app.py
```

Versión de línea de comandos:

```bash
# la primera vez: relacionar empleados
python nomina.py biotime.csv --setup

# cada periodo
python nomina.py biotime.csv --inicio 01/06/2026 --fin 15/06/2026
```

Si quieres un `.exe` para compartirlo en otra computadora, corre `CREAR EXE (ejecutar una vez).bat`.

## Lista de empleados

Cada empresa tiene su propio archivo separado por tabuladores, con las columnas `ID`, `Nombre`, `Salario Diario`, `SBC` y, opcionalmente, `Tipo` (Permanente o Eventual). Las empresas se registran en `empresas.json`.

Los archivos con datos reales no se suben al repositorio: el `.gitignore` los deja fuera.

## Hecho con

Python, pandas, openpyxl y Tkinter.

## Sobre mí

Soy Kevin González, ingeniero en sistemas de Baja California Sur.

[LinkedIn](https://www.linkedin.com/in/kevin-laga-879415447/) · [GitHub](https://github.com/KevinLaga)
