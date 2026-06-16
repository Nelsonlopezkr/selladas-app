# Sistema de Control de Selladas - Coopidrogas

Aplicación web desarrollada con Python y Flask para la gestión y control de selladas, rutas, puestos de descarga y generación de reportes.

## Características

* Gestión de selladas por operario.
* Control de rutas y puestos.
* Historial de registros.
* Dashboard de seguimiento.
* Exportación de reportes a Excel.
* Exportación de reportes a PDF.
* Sistema de autenticación.
* Interfaz web responsive.

## Tecnologías utilizadas

* Python
* Flask
* HTML5
* CSS3
* JSON
* OpenPyXL
* ReportLab
* Werkzeug

## Estructura del proyecto

```text
Selladas-app/
├── app.py
├── exportar.py
├── exportar_pdf_mejorado.py
├── historial.py
├── pdf_service.py
├── data.json
├── requirements.txt
├── static/
└── templates/
```

## Instalación

1. Clonar el repositorio:

```bash
git clone https://github.com/Nelsonlopezkr/selladas-app.git
```

2. Ingresar al proyecto:

```bash
cd selladas-app
```

3. Crear entorno virtual:

```bash
python -m venv .venv
```

4. Activar entorno virtual:

Windows:

```bash
.venv\Scripts\activate
```

5. Instalar dependencias:

```bash
pip install -r requirements.txt
```

6. Ejecutar la aplicación:

```bash
python app.py
```

## Acceso

La aplicación se ejecuta en:

```text
http://localhost:5000
```

## Autor

Nelson López

Estudiante de Ingeniería de Sistemas.

## Licencia

MIT License
