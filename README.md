<h1 align="center">La Cima</h1>

<p align="center">
  Aplicación en Django que hice para llevar el día a día de un empaque de arándano:<br>
  embarques, inventario de empaque, producción, cosecha y créditos, todo en un solo lugar.
</p>

<p align="center">
  <img alt="Python" src="https://img.shields.io/badge/Python-3.11-3776AB?logo=python&logoColor=white">
  <img alt="Django" src="https://img.shields.io/badge/Django-5.2-092E20?logo=django&logoColor=white">
  <img alt="PostgreSQL" src="https://img.shields.io/badge/PostgreSQL-producción-4169E1?logo=postgresql&logoColor=white">
  <img alt="SQLite" src="https://img.shields.io/badge/SQLite-local-003B57?logo=sqlite&logoColor=white">
</p>

## Por qué lo hice

En la empresa donde trabajo los embarques, la producción y el inventario de empaque se llevaban por separado, y cada factura y reporte semanal se armaba a mano. Lo cambié por una sola aplicación web: la gente captura una vez y de ahí salen los reportes y las facturas en Excel. Le ahorra al equipo unas 10 horas a la semana.

## Qué hace

**Embarques (`empaques`)**
- Captura de embarques con sus productos, presentaciones y tamaños.
- Factura en Excel de un embarque o de cualquier rango de fechas, con filtro por empresa o producto.
- Remisiones y pedimentos, y un reporte diario que se busca por embarque o número de rastreo.
- Almacén de material de empaque con kárdex (cada movimiento de cada artículo).
- Hoja de producción diaria, con Excel del día y de la semana.

**Cosecha (`arandano`)**
- Producción diaria por campo y variedad, y a dónde se fue cada carga.
- Libro de inventario de producción y salidas.

**Créditos (`creditos`)**
- Créditos con garantías, tasa de interés, plan de pagos y abonos.

**Usuarios**
- Inicio de sesión y recuperación de contraseña.
- Dos roles que se crean con un solo comando: *Capturista*, que solo captura, y *Gestor*, que ve listas y exporta reportes.

## Hecho con

- Python 3.11 y Django 5.2
- openpyxl para los archivos de Excel
- SQLite en mi computadora y PostgreSQL en producción (con `DATABASE_URL`)
- WhiteNoise y Gunicorn para el despliegue

## Cómo correrlo

Necesitas Python 3.11 o más reciente.

```bash
git clone https://github.com/KevinLaga/lacima.git
cd lacima

# Windows (PowerShell)
python -m venv venv
.\venv\Scripts\Activate.ps1

# macOS / Linux
# python3 -m venv venv && source venv/bin/activate

pip install -r requirements.txt
python manage.py migrate
python manage.py setup_roles
python manage.py createsuperuser
python manage.py runserver
```

Luego abre http://127.0.0.1:8000 y entra con el usuario que acabas de crear.

Para un servidor real hay que definir estas variables de entorno: `SECRET_KEY`, `DEBUG=False`, `ALLOWED_HOSTS` y `DATABASE_URL`.

## Cómo está organizado

```
lacima/      configuración y rutas del proyecto
empaques/    embarques, inventario de empaque, producción y reportes
arandano/    producción de cosecha e inventario
creditos/    créditos, garantías y abonos
```

## Sobre mí

Soy Kevin González, ingeniero en sistemas de Baja California Sur. De todo lo que he hecho, este es el proyecto del que estoy más orgulloso, porque la gente lo usa todos los días.

[LinkedIn](https://www.linkedin.com/in/kevin-laga-879415447/) · [GitHub](https://github.com/KevinLaga)
