# Dashboard Capacidad-Carga

Prototipo web privado para visualizar el modelo de capacidad-carga a partir del Excel.

## Qué hace

- Lee las hojas `CAPACIDAD` y `CARGA` del Excel.
- Calcula carga semanal distribuida entre fecha de inicio y fecha de fin.
- Calcula % ocupación por perfil y semana.
- Muestra KPIs, gráficos, mapa de calor, alertas y comentarios automáticos.
- Incluye login básico con usuario y contraseña.

## Instalación rápida

1. Instala Python 3.10 o superior.
2. Abre una terminal dentro de esta carpeta.
3. Instala dependencias:

```bash
pip install -r requirements.txt
```

4. Copia el archivo de secretos:

```bash
copy .streamlit\secrets.toml.example .streamlit\secrets.toml
```

En Mac/Linux:

```bash
cp .streamlit/secrets.toml.example .streamlit/secrets.toml
```

5. Ejecuta la app:

```bash
streamlit run app.py
```

6. Abre el enlace local que aparezca en la terminal.

## Usuarios de prueba

Por defecto, si no configuras secretos, la app permite:

- Usuario: `admin`
- Contraseña: `admin123`

Cambia esto antes de usarlo dentro de la empresa.

## Estructura esperada del Excel

### Hoja CAPACIDAD

Columnas necesarias:

- `PERFIL`
- `Nº TRABAJADORES`
- `CAPACIDAD DIARIA (h)`
- `CAPACIDAD SEMANAL (h)`

### Hoja CARGA

Columnas necesarias:

- `PROYECTO`
- `PERFIL`
- `CARGA TOTAL (h)`
- `FECHA INICIO`
- `FECHA FIN`

## Nota importante

Esto es un prototipo funcional. Para una versión definitiva de empresa se recomienda migrar a base de datos, login corporativo y control de permisos por rol.
