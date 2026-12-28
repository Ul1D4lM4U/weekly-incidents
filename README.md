# Pulso · Incidencias semanales

El proceso lee la primera hoja con pandas, valida y concilia las filas y escribe cinco hojas con openpyxl. [Entrada de prueba](docs/input.xlsx) · [Reporte](docs/report.xlsx) · [Consola](docs/run.txt)

La pizzería ficticia La Última Porción recibe reclamos por pizzas frías, pedidos cruzados y entregas sin fainá. El gráfico muestra las altas por día y estado. Abrí Cuarentena para examinar las filas rechazadas o elegí Analizar Excel para cambiar el archivo y la semana.

![Interfaz de Pulso con datos ficticios](docs/ui.png)

## Demo local

Desde la raíz del repositorio, con uv instalado, ejecutá

```sh
uv run --python 3.12 --with-requirements requirements.txt ui.py
```

Abrí [Pulso](http://127.0.0.1:5181). La pantalla inicial analiza un Excel ficticio. Probá otro archivo con las mismas columnas, elegí un lunes y descargá el reporte. El límite de envío es de 5 MB. Los archivos temporales se eliminan al terminar cada análisis.

## Reproducir con uv y Python 3.12

```sh
uv run --python 3.12 --with-requirements requirements.txt report.py docs/input.xlsx semanal.xlsx 2026-03-02
uv run --python 3.12 --with-requirements requirements.txt python -m pytest -q
```

Para recrear la entrada, reemplazá docs/input.xlsx por una ruta nueva y agregá --sample al primer comando. El destino se sobrescribe. Usá libros de confianza sin fórmulas y mantené los identificadores como texto.

## Contrato y reglas

- Columnas ticket, categoria, estado, alta y cierre. Las dos primeras son obligatorias. Se recortan espacios, se compactan espacios internos, los códigos pasan a mayúsculas y la categoría a inicial mayúscula.
- Fechas Excel o ISO local AAAA-MM-DD con hora opcional HH:MM o HH:MM:SS. Sin zona horaria. Alta obligatoria. Se rechazan fechas ambiguas y cierres anteriores al alta.
- Nuevo, pendiente, en curso y abierto son abiertos sin cierre. Resuelto y cerrado exigen fecha de cierre. Cancelado cuenta como otros y admite cierre opcional.
- Se conserva la primera fila válida por código en todo el libro antes de filtrar por semana. La cuarentena conserva los datos originales y el primer error. No se combinan actualizaciones.
- Semana incluye altas desde el lunes indicado hasta el lunes siguiente excluido. Se usa el estado al exportar el origen, incluso si el cierre fue posterior. Fuera contiene otras altas válidas. Categorias ordena los grupos por frecuencia. La media usa horas corridas de cerrados y queda vacía si no hay cierres.

## Control de totales

De 13 filas, seis van a cuarentena, una queda fuera de semana y seis entran al análisis. Tres abiertas, dos cerradas y una cancelada. La media de 4 y 24 horas es 14 h. Los tests releen las hojas y verifican también un origen vacío y una fecha inicial inválida. El proceso trabaja en memoria.

## Recursos de interfaz

Diseño adaptado con [Taste Skill](https://github.com/Leonxlnx/taste-skill). Iconos de [Lucide](https://lucide.dev). Las licencias de los iconos y la tipografía acompañan a los archivos de estilo.
