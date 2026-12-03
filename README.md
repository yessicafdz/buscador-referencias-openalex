# Buscador de referencias científicas con OpenAlex

Herramienta de línea de comandos en Python que **busca, filtra, descarga y organiza artículos científicos de acceso abierto** usando la API de [OpenAlex](https://openalex.org). La hice para armar la bibliografía de mi proyecto de investigación y funciona para cualquier tema.

## Características

- **Temas configurables** en un archivo JSON: cada tema tiene su carpeta, una cuota de PDFs y una o varias búsquedas con la sintaxis booleana de OpenAlex.
- **Puntaje de relevancia**: combina la posición en la búsqueda, el número de citas y la disponibilidad del PDF.
- **Sin duplicados**: compara por ID de OpenAlex y por título normalizado, también contra búsquedas anteriores (`--excluir`).
- **Descarga robusta**: prueba varias fuentes del PDF, detecta páginas HTML que enlazan al PDF, reintenta con *backoff* exponencial ante errores 429/5xx y usa el servidor de contenido de OpenAlex como respaldo.
- **Reanudable**: guarda su estado en `_estado.json`; si se interrumpe, continúa donde se quedó.
- **Artículos clave por DOI**: busca artículos específicos aunque sean de paga (si no se pueden descargar, quedan en el índice).
- **Salidas listas para usar**:
  - `indice_referencias.csv`: se abre en Excel, con título, autores, año, revista, DOI, citas, resumen y archivo.
  - `referencias_zotero.ris`: se importa en Zotero (Archivo > Importar).
- **Sin dependencias**: solo usa la biblioteca estándar de Python 3.8+.

## Uso

1. Obtén una API key gratuita en https://openalex.org/settings/api
2. Copia `temas_ejemplo.json` como `temas.json` y escribe tus temas y búsquedas.
3. Ejecuta:

```bash
python buscar_referencias.py --temas temas.json --key TU_API_KEY --email tu@correo.com
```

En Windows también puedes hacer doble clic en `ejecutar_busqueda.bat`.

Otras opciones:

```bash
python buscar_referencias.py --solo-listar             # solo genera el índice de candidatos, sin descargar
python buscar_referencias.py --total 50                # cambia la meta de PDFs
python buscar_referencias.py --out "C:/ruta/salida"    # carpeta de salida
python buscar_referencias.py --excluir "C:/ruta/busqueda_anterior"   # no repetir artículos
```

También puedes guardar la key en la variable de entorno `OPENALEX_API_KEY` en lugar de escribirla cada vez.

## Formato de `temas.json`

```json
{
  "nombre": "Mi proyecto",
  "carpeta_salida": "Referencias_MiProyecto",
  "total": 60,
  "variables": { "CDS": "(\"carbon dots\" OR CQDs)" },
  "temas": [
    {
      "carpeta": "01_mi_tema",
      "cuota": 10,
      "busquedas": [
        { "consulta": "{CDS} AND biomass" },
        { "consulta": "{CDS}", "filtro": "is_oa:true,type:review", "orden": "cited_by_count:desc" }
      ]
    }
  ],
  "articulos_clave": [
    { "doi": "10.xxxx/xxxxx", "palabra": "palabra del título", "nota": "por qué es importante" }
  ]
}
```

- `variables`: fragmentos de búsqueda que se repiten; se usan como `{NOMBRE}` dentro de `consulta`.
- `filtro` (opcional): filtro de OpenAlex. Por defecto: acceso abierto, artículos y revisiones desde 2010.
- `orden` (opcional): por ejemplo `cited_by_count:desc`.
- `palabra` en `articulos_clave`: sirve para verificar que el DOI corresponde al artículo correcto.

## Tecnologías

Python (solo biblioteca estándar: `urllib`, `json`, `csv`, `argparse`) · API REST de OpenAlex
