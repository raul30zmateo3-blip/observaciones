# Control de Redes de Alcantarillado – Pasco

Página pública: https://raul30zmateo3-blip.github.io/observaciones/redes/

- `index.html`: la página (Resumen, Topografía, Mecánica de suelos, Alcantarillado, Buzones, Domiciliarias y Buscar tramo).
- `datos.json`: datos de las hojas DASHBOARD TOPOGRAFÍA, DASHBOARD MECANICA DE SUELOS, DASHBOARD ALCANTARILLADO, DASHBOARD BUZONES y de las hojas TOPOGRAFIA, MECANICA DE SUELOS, ALCANTARILLADO y DATA BUZONES del Excel «V. CONTROL REDES ALCANTARILLADO - PASCO.xlsx». Se actualiza automáticamente a las 9:50 a. m. y 4:50 p. m. (hora de Lima).
- `extraer.py`: convierte el Excel en `datos.json` (`python3 extraer.py redes.xlsx datos.json [domiciliarias.xlsx]`).
- `domiciliarias.py`: lee «V. CONTROL DOMICILIARIAS - PASCO.xlsx» (hojas DASHBOARD ALCANTARILLADO, DOMICILIARIAS ALCANTARILLADO y DOMICILIARIAS AGUA) para la clave `domiciliarias` de `datos.json`. Si ese Excel falta o da error, se conservan los datos de domiciliarias anteriores y la parte de redes se actualiza igual.
