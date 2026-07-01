INSTRUCCIONES DE USO - CARDISO S.A.
===================================

Este proyecto contiene el sistema de digitalización inteligente de inventarios de Cardiso S.A. utilizando Inteligencia Artificial (Gemini 2.5 Flash).

CONTENIDO DEL PROYECTO:
----------------------
1. `app.py`: Servidor backend en Python (maneja el procesamiento de imágenes y la exportación segura del Excel).
2. `index.html`: Panel web de usuario (carga de imágenes, escaneo, validación y control de gráficos).
3. `logo.png`: Logo oficial de Cardiso S.A. para la interfaz.
4. `INVENTARIO 1 JUNIO  2026 3.xlsm`: Plantilla original de Excel de donde se leen y heredan los datos del mes pasado.

REQUISITOS:
----------
- Tener instalado Python 3 (versión 3.8 o superior).
- Instalar la librería openpyxl. Puedes instalarla ejecutando en la consola:
  `pip install openpyxl`

INSTRUCCIONES DE EJECUCIÓN (LOCAL):
----------------------------------
1. Abre una terminal (consola o PowerShell) en esta carpeta.
2. Ejecuta el servidor ejecutando el comando:
     `python app.py`
3. Abre tu navegador web e ingresa a la siguiente dirección:
     `http://localhost:5000`
4. En el panel, haz clic en el botón "API Key Gemini" (abajo a la izquierda).
5. Configura tu(s) API Key(s) de Gemini. Si usas la versión gratuita, ¡puedes pegar múltiples claves separadas por comas! El escáner rotará de clave automáticamente para no interrumpir el proceso si se alcanza el límite diario de una clave.

NOTA DE DEPLOYMENT EN LA NUBE (NETLIFY):
--------------------------------------
Netlify es una plataforma para hosting estático (HTML, CSS y JS del navegador). Como esta aplicación requiere un servidor de Python (`app.py`) para leer y modificar físicamente archivos Excel de tu computadora local y guardarlos en tu carpeta de "Descargas", la aplicación debe ejecutarse localmente en tu máquina (siguiendo los pasos anteriores) para poder exportar y guardar archivos de forma directa.
