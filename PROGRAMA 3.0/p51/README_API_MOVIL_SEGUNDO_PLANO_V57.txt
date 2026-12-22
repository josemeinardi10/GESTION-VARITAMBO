VARITAMBO API MOVIL SEGUNDO PLANO V57

Corrige el error: ERROR: Error loading ASGI app. Could not import module "main".

Cambios:
- Incluye/restaura main.py original de la API movil.
- Ejecuta uvicorn con --app-dir para que encuentre main.py.
- Agrega diagnostico real de import main con traceback completo en logs.
- Mantiene reparacion de dependencias y preferencia por Python 3.12/3.11 si existen.

Uso recomendado en PC servidor:
1) Copiar APPGV arriba de tu carpeta APPGV actual y aceptar reemplazar/combinar.
2) Ejecutar como administrador: 05_DESINSTALAR_API_MOVIL_SEGUNDO_PLANO.bat
3) Ejecutar como administrador: 06_REPARAR_API_MOVIL_DEPENDENCIAS.bat
4) Ejecutar como administrador: 01_INSTALAR_API_MOVIL_SEGUNDO_PLANO.bat
5) Verificar con: 04_VER_ESTADO_API_MOVIL.bat

Si falla, ejecutar: 07_DIAGNOSTICAR_API_MOVIL_IMPORT.bat y revisar logs/api_mobile_service.log
