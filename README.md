# Datos de los SitRep de la SNGR (Ecuador)

Cada hora, este repositorio lee los informes de situación nacionales por lluvias que publica la
[Secretaría Nacional de Gestión de Riesgos](https://www.gestionderiesgos.gob.ec/sitrep-eventos-de-lluvias-por-alerta-roja/)
y pasa sus tablas a `datos/SitRep_Datos.xlsx`. `datos/estado.json` indica el último SitRep,
si falta alguno y si las sumas cuadran con la portada del informe. `datos/alerta_nube.json` anota los
problemas de lectura (sitio caído, PDF dañado o con otro formato); sin problemas, `alerta_id` va vacío.

No es un producto oficial de la SNGR. Ante cualquier diferencia, vale el PDF original.
