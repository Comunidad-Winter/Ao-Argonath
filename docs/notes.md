# Notas de Preservación y Análisis — Ao-Argonath

> *Esta documentación fue generada por y para **Comunidad-Winter** con el objetivo de preservar recursos de Argentum Online.*

---

## 1. Contexto Histórico

**Ao-Argonath** es un testimonio viviente del auge de las modificaciones (o "mods") de Argentum Online que florecieron en América Latina a principios de la década de 2000. 

El proyecto destaca por su total inmersión en la cosmología de **El Señor de los Anillos** de J.R.R. Tolkien:
- Las localizaciones clásicas de Argentum (Ullathorpe, Nix, Banderbill) se renombraron y remapearon para emular la geografía de la Tierra Media (Hobbiton, Rivendel, Minas Tirith, Minas Morgul).
- El panteón de deidades del juego (utilizado para la jerarquía de los Game Masters) fue adaptado a los **Valar** (Manwë, Mandos, Elentári, etc.).
- Las facciones (Realistas y Caóticos) se rediseñaron en torno a los ejércitos de la Luz y la Oscuridad.

---

## 2. Hallazgos del Análisis de Código

### Validación MD5 (Seguridad Legacy)
El servidor implementa un sistema para prevenir trampas y clientes inyectados/modificados calculando el hash MD5 del binario cliente (`Argonath.exe`).
- La función de hashing reside en `aamd532.dll` (cargada por el cliente).
- El servidor lee los hashes aceptados desde la sección `[MD5Hush]` de `Server.ini`.
- **Nota para desarrollo/pruebas:** Si compilas una nueva versión del cliente, debes desactivar esta comprobación en el código del servidor o actualizar el hash MD5 resultante en `Server.ini` para evitar desconexiones automáticas al loguear.

### Formato de Mapas Incompletos
Durante la indexación del servidor, se detectó que ciertos mapas no cuentan con sus archivos `.dat` de metadatos correspondientes (ej. Mapa 164, 170, 178, 186, 194, 202, y los mapas del 308 al 311). Esto indica que:
- Son zonas en construcción que quedaron huérfanas en la liberación original.
- Cargar o intentar teletransportarse a estos mapas podría arrojar excepciones en tiempo de ejecución (Run-time error '53': File not found) si el servidor no realiza la validación previa de existencia del archivo.

### Limpieza de Código y Estilo
El código conserva el estilo de desarrollo típico de los programadores amateurs de habla hispana en los 2000:
- Uso extensivo de variables globales y arrays estáticos.
- Nombres de variables y funciones que mezclan inglés y español (`UserList`, `SendData`, `NPCType`, `EsDios`, `Hechizos`).
- Comentarios coloquiales y anotaciones graciosas en el código original.

---

## 3. Recomendaciones para Modernización

Para cualquier desarrollador de **Comunidad-Winter** que desee restaurar o migrar este servidor:
1. **Evitar Visual Basic 6 en Producción:** Compilar el servidor de VB6 es viable hoy en día, pero la estabilidad bajo sistemas operativos modernos es deficiente y carece de soporte multihilo real. Se recomienda utilizar el código de Ao-Argonath como plano de diseño/reglas de juego y migrar la lógica a implementaciones modernas en C# (.NET) o Java.
2. **Migración de Base de Datos:** Los archivos `.dat` (en realidad formato INI) y `.char` (archivos planos de texto con los datos de personaje) son propensos a corromperse y lentos de procesar. Deben migrarse a motores de bases de datos relacionales como SQLite o PostgreSQL.
3. **Conversión de Gráficos:** Los miles de BMP de 24/32 bits sin comprimir en `Graficos/` deberían empaquetarse en archivos indexados o spritesheets PNG para acelerar los tiempos de carga en motores gráficos modernos.
