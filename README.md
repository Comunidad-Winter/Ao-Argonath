# Argonath — Mod de Argentum Online ambientado en la Tierra Media

> **Proyecto de preservación histórica.**  
> Ao-Argonath es un fork de Argentum Online I (VB6, ~2002-2003) modificado para ambientar el mundo del juego en la Tierra Media de J.R.R. Tolkien. Incluye código fuente completo del cliente, servidor, world editor y utilidades auxiliares.

---

> *Esta documentación fue generada por y para **Comunidad-Winter** con el objetivo de preservar recursos de Argentum Online.*

---

## Qué es

**Argentum Online** fue el primer MMORPG gratuito masivo de América Latina, desarrollado por Noland Studios a partir del año 2000 sobre Visual Basic 6, basado en el motor ORE (Online Role Playing Engine) de Baronsoft.

**Argonath** es una modificación particular de ese código fuente que traslada el universo del juego al mundo de la Tierra Media (Tolkien): las ciudades se llaman Hobbiton, Bree, Rivendel, Mirkwood, Edoras, Minas Tirith, etc. Las razas incluyen Humanos, Orcos, Enanos, Hobbits, Uruk-hai, Medio Elfos, Elfos Oscuros y otras; los dioses del servidor son los Valar (Manwë, Varda, Mandos…).

El repositorio contiene una instantánea de trabajo del servidor (~año 2020-2023 según metadatos de archivos), con código fuente y binarios compilados.

---

## Estructura del repositorio

```
Ao-Argonath/
├── Argonath Cliente/          # Cliente VB6 (código fuente + recursos + binario)
│   ├── CODIGO/                # ~147 archivos .bas, .frm, .cls (fuente)
│   ├── Graficos/              # Sprites y tiles en formato .BMP (numerados)
│   ├── Init/                  # Archivos de configuración e índices del cliente
│   ├── Mapas/                 # Mapas del cliente (formato propio AO)
│   ├── Midi/                  # Música de fondo (.mid)
│   ├── Wav/                   # Efectos de sonido (.wav)
│   ├── Capturas/              # Imágenes de pantalla
│   ├── Doc/                   # Documentación histórica (Brief history, FAQ)
│   ├── Client.vbp             # Proyecto Visual Basic 6 del cliente
│   └── Argonath.exe           # Binario compilado del cliente
│
├── Server/                    # Servidor VB6 (código fuente + recursos + binario)
│   ├── Codigo/                # ~72 archivos .bas, .frm, .cls (fuente)
│   ├── Dat/                   # Datos del juego (objetos, NPCs, hechizos, etc.)
│   ├── Maps/                  # ~316 mapas del servidor (3 archivos por mapa)
│   ├── Charfile/              # Archivos de personajes (datos de usuarios)
│   ├── Guilds/                # Datos de clanes/gremios
│   ├── LOGS/                  # Directorio de logs en tiempo de ejecución
│   ├── WAV/                   # Sonidos del servidor
│   ├── Doc/                   # Documentación de comandos GM y configuración
│   ├── SERVER.VBP             # Proyecto Visual Basic 6 del servidor
│   ├── Server.ini             # Configuración principal del servidor
│   └── aserver.exe            # Binario compilado del servidor
│
├── World Editor Argonath - Mod.2020/   # Editor de mapas (fork modificado en 2020)
│   ├── Codigo/                # ~43 archivos fuente VB6 del editor
│   ├── Maps/                  # Mapas editables
│   ├── Graficos/              # Gráficos usados por el editor
│   ├── Dats/                  # Datos auxiliares del editor
│   ├── WorldEditor.vbp        # Proyecto VB6 del world editor
│   ├── WorldEditor.exe        # Binario compilado del editor
│   └── WorldEditor.ini        # Configuración del editor
│
└── Utilidades/                # Herramientas auxiliares y recursos de desarrollo
    ├── Visual Studio 6.0/     # Instalador de VS6 portátil
    ├── World Editor Argonath/ # Versión alternativa del editor
    ├── VisualStudio6.0.exe    # Instalador completo de VS6 (~135 MB)
    ├── vbrun60sp5.exe         # Runtime VB6 SP5 (redistribuible)
    ├── AdminLibSetup.exe      # Librería administrativa
    ├── DIU.exe                # Herramienta de utilidad (no verificado)
    ├── EscaneaPeJotas.exe     # Herramienta de escaneo (no verificado)
    ├── Revisador de Personajes.exe  # Revisor de charfiles
    ├── Indexador.rar          # Indexador de recursos
    └── pakscape011.rar        # Visualizador/extractor de paquetes AO
```

---

## Componentes principales

### 1. Cliente (`Argonath Cliente/`)
- **Lenguaje:** Visual Basic 6
- **Proyecto:** `Client.vbp` → compila a `Argonath.exe`
- **Versión:** 1.2.4
- **Entry point:** `Sub Main` en el módulo `Mod_General` (`General.bas`)
- Motor gráfico 2D tile-based usando DirectX 7 for Visual Basic (`DX7VB.DLL`)
- Red: sockets TCP propietarios vía `CSWSK32.OCX` o `MSWINSCK.OCX`
- Audio: MIDI (`DirectMusic`) + WAV + MP3 vía librería `Bass.bas`

### 2. Servidor (`Server/`)
- **Lenguaje:** Visual Basic 6
- **Proyecto:** `SERVER.VBP` → compila a `aserver.exe`
- **Versión:** 1.2.4
- **Entry point:** `Sub Main` en el módulo `General`
- Servidor de aplicación monohilo (VB6 single-threaded) con bucle de timer
- Acepta conexiones TCP en el puerto `7666` (configurable en `Server.ini`)
- Máximo de usuarios: 50 por defecto (configurable)
- MD5 de cliente verificado en login para evitar clientes modificados

### 3. World Editor (`World Editor Argonath - Mod.2020/`)
- **Lenguaje:** Visual Basic 6
- **Proyecto:** `WorldEditor.vbp` → compila a `WorldEditor.exe`
- Herramienta gráfica para crear y editar mapas del mundo
- Soporte de capas múltiples (suelo, objetos, capa2, capa3, capa4, triggers, bloqueos)
- Usa los mismos gráficos BMP y formato de mapa que el servidor/cliente

### 4. Utilidades (`Utilidades/`)
- Herramientas de administración y soporte para el servidor
- Incluye el runtime de VB6 necesario para ejecutar los binarios
- `pakscape011.rar`: extractor de archivos `.pak` del juego

---

## Cómo funciona (arquitectura básica)

```
[Cliente Argonath.exe]  ←──TCP 7666──→  [Servidor aserver.exe]
        │                                        │
   DirectX 7 (render)                    Archivos .DAT (datos)
   BMP (gráficos)                        Archivos .map/.inf/.dat (mapas)
   MIDI/WAV/MP3 (audio)                  Charfile/ (personajes)
   Init/ (config+índices)               Server.ini (configuración)
```

El cliente conecta al servidor vía TCP. Toda la lógica de juego reside en el servidor. El cliente únicamente renderiza el estado recibido, captura input del usuario y lo envía al servidor mediante un protocolo binario propio.

El servidor carga al inicio todos los datos desde archivos `.dat` (objetos, NPCs, hechizos, mapas) y mantiene el estado del mundo en memoria. El guardado del mundo (`worldsave`) se realiza periódicamente o bajo comando GM `/DOBACKUP`.

---

## Imagenes

<img width="800" height="600" alt="image" src="https://github.com/user-attachments/assets/cb15ae03-1c8d-457e-a321-61af84ccab95" />
<img width="800" height="600" alt="image" src="https://github.com/user-attachments/assets/c336f82b-3d08-4570-bb92-207c7d84f127" />
<img width="800" height="600" alt="image" src="https://github.com/user-attachments/assets/f56b8e4e-69d7-490f-8c98-73d75b2fb674" />
<img width="800" height="600" alt="image" src="https://github.com/user-attachments/assets/3f9c1e6e-5482-48be-a86b-984eaba332b3" />
<img width="800" height="600" alt="image" src="https://github.com/user-attachments/assets/206085ee-425d-4524-8517-bb3d184c0fb6" />
<img width="800" height="600" alt="image" src="https://github.com/user-attachments/assets/59695b58-3039-4cf9-a9de-50f09d128220" />
<img width="800" height="600" alt="image" src="https://github.com/user-attachments/assets/a96b500b-9243-4127-bd15-12e82d8dba09" />
<img width="800" height="600" alt="image" src="https://github.com/user-attachments/assets/6af66f53-37ea-4e20-9e77-ff42716f527a" />
<img width="800" height="600" alt="image" src="https://github.com/user-attachments/assets/68548c01-2424-4dd8-8a69-69566d712a6e" />
<img width="800" height="600" alt="image" src="https://github.com/user-attachments/assets/ab3dfdb0-e8ed-41d3-a4f8-f82a7f74bcc0" />

---

## Instalación / Compilación / Ejecución

### Requisitos
- **Sistema Operativo:** Windows (XP/7/10 con capas de compatibilidad)
- **Runtime VB6:** Instalar `Utilidades/vbrun60sp5.exe` antes de ejecutar los binarios
- **DirectX 7:** Presente en el directorio del cliente (`DX7VB.DLL`, `aamd532.dll`)
- **Para compilar:** Visual Basic 6 (instalador en `Utilidades/VisualStudio6.0.exe`)

### Ejecutar el servidor (binario ya compilado)
1. Configurar `Server/Server.ini` (IP, puerto, MaxUsers, lista de Dioses)
2. Ejecutar `Server/aserver.exe`
3. El servidor cargará los datos desde `Server/Dat/` y los mapas desde `Server/Maps/`

### Ejecutar el cliente (binario ya compilado)
1. Instalar el runtime VB6 si no está presente
2. Asegurarse de que `Argonath Cliente/Init/` contiene los archivos de configuración
3. Ejecutar `Argonath Cliente/Argonath.exe`
4. El cliente se conectará a la IP/puerto configurados en `Init/Inicio.con`

### Compilar desde fuente
1. Instalar Visual Basic 6 SP6
2. Abrir `Client.vbp` o `SERVER.VBP` con el IDE de VB6
3. Compilar (`File → Make EXE`)

> **Nota:** Los archivos `.OCX` deben estar registrados en el sistema. El instalador de VB6 incluido en Utilidades los registra automáticamente.

---

## Estado del proyecto

| Componente | Estado |
|---|---|
| Código fuente cliente | ✅ Completo y compilable (inferido) |
| Código fuente servidor | ✅ Completo y compilable (inferido) |
| Código fuente world editor | ✅ Completo y compilable (inferido) |
| Binarios compilados | ✅ Presentes en el repositorio |
| Mapas del mundo | ✅ 316 mapas presentes |
| Datos del juego | ✅ NPCs, objetos, hechizos, quests presentes |
| Desarrollo activo | ❌ No — proyecto histórico congelado |
| Servidor en producción | ❌ No verificado |

**Este es un proyecto de preservación histórica**, no un proyecto en desarrollo activo. El código corresponde a un fork de Argentum Online I (~2002) modificado para el universo Tolkien, con últimas ediciones detectadas ~2020-2023.

---

## Créditos y licencia

- **Creador original de Argentum Online:** Pablo Ignacio Márquez ("mOrGoLoCk") — Noland Studios
- **Basado en:** ORE (Online Role Playing Engine) de Baronsoft (Aaron — aaron@baronsoft.com)
- **Modificación Argonath:** Jose Tomás García y colaboradores (`www.noland-studios.com.ar`)
- **Fuente de la liberación:** [Foro GS-Zone (Liberación AO Argonath)](https://www.gs-zone.org/temas/liberacion-ao-argonath.99539)
- **World Editor mod 2020:** Modificación del editor original, última edición 2020 (inferido por metadatos)
- **Licencia:** GNU General Public License v2 (verificado en `Licence.txt` del World Editor y en cabeceras de código fuente)

---

## Notas

- Algunos mapas tienen archivo `.map2` adicional (formato extendido), junto al `.map` y `.inf` originales.
- El servidor valida el MD5 del cliente en el login — los hashes aceptados están en `Server.ini` sección `[MD5Hush]`.
- La IP del servidor en `Server.ini` está configurada a `127.0.0.1` (localhost), debe cambiarse para producción.
- El `Motd.ini` en `Server/Dat/` contiene el mensaje del día mostrado al conectar.
- Algunos archivos de mapa están incompletos (sin `.dat`): Mapa164, Mapa170, Mapa178, Mapa186, Mapa194, Mapa202, Mapa308–311.
- Los gráficos están en formato BMP sin comprimir, numerados secuencialmente (miles de archivos).
- Ver [docs/](docs/) para documentación técnica detallada.
