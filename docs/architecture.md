# Arquitectura técnica — Ao-Argonath

> *Esta documentación fue generada por y para **Comunidad-Winter** con el objetivo de preservar recursos de Argentum Online.*

---

## Visión general

Ao-Argonath es una arquitectura **cliente-servidor** clásica de dos capas, sin capa intermedia. Toda la lógica de juego reside en el servidor. El cliente es un thin-client que renderiza estado y captura input.

```
┌─────────────────────────────────────────────────────────────┐
│                    CLIENTE (Argonath.exe)                    │
│                                                             │
│  DirectX 7 (render 2D)  │  MIDI/WAV/MP3 (audio)           │
│  TileEngine (tiles/BMP) │  Formularios VB6 (UI)           │
│  TCP.bas (protocolo)    │  GameIni.bas (config)           │
└──────────────┬──────────────────────────────────────────────┘
               │  TCP puerto 7666 (protocolo binario propio)
               │  CSWSK32.OCX / MSWINSCK.OCX
               │
┌──────────────▼──────────────────────────────────────────────┐
│                    SERVIDOR (aserver.exe)                    │
│                                                             │
│  TCP.bas (~561 KB) — manejador central de protocolo        │
│  GameLogic.bas — lógica principal del juego                │
│  SistemaCombate.bas — sistema de combate                   │
│  AI_NPC.bas — inteligencia artificial de NPCs             │
│  FileIO.bas — carga de datos al inicio                     │
│  Modulo_UsUaRiOs.bas — gestión de usuarios                 │
│                                                             │
│  ┌──────────┐  ┌──────────┐  ┌──────────┐  ┌──────────┐  │
│  │  Dat/    │  │  Maps/   │  │Charfile/ │  │ Guilds/  │  │
│  │ (datos)  │  │ (mapas)  │  │(chars)   │  │(clanes)  │  │
│  └──────────┘  └──────────┘  └──────────┘  └──────────┘  │
└─────────────────────────────────────────────────────────────┘
               ↑
┌──────────────┴──────────────────────────────────────────────┐
│             WORLD EDITOR (WorldEditor.exe)                   │
│  Editor visual de mapas — opera sobre archivos .map/.inf   │
│  fuera de línea, sin conexión al servidor                  │
└─────────────────────────────────────────────────────────────┘
```

---

## Protocolo de red

- **Transporte:** TCP/IP (conexión persistente por usuario)
- **Puerto por defecto:** `7666` (configurable en `Server.ini`)
- **Implementación:** Módulo `TCP.bas` en ambos lados
- **Formato de mensajes:** Binario propietario. El primer byte identifica el comando; los siguientes bytes son los parámetros según el comando.
- **Buffer de socket:** 2048 bytes por conexión (`SOCKET_BUFFER_SIZE = 2048`)
- **Cola de comandos por cliente:** 1000 comandos (`COMMAND_BUFFER_SIZE = 1000`)
- **Verificación de integridad:** El servidor verifica el MD5 del ejecutable cliente al login. Los hashes aceptados se configuran en `Server.ini` sección `[MD5Hush]`.
- **CRC:** Clave de mezcla configurable (`CrcSubKey`) en `Server.ini`

### Rutas de envío de datos (broadcast/unicast)
El servidor define constantes para dirigir mensajes a distintos destinos:

| Constante | Valor | Descripción |
|---|---|---|
| `ToIndex` | 0 | Un solo usuario |
| `ToAll` | 1 | Todos los usuarios |
| `ToMap` | 2 | Usuarios en el mismo mapa |
| `ToPCArea` | 3 | Usuarios en el área del jugador |
| `ToNone` | 4 | Ninguno (descartar) |
| `ToAllButIndex` | 5 | Todos menos el emisor |
| `ToMapButIndex` | 6 | Mapa menos el emisor |
| `ToGM` | 7 | Solo Game Masters |
| `ToGuildMembers` | 9 | Miembros del clan |
| `ToAdmins` | 10 | Administradores |

---

## Motor gráfico del cliente

- **API:** DirectX 7 for Visual Basic (`DX7VB.DLL`)
- **Módulo central:** `TileEngine.bas` (~69 KB — el archivo de código más grande del cliente)
- **Tiles:** 32×32 píxeles (`TileSizeX = 32`, `TileSizeY = 32`)
- **Ventana de visión:** 17×13 tiles (`XWindow = 17`, `YWindow = 13`)
- **Formato gráfico:** BMP sin comprimir, referenciados por índice numérico
- **Índice gráfico:** `Init/Graficos.ind` mapea número de gráfico → archivo BMP en `Graficos/`
- **Gestión de bitmaps:** Clase `CBmpMan.cls`
- **Iluminación:** `Mod_Lighting.bas` (sistema de iluminación básico)
- **Rotaciones/sprites:** `Rotations.bas`
- **Efectos visuales:** `MOd_FX.bas`

---

## Sistema de mapas

Cada mapa se representa con tres archivos (servidor) o dos (cliente):

| Extensión | Contenido |
|---|---|
| `.map` | Datos de tiles (terreno, capas gráficas) — 130.273 bytes fijo |
| `.inf` | Información de celdas (bloqueos, triggers, NPCs, objetos spawneados) — 160.010 bytes fijo |
| `.dat` | Metadatos del mapa (nombre, música, tipo de zona, ciudades) |
| `.map2` | Formato extendido (solo algunos mapas, 420.000 bytes) — *probable* formato alternativo |

- **Total de mapas:** 316 (Mapa1 a Mapa316, con algunos huecos)
- **Tamaño de mapa:** 100×100 tiles (`XMaxMapSize = 100`, `YMaxMapSize = 100`)
- **Posición inicial de personajes:** Mapa 1, tile 58-45 (configurable en `Server.ini`)

### Tipos de zona (inferidos del código)
- `CIUDAD` — zona segura
- `CAMPO` — zona PvP
- `DUNGEON` — mazmorra
- `BOSQUE` — bosque
- `NIEVE` — zona nevada
- `DESIERTO` — zona desértica

---

## Modelo de datos del servidor

### Personaje (UserList)
Cada usuario conectado ocupa un slot en el array `UserList`. Campos principales:
- Raza, Género, Clase
- Stats: HP, Mana, Stamina, Hambre, Sed
- Atributos: Fuerza, Agilidad, Inteligencia, Carisma, Constitución (5 atributos)
- Skills: 21 habilidades (Suerte, Magia, Robar, Tácticas, Armas, Meditar, Apuñalar, Ocultarse, Supervivencia, Talar, Comerciar, Defensa, Pesca, Minería, Carpintería, Herrería, Liderazgo, Domar, Proyectiles, Wresterling, Navegación)
- Inventario: 20 slots + slots de equipo (arma, armadura, escudo, casco, munición, herramienta, barco, montura, anillos, cama)
- Posición: mapa, X, Y
- Clan/Guild, Facción (Imperio/Caos)

### Razas (verificadas en código)
- Humano, Orco, Enano, Hobbit, Uruk, Medio Elfo, Elfo Oscuro (+ otras no verificadas exhaustivamente)
- `NUMRAZAS = 8`

### Clases
- `NUMCLASES = 10` (no se enumeran explícitamente en los archivos analizados — se infiere de las constantes)

### NPCs
- Máximo: 10.000 NPCs (`MAXNPCS = 10000`)
- Máximo chars: 10.000 (`MAXCHARS = 10000`)
- Tipos de NPC: 23 tipos definidos (Común, Revivir, Guardias, Entrenador, Banquero, Jugador, Adivino, Bilbo, Gandalf, Cubilete, Barquero, Chismoso, Trivial, Senda, Pieles, Conquista, Quest, AmigoQuest, Pedir, Pecado, etc.)

### Objetos
- Máximo en inventario: 10.000 objetos distintos (`MAX_INVENTORY_OBJS = 10000`)
- 40+ tipos de objeto: armas, armaduras, pociones, árboles, oro, puertas, contenedores, carteles, llaves, foros, bebidas, leña, fogatas, herramientas, yacimientos, pergaminos, teleport, yunques, fraguas, minerales, instrumentos, barcos, flechas, botellas, manchas, cuernos, anillos, camas, monturas, fuentes, etc.

### Hechizos
- `MAXUSERHECHIZOS = 35` hechizos por usuario
- 8+ efectos de hechizo: subir HP, mana, stamina, atributos; invisibilidad, parálisis, teleporte, curar veneno, envenar, maldición, bendición, estupidez, ceguera, revivir, metamorfosis, invocar, materializar

---

## Subsistemas del servidor

| Módulo | Función |
|---|---|
| `TCP.bas` | Protocolo de red, recepción y despacho de comandos (~561 KB) |
| `GameLogic.bas` | Game loop, timers, lógica general del mundo |
| `SistemaCombate.bas` | Sistema de combate PvP/PvE (~73 KB) |
| `AI_NPC.bas` | Inteligencia artificial de NPCs (~21 KB) |
| `FileIO.bas` | Carga de todos los archivos `.dat` al inicio (~117 KB) |
| `Modulo_UsUaRiOs.bas` | Gestión de sesiones de usuario (~72 KB) |
| `InvUsuario.bas` | Gestión de inventario (~113 KB) |
| `Trabajo.bas` | Oficios: talar, minar, pescar, herrería, carpintería (~57 KB) |
| `modHechizos.bas` | Sistema de hechizos (~96 KB) |
| `ModQuest.bas` / `ModQuest2.bas` | Sistema de quests (~35 KB + ~24 KB) |
| `ModClanes.bas` | Sistema de clanes/guilds (~30 KB) |
| `ModFacciones.bas` | Sistema de facciones (Imperio/Caos) (~14 KB) |
| `Comercio.bas` | Comercio con NPCs (~15 KB) |
| `History.bas` | Sistema de historial/log de acciones (~19 KB) |
| `PathFinding.bas` | Pathfinding de NPCs (~10 KB) |
| `Admin.bas` | Comandos de administración GM (~8 KB) |
| `modBanco.bas` / `modBaul.bas` | Banco y baúl de objetos |
| `ModMetamorfosis.bas` | Sistema de metamorfosis de personajes |
| `modparty.bas` | Sistema de grupos/party |

---

## Jerarquía de administradores

El servidor define tres niveles de privilegio (configurados en `Server.ini`):

1. **Dioses** — acceso completo a todos los comandos
2. **SemiDioses** — subconjunto de comandos (teleport, ban, echar, mensajes broadcast)
3. **Consejeros** — comandos básicos (hora, donde, info, inventario, revivir)

Un usuario de mayor jerarquía no puede sancionar a otro de igual o mayor jerarquía.

---

*Ao-Argonath — Documentación técnica generada para Comunidad-Winter.*
