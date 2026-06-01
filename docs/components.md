# Componentes del Proyecto — Ao-Argonath

> *Esta documentación fue generada por y para **Comunidad-Winter** con el objetivo de preservar recursos de Argentum Online.*

---

## 1. Servidor (`Server/`)

El servidor es una aplicación de consola en Visual Basic 6 que procesa toda la simulación del mundo en un único hilo.

### Código Fuente (`Server/Codigo/`)
Contiene aproximadamente 72 archivos entre módulos de código (`.bas`), formularios (`.frm`) y módulos de clase (`.cls`). Los archivos clave son:
- **`General.bas`**: Módulo de inicialización. Contiene el punto de entrada `Sub Main` del servidor, inicia los sockets, carga todos los archivos `.dat` y `.map` e inicializa el timer del loop principal.
- **`TCP.bas`**: Manejador central del protocolo de comunicación. Define buffers de lectura/escritura por socket, decodifica los comandos entrantes y despacha respuestas.
- **`GameLogic.bas`**: Contiene la lógica del bucle principal del juego (game loop), actualización del estado del mundo, regeneración de HP/Mana de personajes y ciclos día/noche.
- **`SistemaCombate.bas`**: Define la fórmula de combate (puntos de daño, evasión, probabilidad de impacto físico/mágico) tanto entre jugadores (PvP) como contra criaturas (PvE).
- **`AI_NPC.bas`**: Controla el comportamiento de las criaturas. Implementa hostilidad, patrullas, ataques e invocaciones a otros NPCs.
- **`FileIO.bas`**: Encargado de leer archivos `.dat` de configuración de juego y estructurar los arreglos internos en memoria.

### Recursos y Datos (`Server/Dat/`)
Contiene la base de datos de juego en formato `.ini` / `.dat`:
- `NPCs.dat`: Definiciones de criaturas (estadísticas, drop, gráficos, sonido).
- `OBJ.dat`: Definiciones de objetos (armas, armaduras, pociones, llaves, oro).
- `Hechizos.dat`: Lista de hechizos mágicos, requerimientos de maná, nivel y efectos.
- `Razas.dat` / `Clases.dat`: Modificadores de atributos y skills de cada combinación.
- `Server.ini`: Configuración principal de red, puertos, límite de usuarios, dioses y hashes MD5 de clientes válidos.
- `Motd.ini`: Mensaje del día mostrado a los usuarios en el login.

### Mapas (`Server/Maps/`)
El mundo se compone de 316 mapas. El servidor lee tres archivos por mapa:
- `MapaX.map`: Datos de tiles y capas.
- `MapaX.inf`: Bloqueos, triggers y ubicaciones iniciales de items.
- `MapaX.dat`: Metadatos del mapa (nombre, música, zona segura/insegura).

---

## 2. Cliente (`Argonath Cliente/`)

El cliente es una aplicación de escritorio basada en DirectX 7 que renderiza el mundo 2D en perspectiva caballera/métrica y procesa las interacciones físicas del jugador.

### Código Fuente (`Argonath Cliente/CODIGO/`)
Contiene aproximadamente 147 archivos fuente. Los archivos fundamentales son:
- **`General.bas`**: Inicializa DirectX, configura la pantalla e inicia el flujo hacia el formulario de login/creación de personajes.
- **`TileEngine.bas`**: Motor de renderizado en 2D. Dibuja las capas del terreno, los sprites de los personajes, efectos visuales de hechizos y textos flotantes.
- **`TCP.bas`**: Módulo espejo del servidor para codificar los comandos del jugador (moverse, atacar, lanzar hechizos) y decodificar el estado recibido.
- **`form/`**: Colección de pantallas de la interfaz gráfica en VB6 (pantallas de login, interfaz principal de juego, baúl, comercio, creación de personaje, etc.).

### Recursos Locales
- **`Graficos/`**: Miles de imágenes BMP numeradas que contienen tiles de terreno, animaciones de personajes, ítems e interfaces.
- **`Init/`**: Contiene configuraciones locales del cliente e índices estructurales como `Graficos.ind` y `Hechizos.ind`.
- **`Midi/` y `Wav/`**: Bandas sonoras e instrumentación en formato `.mid` y sonidos ambientales en `.wav`.

---

## 3. World Editor (`World Editor Argonath - Mod.2020/`)

Herramienta autónoma utilizada para diseñar el mapeado del juego.

- **Código Fuente (`Codigo/`)**: ~43 archivos fuente VB6.
- **`WorldEditor.ini`**: Configuración de rutas de gráficos y mapas.
- **Características**: Permite colocar bloqueos de movimiento, triggers de teletransporte, spawns de NPCs y configurar capas visuales (terreno, objetos, follaje, techos).

---

## 4. Utilidades (`Utilidades/`)

Herramientas auxiliares para la gestión y soporte del servidor:
- **`vbrun60sp5.exe`**: Instalador del runtime oficial de Visual Basic 6.
- **`VisualStudio6.0.exe`**: Software para configurar el entorno de programación local e IDE de VB6.
- **`Revisador de Personajes.exe`**: Herramienta administrativa para auditar los charfiles en `Server/Charfile/`.
- **`pakscape011.rar`**: Utilidad para gestionar y comprimir recursos multimedia.
