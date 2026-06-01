# Guía de Compilación y Ejecución — Ao-Argonath

> *Esta documentación fue generada por y para **Comunidad-Winter** con el objetivo de preservar recursos de Argentum Online.*

---

## Requisitos de Entorno

Debido a que el proyecto está desarrollado en **Visual Basic 6 (1998)** y hace uso de **DirectX 7**, el entorno ideal es:
- **Sistema Operativo:** Windows XP, Windows 7, o Windows 10/11 ejecutándose en modo de compatibilidad de 32 bits.
- **IDE:** Visual Studio 6.0 (instalador disponible en el repositorio en `Utilidades/VisualStudio6.0.exe`).
- **Runtime:** Runtimes de Visual Basic 6 Service Pack 5 o 6 (`vbrun60sp5.exe` en `Utilidades/`).

---

## Registro de Librerías y Componentes (OCX/DLL)

Antes de compilar o ejecutar el servidor o el cliente, es crucial tener registradas las dependencias ActiveX de 32 bits en Windows. 

1. Abre una consola de comandos (cmd) como **Administrador**.
2. Registra las siguientes librerías que se encuentran en el sistema o dentro de las carpetas correspondientes usando `regsvr32`:

```bash
# Registrar DLL de DirectX 7 en el directorio del cliente
regsvr32 "g:\Repositorio Argentum\Ao-Argonath\Argonath Cliente\DX7VB.DLL"

# Registrar componentes de red comunes de VB6
regsvr32 MSWINSCK.OCX
regsvr32 CSWSK32.OCX
```

---

## 1. Servidor (`Server/`)

### Compilación desde el IDE
1. Asegúrate de instalar Visual Basic 6.
2. Haz doble clic en el archivo de proyecto `Server/SERVER.VBP`.
3. En el menú superior de VB6, selecciona **File** → **Make aserver.exe...**
4. Define la ruta de salida en la misma carpeta `Server/` y presiona **OK**.

### Configuración previa
Edita el archivo `Server/Server.ini` para definir los parámetros del servidor local:
```ini
[INIT]
Puerto=7666
MaxUsers=50
StartMap=1
StartGridX=58
StartGridY=45
```

### Ejecución
- Simplemente ejecuta `Server/aserver.exe` (o pulsa `F5` / **Start** dentro del IDE de VB6 para depuración).
- El servidor abrirá una interfaz gráfica minimalista que reporta el estado de los puertos y los usuarios online.

---

## 2. Cliente (`Argonath Cliente/`)

### Compilación desde el IDE
1. Abre el archivo de proyecto `Argonath Cliente/Client.vbp` con el IDE de VB6.
2. En el menú superior, selecciona **File** → **Make Argonath.exe...**
3. Elige la carpeta `Argonath Cliente/` como destino de compilación.

### Configuración de Conexión
Para conectarte a tu servidor local en modo de prueba:
1. Edita el archivo `Argonath Cliente/Init/Inicio.con`.
2. Modifica la IP para apuntar a `127.0.0.1` y el puerto a `7666`:
```ini
[CONEXION]
IP=127.0.0.1
Puerto=7666
```

### Ejecución
- Asegúrate de tener los runtimes de VB6 instalados.
- Ejecuta `Argonath Cliente/Argonath.exe` o corre el proyecto directamente desde el IDE con `F5`.

---

## 3. World Editor (`World Editor Argonath - Mod.2020/`)

### Compilación
1. Abre `World Editor Argonath - Mod.2020/WorldEditor.vbp` en el IDE de VB6.
2. Selecciona **File** → **Make WorldEditor.exe...**

### Configuración
1. Revisa `WorldEditor.ini` para asegurar que las rutas a los archivos `.dat` y gráficos del cliente estén configuradas correctamente.
2. Ejecuta `WorldEditor.exe` para diseñar o modificar los mapas.
