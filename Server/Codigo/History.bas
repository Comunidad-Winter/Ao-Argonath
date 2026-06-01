Attribute VB_Name = "History"
Option Explicit

'Alejoooooo yo quiero un sangucheeee

'9-5-2003 - v41
'1)Arreglado un bug en el q se podia construir objetos que
'no aparecian en la lista de herreria.

'17-4-2003 - v40
'1) agregados los comandos /BANIP y /UNBANIP. Sirven para
'banear por Ip a alguien ;)
'  Sintaxis c/ ejemplos:
'    /BANIP 1.1.1.1
'    /BANIP juanito
'    /UNBANIP 1.1.1.1

'9-4-2003 - v38
'1) Ahora el manejo de sockets se realiza x medio de la
'api de Winsock. Funca muy lindo :) pero CUIDADO CON
'INICIAR DESDE MODO DEBUG, DESDE EL ENTORNO DE VB, YA
'QUE CUANDO SE PONE 'CERRAR SERVIDOR' SE CIERRA VB6 TAMBIEN.
'OSEA, TRATEN DE NO HACER CAMBIOS EN EL CODIGO DESDE TIEMPO
'DE EJECUCION. SI QUIEREN HACERLOS, PONGAN 'STOP' ('DETENER')
'EN EL ENTORNO, GUARDEN, CIERREN Y ABRAN VB (PORQUE LOS
'SOCKETS NO SE CIERRAN Y X LO TANTO NO PUEDE ESCUCHAR EN EL
'PUERTO).
'2)Segun pablo el problema del SocketWrench es que el control
'no funciona bien y para cerrar hay que destruirlo y volverlo
'a crear (unload y load).
'3)Si quieren usar el control viejo en vez de la api (fijense
'que todavia esta en el form), vayan a Proyecto, Propiedades
'Gererar, Argumentos de compilacion y pongan UsarAPI en = 0
'NO LO HE PROBADO PERO DEBERIA ANDAR... :p

'3-4-2003 - v37
'1) La verdad no se que pasa. Necesitan mas pruebas pero
'corremos riesgo de desbalanceo (extremista...)
'2) Acabo de resetear la funcion CLoseSocket a como esta
'en la version 22 (la ultima estable).
'3) cri cri

'1-4-203 - v36
'-------
'1) Estuve revisando el problema de los cuelgues. Al parecer
'es por un blucle infinito de ententos socket2_read. Ni idea
'que lo ocasiona.
'2) Eliminé el doevents de gametimer
'3) Ahora los socket además se cierran con .Disconnect.
'Espero que solucione el problema del bucle...
'4) Agregué un sistema para detectar los bucles esos con un
'contador. Cuando lo detecta se graba en el log de errores,
'cierra y limpia el socket y el slot

'History Log by CDT

'31-3-2003 - ver .35
'---------
'1) Reparé conteo de users (mal funcionamiento debido a la
'restauracion de CloseSocket [olvide NumUsers = NumUsers -1]
'2) Agrege aDos.RestarConeccion en PasarSegundo

'31-3-2003 - ver .34
'---------
'1) Saqué el Unload frmmain.socket2, creo que esta trayendo
'problemas...verifiqué y la forma de reutilizacion de socks
'es por UserList().flags.connid
'2) La funcion Cerrar_Usuario quedo solo para /salir y des_
'coneccion estando loggeado..devolví al estado original la
'func CloseSocket (bueh..un poko modifikada ta)

'30-3-2003 (estamos laburadores hoy eh) - ver .33
'---------
'1) Puse el autosalvado de pjes cada 30 minutos
'2) Cuando se gravaban pjes se cambiaba la cara si estabas
'muerto...solved it
'3) Los gms quedaban invisibles permanentemente con el /invisible
'4) Aplicados los 10 segundos en todos los casos..no solo si
'estas paralizado
'5) Identificador de /gmsg "nombre del gm> mensaje"

'Logaritmo de hitoria por Alejo (ya q todos dicen alguna boludex...)

'30-3-2003 - ver .32
'---------
'*Version 32 :)
'1) Agregados los comandos:
'   /CT mapa x y        Permite crear un teleport con
'                       con destino a mapa, x, y,
'                       posicionado un tile mas arriba
'                       que el dios.
'   /DT                 Destruir teleport de el ultimo
'                       click.

'History Log by CDT

'30-3-2003 (mismo dia, distinta hora :P)
'---------
'1) Errhand para el timer auditoria y que sea lo que dios quiera
'con respecto a este parche que ya cansa!, igualmente no creo
'que provoque un mal funcionamiento....tira que no existe el
'elemento en el array grgr i hate u
'2) Parche para mantener la invisibilidad al pasar de mapa

'30-3-2003
'---------
'1) Aplique un codigo para que cierre luego de 10 segundos el
'juego si estas paralizado..parece que hay problemas..no todo
'funciona bien..experimenté una caida, creo que el FINOK hacia
'que al desconectarse el cliente se llame de nuevo a closesocket
'espero que sea eso..habra que seguir experimentando :S estuve
'viendo el codigo y no encontre nada mal..no se :(
'2) Agrege el comando /GMSG para mensajeria entre gms (ToAdmin)
'3) Comando /REM para comentarios en los logs
'4) Agrege un boton que guarde todos los chars...ya que los
'cierres de server son aprovechados para clonar items
'5) Agrege la funcion que guarda los chars en un timer..lo mismo
'pero para prevenir caidas
'6) Estuve arreglando un poco los forms..habia algunos feitos ;)

'26-3-2003
'---------
'1) Apliqué el color Verde para los GMs (lease..lookattile)
'2) Los gms no muestran FXs cuando se mueven estando invisibles
'3) Me comí un pancho en la plaza deboto..que ricos son esos panchos! (??)

'History Log by Morgolock

'13-2-2003
'---------
'1) Modifiqué todas las llamadas a las funciones Mid, Left y
'Right por Mid$, Left$ y Right$ para que devuelvan strings
'en vez de variants. Se deberia ganar considerable velocidad.
'2) Quite el comando /GRABAR ya que generaba problemas con
'las mascotas y no era demasiado útil ya que los usuarios
'consiguen el mismo efecto saliendo y volviendo a entrar
'en el juego.
'3) Agregué el MOTD, el servidor levanta el mensaje del archivo
'motd.ini del directorio dat del servidor, les envia el motd
'a los usuarios cuando entran al juego.

'12-2-2003
'---------
'1) Limité a tres la máxima cantidad de mascotas
'2) A los newbies se les caen los objetos no newbies

'NOVEDADES PARA LA 1.1 DE ARGONATH
'---------------------------------
'1) Espada Dardo. Implementada by Leandro
'2) Espada Nazgul. Fixeada by Leandro
'3) CuernoClan. Implementado by Leandro
'4) Clanes. Habilitados nuevamente *Comandos: /ONLINECLAN, /CMSG y /SALIRCLAN
'5) Los miembros de los clanes no se atacan entre ellos.
'6) Comando /HAZAÑA para ver los puntos de hazaña del pj
'7) Comando /OTORGAR para que los gms puedan dar puntos de hazaña.
'8) Comando /GS para llamar a un GM invisible y /MSG para enviar mensajes a los users _
' con el nombre del GM.
'9) Comandos * y [ para rolear
'10) Bodas. Implementadas y no se matan entre esposos
'11) Armadas de Rohan y Harad, pueden atacar en sus ciudades a los enemigos.
'12) NPC Chismoso, te cuenta tonterías de otros users conectados :D
'13) Simplificado el handledata con varias funciones para dar más capacidad _
' al juego en un futuro.
'14) La hora del server se indica en el frmMain y será común para todos los pjs.
'15) Dia, mes y año del servidor almacenado en server.ini. Sistema de calendario
'16) NPC Tom Bombadil que pregunta cosas sobre la tierra media (Trivial)
'17) No se puede entrar al mapa de Sauron si no tienes la luz de Earendil.
'18) Existen los objetos Anillos con poderes especiales.
'19) A las 20:00 se hace de noche. Variable DeNoche para indicar que mmm... es de noche xD
'20) A las 8:00 se hace de día (Horario de verano xD pero es q así es equitativo)
'21) Comando /FECHA para ver que fecha es del calendario élfico
'22) Recolocación de hechizos en el cliente. Doble click en el q queremos cambiar y click _
 en la nueva posición.
'23) Los clérigos podrán usar la vara de mago ;)
'24) Los ladrones de noche mejoran sus modificadores de ataque y evasión
'25) El tiempo inactivo no afecta a los gms
'26) No están permitidos nombres compuestos ni de mas de diez caracteres
'27) NPC que cambia pieles por vestidos
'28) Comando /GUARDAR para guardar el pj
'29) NPC que cambia madera por barcos

'REVISION DE LA 1.1
'* -Cambiar ortografía a
'    - "X echo a Y" por "X echó a Y momentáneamente"
'    - "X banned Y" por "X prohibió la entrada a Y. Por algo será..."
'    - lo del record, que no sé qué era. Me lo dices y lo cambiamos :P
'
'* -Que cuando escribes /GUARDAR te salga un mensaje de "Cambios del personaje guardados ;)"
'* -Que no salga "no podes atacar a un GM", que no salga NADA.
'* -Que el comando de banear sea más fácil. dejar la razón pero que salga arriba... (más fácil es quitarla :P)
'* -QUE A LOS VALAR NO LES BAJE EL HAMBRE, NI LA SED, NI EL SUEÑO...
'* -Comenzas a meditar --> Comienzas a meditar.
'* -Tom Bombadil --> no te suma los puntos de hazaña cuando tienes 10 ptos de sabiduría. (En el foro decían esto: "el error es q cuando tienes 10 ptos, d sabiduria, y vas a asertar 1 + para tner 1 punto d hazaña, t exa del juego y t borran los d sabiduria obtenidos")
'* -Cambiar "X transportado" por "X te ha transportado".

'PARCHE 1.1.2
'En el mapa 106 no se cuentan los usuarios matados.
'Para que no puedas susurrarle a un gm ;)
'/BUG incluye nombre, posicion, hora y fecha.
'Guarda en el log de gms cuando salen.

'PARCHE 1.1.2b
'Modificación del sistema de vida por nivel.
'Los ladrones roban mejor de noche
'Guantes para ladrones que evitan que salga que ha intentado robarte
'Los ladrones tienen mejor vida y mas golpe
'Los ladrones roban barcos y todas las monturas
'Los asesinos apuñalan mejor de noche
'Bug de vendas arreglado
'Paralisis, ceguera y estupidez se van al morir
'comando para GMs --> /PAGM para enviar mensajes a los demás gms
'Cuando un GM sale con paralisis, ceguera o estupidez no muere

'VERSION 1.2 <megapowa>
'1.-Hechizos por area
'2.-Los caballos se usan, dan defensa, ataque y más peso de carga
'3.-En el /ACC se puede incluir la cantidad de npcs sacados
'4.-Sistema de referendums online. /SI o /NO para votar
'5.-Hechizos por área
'6.-Sistema de referéndums (/SI o /NO; /BVOTOS; /VER VOTOS); estadísticas
'7.-Las monturas dan un plus al ataque, defensa y permitirán llevar 20 kilos más de peso.
'8.-/duelo
'9.-No suben los puntos de criminal en el mapa 106
'10.-Objeto que al usarlo da puntos de hazaña.
'11.-(/MEJORES) Comando para ver al personaje con mejor nivel y al pj con más hazaña
'12.-Programar el mapa del laberinto. Si mueres te vas a otro mapa. FALTA PONER MAPA
'13.-Al subir el rango de la armada te dan 50 puntos de hazaña
'14.-Nuevas clases: Marinero, Bardo, montaraz y druida.
'15.-Nuevas razas: Medio Elfo, Elfo Oscuro.
'16.-Música MP3 por fin!!! :D
'17.-Quests automáticas
'18.-Npc cazarrecompensas /CAZAR PJ ORO – Para cazarlo doble click en el chismoso.
'19.-Sale la vida de los npcs cuando les pulsas sobre ellos.
'20.-Conquistas (ciudades) /CONQUISTAS para ver como esta el mundo. FALTA PONER LOS NPCS EN MAPA
'21.-Nieva en los mapas de nieve
'22.-Sistema del comercio seguro arreglado entre usuarios.
'23.-Cuando golpeas sale sobre la cabeza de tu rival el daño.
'24.-Comando /CARGARQUEST para GMs, así estarán las nuevas quest cargadas en memoria.
'25.-Botas para asesino que no se oyen al caminar.
'26.-Daga escudo, una daga que se usa como escudo y además suma un plus del 33% de daño al ataque.
'27.-Onda magnética arreglada.
'28.-Arreglado bug de salir cuando dabas golpes muy fuertes.
'29.-Arreglado sistema de lucha sin armas.

'VERSION 1.2.4
'NPCs que dan objetos aleatorios, nunca dan el mismo tipo de obj
'       Especial=1 si da objetos aleatorios en los NPCs
'       NPC_Tipo=1,2,3,4 en el objeto si es más o menos especial
'Objetos por nivel y armas por nivel.
'Cuernos para las armadas.
'Báculo de Gandalf.
'Dos obj nuevos en Bilbo: Vara de Gandalf por 10 de saruman y capa elfica por 5 espadas de fuego.
'50 ciudadanos muertos para las armadas del caos.
'No atacar en las ciudades a los pjs de nivel 15 o menos.
'Los que no pertenezcan a una armada no podrán atacar al NPC de conquistas.
'Revisado el daño que se hace con los puños.
'NPCs con resistencia mágica, el sistema es igual que el de los usuarios.
'Cambios en el cliente, botones de acceso directo.
'/PARTY
'Capturas de pantalla desde el AO
'Baules en las casas
'Nuevos objetos: fuentes que llenan botellas
'Se duerme con doble click y más cerca del objeto.
'Los NPCs no siguen y no atacan a los GMs


'Años mas tarde...(2014 para ser exactos, y 2019 Tambien)
'
'
'-Mientras eres newbie te da 3000 de oro por nivel subido hasta nivel 9, también 5 de hazaña por nivel.
'-Si andas mientras el conteo del /Salir se cancela. Evitamos escapes traicioneros..
'-Se ha añadido un limpiado de mundo con el comando /limpiar te excluye las ciudades
' y se hace automático cada 4 horas, si alguien lo hace manual el conteo empieza de 0 otra vez;
' el comando /limpiarentero te limpia con ciudades incluidas; ninguno de los dos borra los objetos
' con /bloq.
'-En los mapas 106 y 228 se puede atacar sin quitar el seguro, no te haces criminal al atacar
' ni al matar a otro usuario.
'-Arreglado el bug que despues de un duelo no te dejaba volver a retar ni que te retaran.
'-Arreglado el bug del comercio que hacia que se pudieran duplicar objetos.
'-La sanadora te resucita y te cura al acercarte sin tener que darle.
'-Creado un nuevo Intervalo llamado "IntervaloDormido" Para poder cambiar la duracion del paralizar
' sin generar errores al dormir.
'-Se puede acceder a la boveda y comerciar con los npcs con doble click.
'-Si te quedas encerrado entre npcs al morir escribes /moverse y te mueve a la posicion valida
' mas próxima.
'-Añadido npc Hostil "Gran Manwe Oscuro" en la cueva de los gms Oscuros, si lo matan deja caer
' la "Llave de los Dioses" que es necesaria para entrar en la segunda parte de la cueva de
' debajo de Hobbiton, la de los golems de piedra, dentro de esta cueva, se encuentra "Melkor"
' que tiene 2.000.000 de vida, muchisima evasion y resistencia a hechizos, si lo matan deja caer
' una gema "Gema de Aule" y un libro "Libro de maestro de armas". Estos objetos se pueden cambiar por armas en el NPC Bilbo.
'-Añadidos los libros de Sabiduria, ahora algunos de los npcs-hostiles al matarlos sueltan libros
' para ayudarte a subir las sendas, depende del npc puede soltar mas o menos, llegando al punto en que
' algunos sueltan hazaña directamente, habra que ir viendo si esta bien balanceado. Ahora las formas
' de conseguir hazaña son: Quest de Gms, Subiendo rangos de Armada, Tom bombadil y con libros.
'-Añadido en el npc Bilbo, te cambia el libro de maestro de armas por una daga o por un arco.
'-La espada de hielo y la espada de fuego no te las tiran los npcs como antes directamente, hay que reunir
' 3 objetos, gema de hielo/fuego que la tiraran al azar el balrog y el sauron cada cual la suya,
' acero de los dioses, que lo tiraran siempre estos mismos, y libro de forjado que lo tiran el jinete
' oscuro y boca de sauron. Con los 3 objetos en bilbo te daria el arma correspondiente.
' También si reunes un puño de nazgul, un Platino sagrado que lo tira el Rey brujo con probabilidad como los anteriores
' y el libro de forjado, Bilbo te lo puede cambiar por un puño de platino, que es como una espada de fuego pero para otras clases.
'-Si le llevas a Bilbo la espada de hielo y la gema de aule, te mejora la Espada, pega mas, y es para nivel 50.
'-Si le llevas a Bilbo el báculo de gandalf y la gema de aule, te devuelve el báculo de Ilúvatar, que es
' lo mismo pero que no se cae.
'-Quitado el cartel de la casa 11 de Osgiliath y su correspondiente llave.
'-Al nivel 15 se llega muy fácil; en la 1º senda de cualquier clase
' dan cosas esenciales, atributos por ejemplo, por el momento, se probará a poner que en vez de 150 de hazaña
' para criminales y 100 para ciudadanos, 50 para los 2, es algo fácil, pero que si no se empeña uno
' en hacerlo también es fácil pasarse de nivel 15 sin subirla... pero por lo menos, no se tiene que quedar
' uno sin jugar para conectarse justo para hacer quest y misiones de Gm y conseguir los 100/150, y aun así no
' al nivel 15 con los 50 de hazaña, pero algo mas fácil si.
'- Arreglado el que se pueda atacar a las mascotas con hechizos sin quitar el seguro.
'- Arreglado el Bug de la Capa elfica del ladrón, que la podían usar las demás clases y se caía siempre.
'- Añadido un objeto teleport con el que naces, no se cae, y se puede usar solo cuando estas muerto, si te quedas
'  atascado en algún mapa que no puedes salir de ninguna otra forma, lo usas y te manda a los puertos grises.
'- Las barcas, Galeras y Galeones ya no se compran, hay que reunir leña matando Ents y se cambian en el Npc que
'  corresponde, para una barca 1000 de leña, para una Galera 5000+ Martillo sagrado para un Galeon 10000+ Martillo sagrado.
'- Añadido NPC Hostil llamado "Bárbol" que si lo matas tiene probabilidad de tirar el Martillo Sagrado para las barcas.
'- El /duelo no funciona en ciertos sitios como en la torre de Sauron, morada del rey brujo, y Melkor.
'- Añadidos objetos "prision" de tigre/lobo/oso la soltarán ciertos npcs y serán la forma de conseguir mascotas.
'- Cuando esta lloviendo no se puede dormir, porque generaba un bug.
'- Arreglado el hechizo "Aliento de los Valar", ya resucita y cura.
'- Añadido el comando /liberar para no tener que matar a la mascota si se quiere cambiar.
'- Solucionado el bug de que el NPC de quest no te decia en cual ibas si se olvidaba.
'- Mejoradas las recompensas de las quest, ya que no llamaban para nada a hacerlas excepto las últimas. Añadidas 30 más, en total 80.
'
'- Añadidos muchisimos mapas, toda la parte de abajo desde Númenor, hacia la derecha hasta Minas tirith, y de ahí hasta el mapa 226 se
'  puede ir navegando sin problema.
'- Añadidos nuevos mapas de islas, dungeons, y bosses, que aunque tengan los mismos gráficos que otros, son diferentes, para dar mas
'  vida al juego por otros muchos sitios de Argonath y niveles altos.
'- Añadido restricciones por nivel a mapas, se han restringido ciertos mapas por nivel.
'- Añadido Mapa Intermundia, usando la gema oscura, que suelta el NPC Khamul, te teletransporta a ese mapa, alli hay teleports a todas las
'   ciudades de Argonath.
'- Añadido NPC "Maiar" en los puertos grises, que es como Bilbo pero que te cambia otros objetos, por objetos que no se caen para nivel muy alto, niveles 54 y asi.
'
'
'
'
'Año 2023, sin tiempo pero siempre se saca algun rato para mirar cosillas
'
'- Arreglado un bug, que hizo que cerrara la anterior vez el server, se duplicaban los objetos del suelo al cogerlos, se añadían al inventario
' pero no desaparecían del suelo, asi indefinidamente, se bugueaba y se caía el servidor, tampoco se podía hacer limpieza de mapas.
'- Añadido Hechizo "Teleport a Intermundia" para nivel 45 y consume 2500 de mana, cuesta 4 millones, se pùede usar sobre uno mismo o sobre otro pj, no se puede
'  usar ni en la carcel, ni sobre Gms.
'- añadido comando /enjaular solo funciona con los tigres, desaparece el tigre como mascota y te aparece una prision de tigre en el iventario.
'- Arreglado que se pueda atacar a mascotas con ctrl sin quitar el seguro.
'- Añadido que el teleport a intermundia, ya sea por gema o por hechizo, solo se puede usar con 120 de sueño, para evitar que asi se pueda usar muchas veces
'  y haya un tiempo de enfriamiento entre cada vez que se use, asi como se ha alargado un poco el tiempo durante el que baja el sueño y te deje dormir
'  y te deje deormir de nuevo.
'- Añadido NPC "ERU" se encuentra en los puertos grises, te puede quitar muertes de ciudadano a cambio de una espada de fuego (-5 muertes) o una
'  Espada de hielo (-10 muertes).

