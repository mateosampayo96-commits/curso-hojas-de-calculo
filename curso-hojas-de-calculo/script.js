// Base de datos de clases para el TP de Hojas de Cálculo (Excel)
// Teorías expandidas profesionalmente para cumplir con el requisito de extensión del TP.
const clases = {
   1: {
      titulo: "Clase 1 - Introducción a las Hojas de Cálculo y Entorno de Excel",
      teoria: `
         <h2>1.1 ¿Qué es una Hoja de Cálculo? Definición y Orígenes</h2>
         <p>Una hoja de cálculo es una aplicación informática diseñada para introducir, organizar, calcular y analizar datos numéricos y alfanuméricos dispuestos en forma de tablas. A diferencia de un procesador de textos convencional, la hoja de cálculo es un motor de cálculo dinámico: si modificamos un dato de origen, todos los cálculos asociados se recalculan de forma automática e instantánea en milisegundos.</p>
         <p>Históricamente, las hojas de cálculo revolucionaron el mundo de las finanzas y la administración en la década de 1980 con programas pioneros como VisiCalc y Lotus 1-2-3, evolucionando hasta el estándar indiscutible de la industria actual: <strong>Microsoft Excel</strong>.</p>
         
         <h2>1.2 La Anatomía de la Interfaz de Excel</h2>
         <p>Para dominar Excel, es fundamental conocer con precisión quirúrgica cada elemento que compone su entorno gráfico:</p>
         <ul>
            <li><strong>Cinta de Opciones (Ribbon):</strong> Organizada en pestañas (Inicio, Insertar, Fórmulas, Datos, etc.), agrupa todos los comandos y herramientas del programa mediante íconos intuitivos.</li>
            <li><strong>Cuadro de Nombres:</strong> Ubicado a la izquierda de la barra de fórmulas. Muestra la dirección de la celda activa (por ejemplo, <code>B4</code>) o permite asignarle un nombre personalizado a un rango.</li>
            <li><strong>Barra de Fórmulas:</strong> El elemento más importante. Muestra el contenido real de la celda seleccionada. Si la celda muestra un resultado final (ej: "100"), la barra nos revelará si es un número fijo o la fórmula detrás de él (ej: <code>=A1+A2</code>).</li>
            <li><strong>Cuadrícula de Celdas:</strong> El área de trabajo principal. Se compone de la intersección de filas y columnas.</li>
         </ul>

         <h2>1.3 Filas, Columnas y el Sistema de Coordenadas</h2>
         <p>La estructura fundamental de una hoja de cálculo se rige por un plano bidimensional de coordenadas:</p>
         <ul>
            <li><strong>Columnas:</strong> Se disponen de manera vertical y están identificadas por letras (desde la <code>A</code> hasta la <code>XFD</code>, sumando un total de 16,384 columnas).</li>
            <li><strong>Filas:</strong> Se disponen de manera horizontal y están identificadas por números (desde la <code>1</code> hasta la <code>1,048,576</code> filas).</li>
            <li><strong>Celda:</strong> Es la unidad mínima de información. Es la intersección exacta entre una columna y una fila. Su nombre técnico o coordenada se compone de su letra de columna seguida de su número de fila (ejemplo: la celda <code>C5</code>).</li>
         </ul>

         <h2>1.4 Tipos de Datos Fundamentales</h2>
         <p>Excel clasifica la información que escribimos en tres grandes familias para saber cómo procesarla:</p>
         <ol>
            <li><strong>Valores de Texto (Alfanuméricos):</strong> Cualquier combinación de letras y números. Se alinean por defecto a la <strong>izquierda</strong> de la celda. No se pueden utilizar para cálculos matemáticos directos.</li>
            <li><strong>Valores Numéricos:</strong> Números enteros, decimales, porcentajes o fechas. Se alinean por defecto a la <strong>derecha</strong> de la celda. Son la materia prima de las operaciones matemáticas.</li>
            <li><strong>Fórmulas y Funciones:</strong> Instrucciones de cálculo que siempre comienzan con el signo igual (<code>=</code>). Le ordenan a Excel realizar un proceso lógico o matemático de manera automática.</li>
         </ol>
      `,
      practica: `
         <h3>Consignas de Práctica - Ejercicio 1</h3>
         <p>Por favor, realiza las siguientes tareas en una hoja de Excel en blanco para familiarizarte con el entorno:</p>
         <ol>
            <li>Identificá la diferencia de alineación automática en Excel: Escribí tu nombre en la celda <code>A1</code> y el número <code>2026</code> en la celda <code>B1</code>. Indicá hacia qué lado se posiciona cada dato.</li>
            <li>Usa el <strong>Cuadro de Nombres</strong> para desplazarte directamente a la celda <code>Z100</code> sin usar el mouse ni las flechas de dirección.</li>
            <li>Escribí la fórmula matemática manual en la celda <code>C1</code> que sume de manera fija los números 150 y 350.</li>
         </ol>
      `,
      resoluciones: [
         "1. Tu nombre (texto) se alineará automáticamente a la izquierda de la celda A1, mientras que el número 2026 se alineará a la derecha en B1.",
         "2. Debes hacer clic en el Cuadro de Nombres (esquina superior izquierda, al lado de la barra de fórmulas), escribir 'Z100' y presionar Enter.",
         "3. La fórmula exacta a introducir en C1 es: =150+350  (Recordá escribir el signo igual '=' al principio)."
      ],
      video: "https://www.youtube.com/embed/8-I3L7i8bK4",
      tip: "¡El atajo estrella de navegación! Presioná las teclas 'Ctrl + Inicio' para regresar instantáneamente a la celda A1, sin importar qué tan abajo o lejos te encuentres en tu hoja de cálculo."
   },
 2: {
      titulo: "Clase 2 - Gestión Avanzada de Estructuras: Filas, Columnas y Series Correlativas",
      teoria: `
         <h2>2.1 Anatomía Estructural de una Hoja de Cálculo</h2>
         <p>Para dominar Excel desde cero, el primer paso fundamental es comprender que la interfaz no es simplemente una cuadrícula estática, sino una matriz dinámica compuesta por 16.384 columnas (identificadas verticalmente por letras desde la A hasta la XFD) y 1.048.576 filas (identificadas horizontalmente por números). La intersección exacta de una columna y una fila constituye una <strong>Celda Active</strong>, nombrada por su coordenada alfanumérica (por ejemplo, <code>C4</code>).</p>
         <p>En el flujo de trabajo real y en los exámenes de certificación de la UTN, es sumamente habitual enfrentarse a bases de datos crudas extraídas de sistemas de gestión que carecen de orden estructural. Modificar esta estructura mediante la inserción de filas y columnas es una operación crítica. Al insertar una fila, Excel desplaza toda la información preexistente una posición hacia abajo; al insertar una columna, desplaza los datos hacia la derecha. Este mecanismo garantiza que ninguna fórmula o dato quede sobrescrito o destruído durante el proceso de reorganización.</p>
         
         <h2>2.2 El Motor de Series y Autorelleno Lógico</h2>
         <p>Una de las mayores ventajas operativas de Excel es su capacidad para automatizar secuencias de datos mediante el controlador de relleno. El programa incluye un algoritmo de detección de patrones. Si un usuario escribe un único número (por ejemplo, <code>1</code>) y arrastra la celda, Excel interpreta que se desea realizar un duplicado directo del dato. Sin embargo, para activar una <strong>Serie Correlativa</strong> (1, 2, 3, 4...), es obligatorio indicarle al programa una razón de cambio o incremento.</p>
         <p>Al proporcionar dos valores iniciales consecutivos (como <code>1</code> en la primera celda y <code>2</code> en la celda inmediatamente inferior), el motor analítico calcula la diferencia matemática entre ambos (en este caso, un incremento de +1) y proyecta dicha progresión aritmética a lo largo de todo el rango seleccionado al arrastrar el controlador de relleno (el pequeño nodo cuadrado ubicado en el vértice inferior derecho de la selección).</p>
         
         <h2>2.3 Guía de Resolución Técnica Paso a Paso</h2>
         <p>Para resolver el Ejercicio 2 del archivo oficial <code>Formatos- Manejo de filas y columnas.xlsx</code> (Hoja: <em>Datos del Personal</em>), debés ejecutar los siguientes comandos precisos:</p>
         <ol>
            <li><strong>Inserción de Fila de Encabezados:</strong> Dirigí el cursor hacia el margen izquierdo de la pantalla, posicionate sobre el número de fila <code>1</code> hasta que el puntero se transforme en una flecha negra horizontal. Hacé clic derecho y seleccioná <strong>Insertar</strong>. Verás una nueva fila vacía en la parte superior.</li>
            <li><strong>Carga de Metadatos:</strong> Seleccioná la celda <code>A1</code> y tipeá <em>Apellido</em>. Presioná la tecla Tabulador para avanzar a <code>B1</code> y tipeá <em>Nombre</em>. Repetí el proceso en <code>C1</code> para <em>Fecha Ingreso</em>, en <code>D1</code> para <em>Cargo</em> y en <code>E1</code> para <em>Sueldo</em>.</li>
            <li><strong>Creación de Campo Identificador Único (Legajo):</strong> Posicionate sobre la letra de la columna <code>A</code> en la parte superior. Hacé clic derecho y seleccioná <strong>Insertar</strong>. Observá cómo las columnas anteriores se desplazan hacia la derecha (Apellido pasa a ser la columna B, Nombre la C, etc.). En la nueva celda libre <code>A1</code>, escribí el título <strong>Legajo</strong>.</li>
            <li><strong>Ejecución de la Serie Numérica:</strong> Hacé clic en <code>A2</code> e introducí el número <code>1</code>. Presioná Enter para ir a <code>A3</code> e introducí el número <code>2</code>. Seleccioná el rango combinado <code>A2:A3</code> manteniendo presionado el clic izquierdo. Soltá el mouse, posicioná el puntero exactamente sobre el cuadrado verde de la esquina inferior derecha de la celda <code>A3</code> hasta que el cursor se convierta en una cruz negra fina (<code>+</code>). Hacé clic izquierdo y arrastrá verticalmente hacia abajo hasta la fila del último empleado de la lista.</li>
            <li><strong>Alineación Profesional de Campos:</strong> Seleccioná el bloque completo de nombres haciendo clic en la cabecera de la columna <code>C</code>. Desplázate a la pestaña <strong>Inicio</strong>, busco el grupo <strong>Alineación</strong> y hacé clic en el comando <strong>Alinear a la derecha</strong>. Posteriormente, seleccioná la columna <code>D</code> (Fechas de Ingreso) y, en el mismo grupo de herramientas, presioná el comando <strong>Centrar</strong>.</li>
         </ol>
      `,
      practica: `
         <h3>Consignas del Trabajo Práctico UTN - Ejercicio 2</h3>
         <p>Sobre el archivo base provisto por la cátedra, estructurá la nómina de empleados del colegio implementando los pasos de inserción y completitud de datos analizados, asegurando que cada registro cuente con su correspondiente número de legajo correlativo y que las alineaciones de texto respeten los estándares de presentación formal.</p>
      `,
      resoluciones: [
         "1. Insertar fila: Clic derecho en encabezado numérico 1 -> Insertar.",
         "2. Encabezados: Cargar texto en el rango A1:E1 antes de mover las columnas.",
         "3. Insertar columna: Clic derecho en encabezado alfabético A -> Insertar. Rotular A1 como 'Legajo'.",
         "4. Automatizar Legajos: Cargar 1 en A2, 2 en A3, seleccionar el bloque y arrastrar el nodo de relleno hasta el final del registro.",
         "5. Formato de Alineación: Columna C -> Aplicar Alineación Derecha. Columna D -> Aplicar Alineación Centrada."
      ],
      video: "https://www.youtube.com/embed/8-I3L7i8bK4",
      tip: "⚠️ <strong>Error Crítico de Examen:</strong> Si al usar el autorelleno seleccionás únicamente la celda con el número 1 y arrastrás, Excel activará por defecto la función de copia de celdas, repitiendo el número 1 en todo el listado. Para forzar la creación de una serie incremental sin necesidad de escribir el número 2, podés mantener presionada la tecla <strong>Ctrl</strong> mientras arrastrás el cuadrado verde con un solo número seleccionado."
   },

   3: {
      titulo: "Clase 3 - Diseño de Planillas, Jerarquía Visual y Configuración de Bordes",
      teoria: `
         <h2>3.1 Principios de Jerarquización de Datos y Estilos de Fuente</h2>
         <p>El diseño de una hoja de cálculo profesional responde a criterios normativos de legibilidad y auditoría rápida. Una planilla carente de formatos adecuados ralentiza la toma de decisiones. Para subsanar esto, modificamos las propiedades tipográficas presentes en el código de Excel. Modificar el tamaño, la familia de la fuente o aplicar variantes como la <strong>Negrita</strong> (que incrementa el grosor del trazo) o el <strong>Subrayado</strong> (que añade una línea inferior conductora) permite segmentar visualmente el documento.</p>
         <p>Los esquemas de color de relleno (colores de fondo de celda) deben aplicarse con moderación académica: los tonos intensos se reservan para encabezados o advertencias críticas, mientras que los tonos pasteles o neutros se emplean para filas de datos o zonas de control administrativo.</p>
         
         <h2>3.2 Fusión de Celdas y la Matriz de Bordes</h2>
         <p>La herramienta <strong>Combinar y Centrar</strong> cumple una función arquitectónica: unifica un conjunto contiguo de celdas seleccionadas en una única entidad espacial de coordenadas equivalentes a la celda superior izquierda del rango original. Es indispensable para la maquetación de títulos principales que deben coronar un reporte a lo ancho de múltiples columnas.</p>
         <p>Es vital comprender que la cuadrícula gris tenue visible en la pantalla de Excel es una guía de edición virtual y **no se mostrará en las impresiones físicas ni en exportaciones a PDF**. Para consolidar la estructura del reporte, se debe aplicar una capa de bordes. La norma técnica estipula el uso de bordes delgados para divisiones internas de registros, bordes de cuadro grueso para delimitar el contorno de tablas independientes, y bordes dobles inferiores exclusivamente para filas de sumatorias o cierres contables.</p>
         
         <h2>3.3 Guía de Resolución Técnica Paso a Paso</h2>
         <p>Para aplicar el diseño formal requerido sobre la pestaña <code>Datos del Personal</code>, realizá el siguiente procedimiento:</p>
         <ol>
            <li><strong>Inserción y Fusión del Título:</strong> Creá una nueva fila libre arriba de todo (clic derecho en fila 1 -> Insertar). Seleccioná con el mouse el rango horizontal que va desde la celda <code>A1</code> hasta la celda <code>F1</code>. En la pestaña <strong>Inicio</strong>, localizá el bloque central llamado <em>Alineación</em> y hacé clic en el botón con el ícono de dos flechas opuestas llamado <strong>Combinar y Centrar</strong>. Tipeá el título: <code>Nómina de Personal de la Institución</code>.</li>
            <li><strong>Estilo Tipográfico del Título:</strong> Con la celda fusionada seleccionada, dirigite al grupo <em>Fuente</em>. Desplegá el selector de familias de letras y elegí <strong>Arial</strong>. Ajustá el tamaño a <strong>16</strong> mediante el selector numérico. Presioná el botón con el ícono de la letra <strong>N</strong> (Negrita). Hacé clic en la flecha del ícono de color de fuente (letra A con barra de color abajo) y seleccioná el tono Azul Estándar. Para darle espacio al texto, hacé clic derecho en el número de fila 1, elegí <strong>Alto de fila</strong>, ingresá el valor numérico <code>21</code> y presioná Enter.</li>
            <li><strong>Formateo Técnico de Encabezados:</strong> Seleccioná el rango completo de títulos de columnas (<code>A2:F2</code>). En el grupo <em>Fuente</em>, cambiá la tipografía a <strong>Comic Sans MS</strong>, establecé el tamaño en <strong>12</strong>, y activá simultáneamente los comandos de <strong>Negrita (N)</strong> y <strong>Subrayado (S)</strong>. Modificá el color del texto a Rojo. Posteriormente, hacé clic en el ícono del balde de pintura (Color de relleno) y seleccioná un tono Verde Claro.</li>
            <li><strong>Construcción Simétrica de Bordes:</strong> Seleccioná la totalidad de la tabla (desde <code>A1</code> hasta la última fila de datos en la columna F). En el grupo <em>Fuente</em>, abrí el menú desplegable del botón <strong>Bordes</strong> (representado por un icono de cuatro ventanas pequeñas). Hacé clic en la opción <strong>Todos los bordes</strong> para trazar las líneas internas negras. Sin perder la selección de la tabla, volvé a desplegar el mismo menú de Bordes y seleccioná la opción <strong>Borde de cuadro grueso</strong> para sellar los contornos perimetrales.</li>
         </ol>
      `,
      practica: `
         <h3>Consignas del Trabajo Práctico UTN - Ejercicio 3</h3>
         <p>Implementá de forma estricta los formatos tipográficos, alturas de fila y reglas de combinación indicadas en la pestaña activa de tu libro de trabajo, garantizando la correcta visibilidad de los encabezados y la aplicación limpia de la cuadrícula de bordes perimetrales.</p>
      `,
      resoluciones: [
         "1. Título Combinado: Seleccionar rango A1:F1 -> Presionar 'Combinar y Centrar' -> Cargar texto institucional.",
         "2. Formato de Título: Asignar tipografía Arial 16, estilo Negrita, color Azul. Configurar alto de fila 1 en 21 puntos mediante menú contextual.",
         "3. Formato de Cabeceras: Rango A2:F2 -> Aplicar Comic Sans MS 12, Negrita, Subrayado, texto Rojo y relleno Verde Claro.",
         "4. Aplicación de Bordes Metódicos: Seleccionar rango global -> Menú de Bordes -> Ejecutar 'Todos los bordes'. Reingresar al menú -> Ejecutar 'Borde de cuadro grueso'."
      ],
      video: "https://www.youtube.com/embed/8-I3L7i8bK4",
      tip: "⚠️ <strong>Regla de Oro de Datos Numéricos:</strong> Al cargar valores monetarios (como sueldos), jamás ingreses manualmente caracteres como puntos de miles o el símbolo de moneda (ej: no tipees '$50.000'). Esto transforma el dato numérico en una cadena de texto alfanumérica pura, invalidando la celda para cualquier operación matemática futura. Digitá el número plano (<code>50000</code>) y aplicá el formato correspondiente desde el grupo <strong>Número -> Formato de contabilidad</strong>."
   },

   4: {
      titulo: "Clase 4 - Matrices de Doble Entrada y Estructuración Climática Multinivel",
      teoria: `
         <h2>4.1 Lógica Organizacional de Tablas Bidireccionales</h2>
         <p>Una tabla de doble entrada representa una estructura de datos avanzada donde la información se cruza de forma matricial. El eje vertical de las filas establece una dimensión cronológica u organizativa (ej: meses del año), mientras que el eje de las columnas define variables analíticas distribuidas en categorías geográficas o de sucursales.</p>
         <p>Para maquetar estas planillas sin generar redundancia informativa, se recurre a la **combinación multinivel**. Esto implica que una celda superior combinada unifica una categoría macro (como el nombre de una provincia o ciudad: "Buenos Aires"), abarcando el espacio horizontal exacto de las subcategorías técnicas alojadas en la fila inmediatamente inferior (como los registros térmicos de "Máximas" y "Mínimas"). Esto evita repetir el nombre de la ciudad en múltiples columnas sucesivas.</p>
         
         <h2>4.2 Dimensionamiento de Celdas y Sombreados de Control</h2>
         <p>El diseño técnico requiere configurar márgenes internos adecuados. Modificar la altura de las filas de títulos principales otorga un respiro visual que ayuda a separar las etiquetas del cuerpo de datos numéricos. Asimismo, la aplicación de sombreados neutros (como la escala de grises de intensidad media o baja) en las filas de cabecera y en la primera columna de control temporal es una norma de diseño que delimita con precisión el área de lectura frente al área de valores puros variables.</p>
         
         <h2>4.3 Guía de Resolución Técnica Paso a Paso</h2>
         <p>Para construir de manera simétrica la estructura climática del archivo <code>Temperaturas.xlsx</code>, ejecutá los siguientes pasos:</p>
         <ol>
            <li><strong>Dimensionamiento de Cabecera:</strong> Hacé clic derecho sobre el encabezado numérico de la fila <code>1</code> en el extremo izquierdo. Seleccioná la opción <strong>Alto de fila</strong> en el menú contextual, escribí el valor exacto de <code>27.75</code> y presioná la tecla Enter.</li>
            <li><strong>Maquetación Multinivel de Ciudades (Fila 1):</strong> Seleccioná con el mouse las celdas <code>B1</code> y <code>C1</code> de forma conjunta. Hacé clic en el comando <strong>Combinar y Centrar</strong> de la pestaña Inicio y escribí el nombre de la primera locación: <code>Buenos Aires</code>. A continuación, seleccioná las celdas <code>D1</code> y <code>E1</code>, aplicales la función de <strong>Combinar y Centrar</strong> y escribí la segunda locación: <code>Mar del Plata</code>.</li>
            <li><strong>Carga de Variables Térmicas (Fila 2):</strong> Posicionate en las celdas de la segunda fila, inmediatamente debajo de las ciudades combinadas. En <code>B2</code> escribí <em>Máximas</em>, en <code>C2</code> <em>Mínimas</em>, en <code>D2</code> <em>Máximas</em> y en <code>E2</code> <em>Mínimas</em>.</li>
            <li><strong>Progresión Cronológica de Meses (Columna A):</strong> Tipeá la palabra <code>Enero</code> en la celda <code>A3</code>. Seleccioná dicha celda, posicioná el mouse en su vértice inferior derecho (en el nodo cuadrado) hasta visualizar la cruz de trazo fino (<code>+</code>), hacé clic izquierdo y arrastrá verticalmente hacia abajo hasta alcanzar la celda <code>A8</code>. Observá cómo Excel rellena la serie temporal de forma automática hasta el mes de <code>Junio</code>.</li>
            <li><strong>Aplicación de Sombreado de Control Jerárquico:</strong> Seleccioná el rango de bloques que actúan como etiquetas de la tabla: seleccioná el área horizontal <code>A1:E2</code> y, manteniendo presionada la tecla <strong>Ctrl</strong>, seleccioná el rango vertical de meses <code>A3:A8</code>. Dirigite al grupo <em>Fuente</em>, hacé clic en el selector de <strong>Color de relleno</strong> (balde de pintura) y elegí un tono Gris Claro. Activá la propiedad de <strong>Negrita (N)</strong> para fijar la tipografía de control.</li>
            <li><strong>Alineación Geométrica de Datos:</strong> Seleccioná el bloque central destinado al ingreso de las temperaturas físicas (rango <code>B3:E8</code>). En el grupo de herramientas de <em>Alineación</em>, presioná de forma consecutiva los comandos <strong>Centrar</strong> (alineación horizontal) y <strong>Alinear en el medio</strong> (alineación vertical).</li>
         </ol>
      `,
      practica: `
         <h3>Consignas del Trabajo Práctico UTN - Ejercicio 4</h3>
         <p>Estructurá en un libro nuevo la matriz climática para el análisis térmico semestral de las ciudades indicadas, asegurando la correcta implementación de la combinación bidireccional de celdas y los sombreados grises normativos de control de lectura.</p>
      `,
      resoluciones: [
         "1. Configurar Alto de Fila 1: Ajustar a 27.75 puntos mediante el panel de control de filas.",
         "2. Combinación Multinivel: Fusionar rango B1:C1 ('Buenos Aires') y rango D1:E1 ('Mar del Plata') mediante el comando Combinar y Centrar.",
         "3. Declarar Subcategorías: Ingresar etiquetas alternadas de 'Máximas' y 'Mínimas' en el rango de celdas B2:E2.",
         "4. Automatizar Progresión Mensual: Digitar 'Enero' en la coordenada A3 y desplegar el nodo de autorelleno verticalmente hasta la celda A8.",
         "5. Formato de Contraste Neutro: Aplicar estilo Negrita y color de fondo Gris Claro a los bloques de títulos y meses (A1:E2 y A3:A8).",
         "6. Simetría Numérica: Rango B3:E8 -> Ejecutar funciones de centrado horizontal y vertical simultáneamente."
      ],
      video: "https://www.youtube.com/embed/8-I3L7i8bK4",
      tip: "💡 <strong>Mecanismo Interno:</strong> Las listas cronológicas (meses y días) operan en Excel mediante un sistema interno de Vectores Indexados Pregrabados. El programa almacena cadenas fijas de texto en su memoria de configuración. Cuando el algoritmo detecta una coincidencia exacta de texto (como 'Enero'), el comando de arrastre invoca los índices sucesivos de dicha lista, automatizando la carga de datos de calendario de forma instantánea."
   },

   5: {
      titulo: "Clase 5 - Optimización del Espacio de Trabajo: Ajuste de Texto y Orientaciones Angulares",
      teoria: `
         <h2>5.1 La Problemática de la Dispersión de Columnas</h2>
         <p>En el diseño de reportes corporativos complejos, el espacio horizontal en pantalla e impresión es un recurso crítico de gestión. Frecuentemente nos encontramos con etiquetas conceptuales o títulos de columnas extensos (por ejemplo: "Porcentaje Acumulado de Lluvias Trimestrales") que encabezan columnas destinadas a contener únicamente datos numéricos breves de dos o tres dígitos. Expandir el ancho físico de la columna completa para acomodar el texto horizontal genera una planilla dispersa, incómoda de leer y con severas dificultades para ajustarse a los márgenes normativos de impresión.</p>
         <p>Para solucionar esta ineficiencia estructural sin recortar caracteres ni reducir el tamaño de la letra a escalas ilegibles, Excel incorpora dos mecanismos avanzados de alineación adaptativa de celdas: la reorientación angular de vectores de texto y el quiebre dinámico de líneas internas.</p>
         
         <h2>5.2 Funcionamiento Técnico de las Herramientas de Ajuste</h2>
         <p>La función <strong>Ajustar Texto</strong> altera el comportamiento de confinamiento de la celda. Por defecto, si un texto excede los límites horizontales de su celda, se desborda visualmente sobre las celdas adyacentes (si están vacías) o se enmascara (se oculta tras el dato de la celda vecina si contiene información). Al activar el Ajuste de Texto, la celda bloquea su ancho actual y transforma el excedente de texto en saltos de renglón automáticos, incrementando la altura vertical de la fila de forma proporcional para mantener la visualización íntegra del contenido.</p>
         <p>Por su parte, la <strong>Orientación del Texto</strong> permite alterar el ángulo de lectura del vector tipográfico de forma matemática (comúnmente a 45°, 90° o -90°). Al girar el texto de una categoría de control para que se lea verticalmente de abajo hacia arriba, una celda que antes requería un ancho horizontal amplio pasa a ocupar un espacio mínimo de columna, desplazando su extensión hacia el eje vertical de las filas, el cual suele ser mucho más flexible.</p>
         
         <h2>5.3 Guía de Resolución Técnico Paso a Paso</h2>
         <p>Para rediseñar la matriz climática bajo las pautas del archivo base de la UTN <code>Temperaturas2.xlsx</code>, ejecutá los siguientes pasos de control:</p>
         <ol>
            <li><strong>Inserción de la Columna Matriz:</strong> Dirigí el puntero del mouse a la zona superior y hacé clic izquierdo directamente sobre la letra de la columna <code>A</code> para seleccionarla por completo. Hacé clic derecho y seleccioná la opción <strong>Insertar</strong>. Se creará una columna vacía en la primera posición y la tabla preexistente se desplazará hacia la derecha (los meses ahora se ubican en la columna B).</li>
            <li><strong>Fusión de Bloque Semestral:</strong> Seleccioná con el mouse el rango vertical exacto de celdas que corre en paralelo a tus registros de datos mensuales, es decir, el rango de celdas <code>A3:A8</code>. En la pestaña <strong>Inicio</strong>, hacé clic en el botón <strong>Combinar y Centrar</strong>. Introducí mediante el teclado el texto descriptivo: <code>Primer Semestre</code>.</li>
            <li><strong>Reconfiguración de la Orientación Vectorial:</strong> Manteniendo seleccionada la celda unificada <code>A3</code>, localizá en el grupo <em>Alineación</em> el comando <strong>Orientación</strong> (identificado visualmente por el ícono con las letras inclinadas 'ab' y una flecha indicadora). Hacé clic en la flecha desplegable para abrir las opciones de rotación y seleccioná la opción técnica llamada <strong>Girar texto hacia arriba</strong>. Observarás cómo el texto rota instantáneamente a un ángulo de 90 grados.</li>
            <li><strong>Activación del Ajuste Dinámico de Renglones:</strong> Seleccioná toda tu planilla de trabajo de extremo a extremo (desde la celda superior izquierda <code>A1</code> hasta la celda inferior derecha de datos <code>F9</code>). En la pestaña <strong>Inicio</strong>, dentro del bloque de herramientas de <em>Alineación</em>, hacé clic en el comando <strong>Ajustar texto</strong>. Verás cómo todos los encabezados largos que se encontraban comprimidos se reorganizan automáticamente en múltiples renglones limpios dentro de sus propias celdas sin distorsionar los anchos de columna.</li>
         </ol>
      `,
      practica: `
         <h3>Consignas del Trabajo Práctico UTN - Ejercicio 5</h3>
         <p>Modificá la orientación estructural del archivo de temperaturas, integrando una columna de control temporal unificada de lectura vertical y aplicando la propiedad de ajuste dinámico de texto a la totalidad de los encabezados para optimizar el rendimiento del espacio horizontal.</p>
      `,
      resoluciones: [
         "1. Inserción de Margen: Seleccionar columna A -> Clic derecho -> Ejecutar comando 'Insertar'.",
         "2. Delimitar Macrocategoría: Seleccionar rango vertical A3:A8 -> Presionar 'Combinar y Centrar' e introducir el texto descriptor.",
         "3. Modificar Ángulo de Lectura: Con la celda A3 activa, ingresar al menú de Orientación (botón ab) -> Seleccionar 'Girar texto hacia arriba'.",
         "4. Aplicar Ajuste de Renglón: Seleccionar la matriz completa de la planilla -> Presionar el comando 'Ajustar texto' en la cinta de opciones."
      ],
      video: "https://www.youtube.com/embed/8-I3L7i8bK4",
      tip: "💡 <strong>Atajo de Edición Avanzada:</strong> Si requerís introducir un salto de línea de forma manual y exacta en una posición de caracteres específica dentro de una celda (forzando una palabra al renglón inferior según tu propio criterio estético), mantené presionada la tecla <strong>Alt</strong> y presioná <strong>Enter</strong> mientras editás el texto. Esto inyecta un carácter oculto de retorno de carro sin necesidad de activar el ajuste automático global."
   },

   6: {
      titulo: "Clase 6 - Operadores Aritméticos y Dinámica de Referencias Relativas",
      teoria: `
         <h2>6.1 Reglas Críticas del Motor de Cálculo de Excel</h2>
         <p>Entramos en el núcleo operativo de las hojas de cálculo: la automatización matemática. Una fórmula es una secuencia de instrucciones matemáticas encargada de procesar variables para arrojar un resultado en tiempo real. Para activar el intérprete de fórmulas del motor de Excel, **es una condición obligatoria y estricta iniciar la escritura de la celda con el signo IGUAL (<code>=</code>)**. Si este carácter omitido, el programa procesará la información como una cadena de texto plano inerte (ej: escribir <code>5*5</code> mostrará textualmente "5*5" en lugar de resolver el valor "25").</p>
         <p>Los operadores aritméticos estándares configurados en Excel respetan la sintaxis informática global:</p>
         <ul>
            <li>Suma: Operador de adición clásico (<code>+</code>)</li>
            <li>Resta: Operador de sustracción o guion medio (<code>-</code>)</li>
            <li>Multiplicación: Se ejecuta única y obligatoriamente mediante el uso del <strong>Asterisco (<code>*</code>)</strong>. El uso de la letra "X" es un error de sintaxis que romperá la ecuación.</li>
            <li>División: Se ejecuta mediante la <strong>Barra Diagonal (<code>/</code>)</strong> o slash.</li>
         </ul>
         
         <h2>6.2 La Lógica Fundamental de las Referencias Relativas</h2>
         <p>El error más grave y recurrente de un operador principiante consiste en "hardcodear" o escribir números fijos dentro de una fórmula (por ejemplo, escribir en una celda de total: <code>=10*550</code>). Aunque el resultado matemático sea inicialmente correcto, la planilla pierde su dinamismo: si el precio del artículo cambia en el futuro, el total calculado quedará desactualizado y estático, destruyendo la utilidad de la hoja de cálculo.</p>
         <p>La metodología profesional exige el uso de <strong>Referencias Relativas</strong>. Una referencia es invocar la dirección o coordenada alfanumérica de la celda donde reside el dato (ejemplo: <code>=D4*E4</code>). Al referenciar celdas, le ordenamos a Excel leer el contenedor de forma dinámica. El comportamiento natural de Excel ante el arrastre de una fórmula es relativo: si copiás una fórmula una fila hacia abajo, el programa incrementará automáticamente en +1 los números de fila de todas las celdas implicadas en la ecuación. Esto permite escribir la fórmula una sola vez y resolver miles de registros en un segundo.</p>
         
         <h2>6.3 Guía de Resolución Técnica Paso a Paso</h2>
         <p>Para resolver las ecuaciones automatizadas del archivo oficial <code>facturas.xlsx</code> (o el módulo de fórmulas base de la UTN), ejecutá el siguiente protocolo:</p>
         <ol>
            <li><strong>Auditoría de Columnas Ocultas:</strong> Seleccioná con el mouse las cabeceras de las columnas que enmarcan la zona de trabajo (por ejemplo, arrastrá desde la columna B hasta la G). Hacé clic derecho sobre la selección alfabética y elegí la opción <strong>Mostrar</strong> en el menú emergente para asegurar que ninguna variable de cálculo crítica esté oculta a la vista del reporte.</li>
            <li><strong>Construcción de la Ecuación Base:</strong> Posicionate en la primera celda libre destinada al cálculo de totales (comúnmente la celda <code>F4</code> bajo la columna <em>Total Factura</em>). Introducí el signo igual (<code>=</code>) utilizando tu teclado. Hacé un clic izquierdo con el mouse sobre la celda que contiene la cantidad física vendida para esa fila (celda <code>D4</code>); verás cómo Excel escribe automáticamente la coordenada en tu fórmula y titila en color azul. Tipeá el operador asterisco (<code>*</code>) y, acto seguido, hacé un clic sobre la celda del precio unitario correspondiente (celda <code>E4</code>). Tu celda debe exhibir la sintaxis exacta: <code>=D4*E4</code>. Presioná la tecla Enter.</li>
            <li><strong>Despliegue Masivo por Arrastre Relativo:</strong> Hacé clic izquierdo nuevamente sobre la celda con el resultado recién obtenido (<code>F4</code>). Dirigí con precisión el cursor hacia el vértice inferior derecho de la celda hasta que se acople sobre el cuadrado verde de autorelleno y cambie su forma a una cruz negra delgada (<code>+</code>). Hacé doble clic izquierdo continuo o arrastrá el mouse hacia abajo hasta alcanzar el último renglón de la base de datos. Verás cómo los totales se calculan instantáneamente adaptando las coordenadas fila por fila de forma relativa (<code>=D5*E5</code>, <code>=D6*E6</code>, etc.).</li>
            <li><strong>Formateo Comercial Uniforme:</strong> Seleccioná el rango de datos que involucran valores monetarios (columnas de Precios Unitarios y Totales). Dirigite a la pestaña <strong>Inicio</strong>, localizá el grupo de herramientas llamado <strong>Número</strong>, desplegá el selector central de formatos de celda y seleccioná la opción <strong>Moneda</strong> o hacé clic directo en el ícono de billetes (Formato de contabilidad) para forzar la visualización estandarizada del signo <code>$</code> y los separadores de miles con dos cifras decimales.</li>
         </ol>
      `,
      practica: `
         <h3>Consignas del Trabajo Práctico UTN - Ejercicio 6</h3>
         <p>Desocultá las secciones bloqueadas del libro contable base, automatizá la facturación de los artículos aplicando ecuaciones basadas enteras en referencias relativas de cantidad y precio, y formalizá la visualización numérica bajo formatos monetarios de dos decimales.</p>
      `,
      resoluciones: [
         "1. Revelar Datos: Seleccionar columnas linderas -> Clic derecho -> Mostrar columnas ocultas.",
         "2. Digitar Fórmula de Facturación: En F4 ingresar con precisión sintáctica: =D4*E4 y validar con Enter.",
         "3. Propagar Proceso Relativo: Hacer doble clic izquierdo sobre el nodo de autorelleno en la celda F4 para cubrir masivamente el listado.",
         "4. Asignar Atributo Monetario: Rango de precios -> Aplicar formato de celda 'Moneda' o 'Contabilidad' desde el grupo de números."
      ],
      video: "https://www.youtube.com/embed/8-I3L7i8bK4",
      tip: "⚠️ <strong>Prioridad de Operadores (Regla PEMDAS):</strong> Excel procesa las matemáticas internas bajo estrictas reglas algebraicas universales. El programa resolverá primero potencias, luego multiplicaciones/divisiones en orden de izquierda a derecha, y finalmente sumas/restas. Si necesitás calcular, por ejemplo, un precio de costo más un recargo y a ese total multiplicarlo por la cantidad, debés romper la prioridad natural usando paréntesis de agrupación: <code>=(Costo+Recargo)*Cantidad</code>. Si omitís los paréntesis, Excel multiplicará el recargo por la cantidad y luego le sumará el costo, arrojando un valor incorrecto."
   },

   7: {
      titulo: "Clase 7 - Dominio de Referencias Absolutas y Bloqueo de Celdas Fijas ($)",
      teoria: `
         <h2>7.1 El Desafío Teórico de las Celdas Constantes Externas</h2>
         <p>En la clase anterior aprendimos que la naturaleza de Excel es desplazarse de manera relativa al arrastrar una fórmula. Sin embargo, en la modelación financiera profesional nos enfrentamos constantemente a escenarios donde requerimos operar un listado variable de registros contra una **única celda constante, fija y aislada** en la hoja de trabajo. Ejemplos típicos de esto son: calcular el impuesto al valor agregado (IVA) de cien productos basándose en una tasa fija del 21% alojada en la celda <code>B3</code>, o convertir una columna de costos nacionales a moneda extranjera utilizando el tipo de cambio del día resguardado en la celda <code>A1</code>.</p>
         <p>Si estructuramos una fórmula ordinaria de tipo relativa (ej: <code>=C4*B3</code>) y procedemos a arrastrarla verticalmente, el automatismo de Excel desplazará ambos componentes de la ecuación. En la segunda fila, la fórmula mutará a <code>=C5*B4</code>. Dado que la celda <code>B4</code> no contiene la tasa fiscal (está vacía o contiene texto), el resultado arrojará un error de valor (<code>#¡VALOR!</code>) o devolverá cero de forma masiva. Este fenómeno de desplazamiento descontrolado es la causa principal de reprobación en los exámenes técnicos.</p>
         
         <h2>7.2 El Operador Dólar ($) como Candado de Coordenadas</h2>
         <p>Para instruir al algoritmo de Excel de que mantenga una posición de celda totalmente inmóvil durante el arrastre de una fórmula, debemos transmutar la referencia relativa en una <strong>Referencia Absoluta</strong>. Esto se logra intercalando el símbolo del dólar (<code>$</code>) antes de la letra identificadora de la columna y antes del número identificador de la fila de la celda constante (ejemplo: transformar <code>B3</code> en <code>$B$3</code>).</p>
         <p>El signo del dólar funciona como un "candado de hardware" virtual. Al fijar ambos ejes (columna y fila), no importa cuántas filas o columnas desplacemos la fórmula original; Excel mantendrá el puntero de lectura anclado de forma matemática e invariable sobre la coordenada protegida, permitiendo cruzar de forma segura estructuras dinámicas contra valores paramétricos fijos.</p>
         
         <h2>7.3 Guía de Resolución Técnica Paso a Paso</h2>
         <p>Para resolver las consignas avanzadas de los archivos oficiales de la UTN <code>Precio-Art.xlsx</code> y <code>Lácteos-Masas.xlsx</code>, ejecutá los siguientes pasos estrictos de programación:</p>
         <ol>
            <li><strong>Cálculo de Precios con IVA Indexado (Precio-Art.xlsx):</strong> Ubicate en la celda de salida <code>D4</code> (columna <em>Precio de Venta</em>). Digitá el signo igual (<code>=</code>) e invocá la celda del precio de costo haciendo clic en <code>B4</code>. Tipeá el operador de multiplicación asterisco (<code>*</code>), abrí un paréntesis (<code>(</code>), ingresá el número <code>1</code> (que representa el valor entero base), tipeá el operador suma (<code>+</code>) y hacé clic izquierdo directamente sobre la celda externa fija donde se encuentra el porcentaje de IVA (celda <code>B3</code>). Inmediatamente después de hacer clic en B3, **presioná la tecla F4 de tu teclado**. Verás cómo la sintaxis cambia automáticamente a <code>$B$3</code>. Cerrá el paréntesis (<code>)</code>). La fórmula final debe leerse exactamente: <code>=B4*(1+$B$3)</code>. Presioná Enter y arrastrá el cuadrado verde de autorelleno hacia abajo.</li>
            <li><strong>Aumento Selectivo de Precios de Lácteos (Lácteos-Masas.xlsx):</strong> Posicionate en la celda <code>F4</code> correspondientes a la columna de precio actualizado de la primera tabla. Multiplicá el precio base de los lácteos (celda <code>E4</code>) por la tasa constante de incremento del 2% guardada de forma aislada en la celda superior <code>A6</code>. Escribí textualmente: <code>=E4*(1+$A$6)</code> (utilizá F4 para inyectar los dólares en A6). Presioná Enter y arrastrá el nodo de relleno hacia abajo **únicamente hasta cubrir las filas que pertenezcan estrictamente a la sección de Lácteos**.</li>
            <li><strong>Aumento Selectivo de Precios de Masas:</strong> Desplázate hacia la parte inferior de la misma hoja, localizá la tabla independiente de masas que inicia en la fila 10. Posicionate en la celda de resultado <code>F10</code>. Estructurá la ecuación vinculando el precio base de la masa (celda <code>E10</code>) contra el porcentaje constante del 5% resguardado de forma fija en la celda <code>A11</code>. Introducí la fórmula exacta: <code>=E10*(1+$A$11)</code>. Presioná la tecla Enter y arrastrá la fórmula verticalmente para resolver el bloque exclusivo de productos de panadería.</li>
         </ol>
      `,
      practica: `
         <h3>Consignas del Trabajo Práctico UTN - Ejercicio 7</h3>
         <p>Implementá el uso de referencias absolutas con el operador dólar para congelar las celdas impositivas y de tasas de incremento variables en los archivos Precio-Art y Lácteos-Masas, garantizando que el arrastre masivo de fórmulas mantenga los punteros fijos en las constantes correspondientes.</p>
      `,
      resoluciones: [
         "1. Ecuación en Precio-Art (Celda D4): Ingresar =B4*(1+$B$3) empleando la tecla F4 para congelar la tasa impositiva. Arrastrar verticalmente.",
         "2. Ecuación Sector Lácteos (Celda F4): Ingresar =E4*(1+$A$6) para fijar el incremento constante del 2%. Arrastrar solo en el rango lácteo.",
         "3. Ecuación Sector Masas (Celda F10): Ingresar =E10*(1+$A$11) para bloquear la tasa constante del 5%. Arrastrar solo en el rango de masas."
      ],
      video: "https://www.youtube.com/embed/8-I3L7i8bK4",
      tip: "💡 <strong>Atajo de Teclado y Estados Mixtos:</strong> Presionar la tecla <strong>F4</strong> de forma sucesiva cicla la celda a través de cuatro estados de bloqueo diferentes: 1) `$A$1` (Absoluta total: bloquea columna y fila), 2) `A$1` (Referencia mixta: congela solo el movimiento de la fila), 3) `$A1` (Referencia mixta: congela solo el movimiento de la columna), y 4) `A1` (Retorna a relativa pura). Para los exámenes UTN Fundamentos, el bloqueo estándar requerido es siempre la opción absoluta total (`$A$1`)."
   },

   8: {
      titulo: "Clase 8 - Consolidación de Informes Bimestrales y Encadenamiento Lógico de Datos",
      teoria: `
         <h2>8.1 Estructuras de Datos Temporales en Cadena</h2>
         <p>En los procesos de auditoría financiera corporativa, las planillas se organizan en períodos de tiempo sucesivos y lógicos (meses, bimestres o trimestres). El diseño avanzado de estas hojas exige comprender que los datos no se calculan de forma aislada: la salida analítica de una columna sirve directamente como la entrada operativa de la columna adyacente, creando un **encadenamiento lógico de fórmulas en cascada**.</p>
         <p>Trabajar con estructuras bimestrales permite al alumno dominar la lectura de reportes anchos y comprender cuándo una variable debe ser tratada de forma relativa por convivir en el mismo renglón de datos del artículo, diferenciándola de análisis globales sintéticos de final de hoja.</p>
         
         <h2>8.2 Anatomía del Flujo Comercial de Ventas</h2>
         <p>El ejercicio bimestral evalúa la capacidad del estudiante para hilvanar un proceso de negocio completo dividido en cuatro fases secuenciales dependientes:</p>
         <ol>
            <li>Determinación de la facturación monetaria bruta del período inicial (Octubre), cruzando el volumen físico de ventas contra el precio base de lista del producto.</li>
            <li>Proyección financiera de listas de precios para el período subsiguiente (Noviembre). El nuevo precio se calcula indexando de forma relativa el porcentaje de inflación o incremento asignado específicamente a cada artículo de la lista.</li>
            <li>Determinación de la nueva facturación bruta para el segundo período, vinculando el nuevo precio calculado en el paso anterior contra el nuevo volumen físico de ventas de ese mes.</li>
            <li>Consolidación global unificada del rendimiento comercial del negocio mediante operaciones algebraicas cruzadas entre los totales generales acumulados de ambos meses.</li>
         </ol>
         
         <h2>8.3 Guía de Resolución Técnica Paso a Paso</h2>
         <p>Para completar de manera íntegra y sin errores de lógica la matriz contable del archivo oficial <code>VtasOct-Nov.xlsx</code>, ejecutá detalladamente los siguientes comandos:</p>
         <ol>
            <li><strong>Cálculo de Facturación de Octubre (Celda E5):</strong> Posicionate en la columna <em>Total Ventas Octubre</em>. Introducí el signo igual (<code>=</code>), hacé clic en la celda del precio de lista de Octubre para ese artículo (celda <code>C5</code>), tipeá el operador de multiplicación asterisco (<code>*</code>) y hacé clic en las unidades físicas vendidas en Octubre (celda <code>D5</code>). Sintaxis exacta: <code>=C5*D5</code>. Presioná Enter y arrastrá el nodo verde de autorelleno verticalmente hasta la fila 12.</li>
            <li><strong>Modelación del Nuevo Precio de Noviembre (Celda G5):</strong> Los artículos sufren una actualización de costo especificada individualmente en la columna F (<em>% Aumento</em>). Posicionate en <code>G5</code> e ingresá la fórmula de incremento relativo: <code>=C5*(1+F5)</code>. Al presionar Enter y arrastrar hacia abajo hasta la fila 12, notarás cómo cada producto calcula su nuevo precio de forma personalizada basándose en el porcentaje de su propia fila. **Nota de diseño: Aquí NO se usan signos de dólar ($)** porque la variable de aumento cambia renglón por renglón.</li>
            <li><strong>Cálculo de Facturación de Noviembre (Celda I5):</strong> Posicionate en la columna <em>Total Ventas Noviembre</em>. Multiplicá el nuevo precio ajustado que calculaste en el paso anterior por el volumen de unidades vendidas en el mes de Noviembre. La sintaxis matemática estricta es: <code>=G5*H5</code>. Presioná Enter y desplegá la fórmula hacia abajo hasta cubrir la fila 12.</li>
            <li><strong>Consolidación del Total General Cruzado (Celda D15):</strong> Desplázate hacia la celda independiente de balance final ubicada en la coordenada <code>D15</code> (generalmente rotulada como <em>Suma de Ambos Meses</em>). Introducí el signo igual (<code>=</code>) e invocá de forma cruzada la celda que contiene el resultado de la sumatoria global de Octubre (celda <code>E13</code>), tipeá el operador suma (<code>+</code>) y seleccioná la celda que contiene la sumatoria global del mes de Noviembre (celda <code>I13</code>). Sintaxis final: <code>=E13+I13</code>. Presioná Enter para consolidar el reporte contable.</li>
         </ol>
      `,
      practica: `
         <h3>Consignas del Trabajo Práctico UTN - Ejercicio 8</h3>
         <p>Efectuá la liquidación comercial completa del bimestre Octubre-Noviembre en la planilla VtasOct-Nov, enlazando en cascada los cálculos de facturación, indexación de precios relativos individuales y consolidando el balance total general cruzado al cierre del informe.</p>
      `,
      resoluciones: [
         "1. Facturación Bruta Inicial (Celda E5): Cargar =C5*D5 y propagar verticalmente mediante autorelleno relativo.",
         "2. Indexación de Catálogo (Celda G5): Cargar =C5*(1+F5) de forma relativa pura (sin $) para procesar las tasas variables de cada fila. Arrastrar.",
         "3. Facturación Bruta Secundaria (Celda I5): Cargar =G5*H5 y desplegar verticalmente hasta el límite del registro de artículos.",
         "4. Consolidación de Cierre (Celda D15): Estructurar la suma directa de celdas cruzadas ingresando =E13+I13 para unificar la rentabilidad bimestral."
      ],
      video: "https://www.youtube.com/embed/8-I3L7i8bK4",
      tip: "💡 <strong>Análisis Porcentual Interno:</strong> Escribir una tasa con el símbolo de porcentaje (ej: 5%) le indica a Excel que divida internamente ese valor por 100 de manera transparente (5% = 0.05). La estructura matemática `=Valor * (1 + Porcentaje)` equivale algebraicamente a realizar `=Valor + (Valor * Porcentaje)`. Utilizar la primera opción compacta optimiza la escritura de tus fórmulas y reduce drásticamente los errores de sintaxis en el examen de la UTN."
   },

   9: {
      titulo: "Clase 9 - Funciones de Agregación Estadística y Análisis Pluviométrico Nacional",
      teoria: `
         <h2>9.1 Fórmulas Manuales vs. Funciones Estructurales</h2>
         <p>A medida que el volumen de datos en una hoja de cálculo se expande, la construcción de fórmulas matemáticas de carácter manual se vuelve inviable y propensa a fallos de tipeo (por ejemplo, intentar sumar un rango de cien celdas escribiendo: <code>=A1+A2+A3...+A100</code>). Para automatizar el procesamiento masivo de datos, Excel incorpora en su núcleo el concepto de <strong>Funciones</strong>.</p>
         <p>Una función es una estructura algorítmica pre-programada de fábrica encargada de procesar un argumento para devolver un resultado optimizado. Las funciones operan vinculadas a un <strong>Rango de Celdas</strong>, el cual se define técnicamente como un bloque continuo de datos delimitado por su coordenada inicial, el operador de dos puntos (<code>:</code>) que actúa como conector de extensión, y la coordenada final del bloque (ejemplo: el rango <code>C4:C10</code> abarca las celdas C4, C5, C6, C7, C8, C9 y C10 de forma conjunta).</p>
         
         <h2>9.2 El Catálogo de Métricas Estadísticas Fundamentales</h2>
         <p>Para la auditoría y análisis de informes complejos (como el registro de lluvias en milímetros por provincia), se deben dominar cinco funciones de agregación esenciales:</p>
         <ul>
            <li><strong>SUMA:</strong> Consolida y adiciona la totalidad de los valores numéricos presentes en el rango ignorando celdas de texto (Sintaxis: <code>=SUMA(Rango)</code>).</li>
            <li><strong>PROMEDIO:</strong> Computa de forma automática la media aritmética del rango. El algoritmo ejecuta internamente la sumatoria de los valores y los divide por el número total de celdas con datos numéricos detectados.</li>
            <li><strong>MAX y MIN:</strong> Operan como filtros de extremos algorítmicos. Inspeccionan la matriz de celdas provista y extraen de forma limpia el valor numérico más alto (MAX) o el más bajo (MIN) del listado, permitiendo localizar récords históricos o caídas de rendimiento al instante.</li>
            <li><strong>CONTARA:</strong> Una función crítica de conteo estructural. A diferencia de la función <code>CONTAR</code> (que solo computa celdas con números), <code>CONTARA</code> contabiliza de forma masiva cualquier celda que no esté vacía, siendo la herramienta estándar para determinar la cantidad de nombres de personas, categorías textuales o provincias registradas en un informe.</li>
         </ul>
         
         <h2>9.3 Guía de Resolución Técnica Paso a Paso</h2>
         <p>Para resolver las métricas estadísticas y el cálculo de distribución porcentual del archivo oficial <code>Precipitaciones.xlsx</code>, seguí minuciosamente estos pasos de control:</p>
         <ol>
            <li><strong>Estructuración de la Sumatoria Nacional (Celda C11):</strong> Posicionate en la celda destinada al total general de milímetros de lluvia (coordenada <code>C11</code>). Escribí el nombre exacto de la función en mayúsculas iniciando con el igual: <code>=SUMA(C4:C10)</code> y presioná la tecla Enter. Verás el volumen total país de agua caída.</li>
            <li><strong>Cálculo de Distribución Porcentual Relativa con Base Fija (Columna D):</strong> Queremos determinar qué impacto porcentual tiene la lluvia de cada provincia individual frente a la gran sumatoria nacional que acabamos de calcular en la celda <code>C11</code>. Posicionate en la celda <code>D4</code> e introducí la ecuación de distribución: <code>=C4/$C$11</code>. **Es una obligación crítica presionar la tecla F4** sobre el divisor para congelar la celda del total nacional con los signos de dólar. Presioná Enter, arrastrá la fórmula hacia abajo hasta la fila 10 y, manteniendo seleccionado el rango <code>D4:D10</code>, dirigite a la pestaña Inicio y hacé clic en el botón con el ícono de **Porcentaje (%)** del grupo Número para transformar los decimales en valores porcentuales limpios (ej: 0.25 pasará a exhibir 25.00%).</li>
            <li><strong>Procesamiento del Panel Estadístico Inferior:</strong>
               <ul>
                  <li>En la celda <code>C14</code> (Promedio de Lluvia): Introducí la sintaxis: <code>=PROMEDIO(C4:C10)</code> y presioná Enter.</li>
                  <li>En la celda <code>C15</code> (Pico Máximo Registrado): Introducí la sintaxis: <code>=MAX(C4:C10)</code> y presioná Enter.</li>
                  <li>En la celda <code>C16</code> (Pico Mínimo Registrado): Introducí la sintaxis: <code>=MIN(C4:C10)</code> y presioná Enter.</li>
                  <li>En la celda <code>C17</code> (Auditoría de Entidades Territoriales): Necesitamos contar cuántas provincias fueron analizadas. Como los nombres de las provincias son texto, invocamos a la celda apuntando a la columna A. Escribí la sintaxis exacta: <code>=CONTARA(A4:A10)</code> y validá con Enter.</li>
               </ul>
            </li>
         </ol>
      `,
      practica: `
         <h3>Consignas del Trabajo Práctico UTN - Ejercicio 9</h3>
         <p>Completá analíticamente el informe meteorológico nacional del archivo Precipitaciones, implementando funciones de agregación para calcular sumas, promedios, valores extremos y conteo de registros, complementándolo con la distribución porcentual de impacto individual mediante referencias absolutas.</p>
      `,
      resoluciones: [
         "1. Sumatoria Total de Volúmenes (Celda C11): Digitar =SUMA(C4:C10) para unificar las mediciones físicas.",
         "2. Ratio de Distribución Fiscal (Celda D4): Digitar =C4/$C$11 fijando estrictamente el denominador. Propagar y aplicar estilo Porcentual (%).",
         "3. Media Aritmética (Celda C14): Implementar la función =PROMEDIO(C4:C10) sobre el rango estricto de provincias.",
         "4. Techo Térmico Pluviómetro (Celda C15): Implementar la función =MAX(C4:C10) para aislar el récord superior de lluvias.",
         "5. Piso Térmico Pluviómetro (Celda C16): Implementar la función =MIN(C4:C10) para aislar el récord inferior de lluvias.",
         "6. Censo de Registros Textuales (Celda C17): Aplicar la función =CONTARA(A4:A10) sobre el vector alfanumérico para contar las provincias."
      ],
      video: "https://www.youtube.com/embed/8-I3L7i8bK4",
      tip: "⚠️ <strong>El Error Más Penalizado en Evaluaciones UTN:</strong> Un fallo recurrente y devastador cometido por los alumnos al estructurar las funciones de PROMEDIO, MAX o MIN en los exámenes consiste en arrastrar el mouse de forma descuidada e incluir la celda del 'Total General' (en este caso, la celda <code>C11</code>) dentro del rango de evaluación (ej: escribir <code>=PROMEDIO(C4:C11)</code>). Al incorporar la celda del total, la media matemática se distorsionará arrojando exactamente el doble del valor real, y las funciones MAX y MIN quedarán invalidadas de forma inmediata al tomar el total del acumulado como si fuese un registro individual. El rango analítico debe abarcar única y exclusivamente las filas de datos puros (<code>C4:C10</code>)."
   },

   10: {
      titulo: "Clase 10 - Operador de Texto y Concatenación Dinámica",
      teoria: `
         <h2>10.1 ¿Qué es la Concatenación?</h2>
         <p>En el ámbito del procesamiento de datos, la concatenación es la acción de **unir dos o más cadenas de caracteres independientes en un único bloque de texto continuo**. </p>
         <p>Muchas veces importamos bases de datos que vienen divididas en múltiples columnas (por ejemplo: nombres por un lado, apellidos por otro, códigos de área y teléfonos separados). El operador de concatenación nos permite fusionar y estructurar esos datos de manera automatizada para confeccionar reportes legibles, etiquetas o generar correos personalizados.</p>
         
         <h2>10.2 El Operador de Texto Ampersand (&amp;)</h2>
         <p>A diferencia de los operadores aritméticos tradicionales (<code>+</code>, <code>-</code>, <code>*</code>, <code>/</code>), Excel cuenta con un operador exclusivo para textos llamado <strong>Ampersand (<code>&amp;</code>)</strong>.</p>
         <p>Para unir el contenido de dos celdas de forma directa, la sintaxis básica es:</p>
         <p><code>=Celda1 &amp; Celda2</code></p>
         
         <h2>10.3 Introducción de Textos Literales (Fijos) y Espaciados</h2>
         <p>Si concatenamos de forma directa la celda <code>A2</code> ("Juan") con la celda <code>B2</code> ("Pérez") usando la fórmula <code>=A2&amp;B2</code>, el resultado en pantalla será <strong>"JuanPérez"</strong> (todo junto y sin espacios). </p>
         <p>Para evitar este error común, debemos aprender a inyectar **textos literales** dentro de nuestra fórmula. Cualquier texto o símbolo fijo que queramos añadir debe ir **obligatoriamente entre comillas dobles (<code>" "</code>)**, incluyendo los espacios vacíos.</p>
         <p>La estructura correcta para agregar un espacio en el medio es:</p>
         <p><code>=A2 &amp; " " &amp; B2</code></p>
         <p>De esta manera, le estamos ordenando a Excel: *Traé el valor de A2, unilo con un espacio en blanco físico, y luego unilo con el valor de B2*.</p>

         <h2>10.4 Comportamiento de los Tipos de Datos Concatenados</h2>
         <p>Es una regla de oro en Excel: <strong>Cualquier celda que contenga una fórmula de concatenación devolverá siempre un tipo de dato de Texto (String)</strong>, sin importar si los datos que unimos originalmente eran números, monedas o porcentajes. El valor perderá sus cualidades matemáticas inmediatas para alinearse a la izquierda.</p>
      `,
      practica: `
         <h3>Consignas de Práctica - Ejercicio 10 (Mailing.xlsx)</h3>
         <p>Trabajando con el archivo de práctica, completá las columnas vacías en la fila 4 para resolver el sistema de mailing:</p>
         <ol>
            <li>En la columna <strong>Auxiliar mail</strong> (Celda D4): Obtené la dirección de correo electrónico del alumno (ubicada en C4) y agrégale un punto y coma (<code>;</code>) justo al final para poder copiar la lista de correos masivos fácilmente.</li>
            <li>En la columna <strong>Curso</strong> (Celda E4): Unificá de forma directa el año del curso (el número constante <code>2</code>) con la sección correspondiente (celda B4) para que quede consolidado como '2A', '2B', etc.</li>
            <li>En la columna <strong>Alumno</strong> (Celda F4): Unificá el Apellido (A4) y el Nombre (B4) bajo el formato formal de presentación: <em>Apellido, Nombre</em> (ejemplo: "González, Ariel").</li>
         </ol>
      `,
      resoluciones: [
         "1. Fórmula para Auxiliar mail en D4: =C4 & \";\"",
         "2. Fórmula para Curso en E4: =2 & B4    (o alternativamente: =\"2\" & B4)",
         "3. Fórmula para Alumno en F4: =A4 & \", \" & B4"
      ],
      video: "https://www.youtube.com/embed/8-I3L7i8bK4",
      tip: "¡Mucho cuidado al querer poner comillas físicas! Si alguna vez necesitás que el resultado final de tu texto tenga comillas (ejemplo: Código \"VIP\"), tenés que escribir cuatro comillas consecutivas dentro de tu fórmula: `=\"Código \"\"\" & A1 & \"\"\"\"`."
   },


   11: {
      titulo: "Clase 11 - Operadores de Comparación y Función SI Básica",
      teoria: `
         <h2>11.1 Introducción a las Evaluaciones Lógicas</h2>
         <p>Una planilla de cálculo se vuelve verdaderamente inteligente y automatizada cuando dejamos de realizar operaciones aritméticas fijas y comenzamos a delegar **procesos de toma de decisiones** en Excel. </p>
         <p>Para esto, el programa evalúa situaciones. Al realizar una comparación lógica entre dos celdas, Excel analiza si la premisa es cierta o no, y devuelve un <strong>valor lógico exclusivo</strong>: <code>VERDADERO</code> o <code>FALSO</code> (valores de álgebra booleana).</p>
         
         <h2>11.2 Tabla Oficial de Operadores de Comparación</h2>
         <p>Excel utiliza operadores matemáticos relacionales para comparar información. Su uso es idéntico a las matemáticas tradicionales:</p>
         <ul>
            <li><strong>Igual a:</strong> <code>=</code> (Ej: <code>=A1=10</code>)</li>
            <li><strong>Distinto de / Diferente de:</strong> <code>&lt;&gt;</code> (Ej: <code>=A1&lt;&gt;10</code>)</li>
            <li><strong>Mayor que:</strong> <code>&gt;</code> (Ej: <code>=A1&gt;10</code>)</li>
            <li><strong>Menor que:</strong> <code>&lt;</code> (Ej: <code>=A1&lt;10</code>)</li>
            <li><strong>Mayor o igual que:</strong> <code>&gt;=</code> (Ej: <code>=A1&gt;=10</code>)</li>
            <li><strong>Menor o igual que:</strong> <code>&lt;=</code> (Ej: <code>=A1&lt;=10</code>)</li>
         </ul>

         <h2>11.3 La Función SI: Bifurcación de Caminos</h2>
         <p>Aunque saber si una condición es <code>VERDADERO</code> o <code>FALSO</code> es útil, por lo general necesitamos que Excel tome una medida al respecto (por ejemplo: si es verdadero que vendió más de la meta, pagarle comisión; si es falso, no pagarle). Para esto sirve la <strong>Función SI</strong>.</p>
         <p>La estructura oficial de la función <code>SI</code> consta de tres argumentos obligatorios:</p>
         <p><code>=SI(Prueba_lógica; Valor_si_verdadero; Valor_si_falso)</code></p>
         <ul>
            <li><strong>Prueba_lógica:</strong> Es la comparación que realizamos usando los operadores relacionales de arriba (ej: <code>B4&gt;10</code>).</li>
            <li><strong>Valor_si_verdadero:</strong> Es la respuesta o acción que ejecutará Excel si el resultado de la prueba lógica da <code>VERDADERO</code>.</li>
            <li><strong>Valor_si_falso:</strong> Es la respuesta alternativa que ejecutará Excel si la prueba lógica no se cumple (da <code>FALSO</code>).</li>
         </ul>
      `,
      practica: `
         <h3>Consignas de Práctica - Ejercicio 11 (Comparación.xlsx)</h3>
         <p>Usando el archivo de práctica, configurá en la columna E una fórmula con la función <code>SI</code>. El objetivo es que devuelva la palabra <strong>"Se cumple"</strong> cuando la prueba sea verdadera, y la frase <strong>"No se cumple"</strong> si es falsa:</p>
         <ol>
            <li>En la celda E4: Indicá si el valor numérico de la celda B4 es mayor a 10.</li>
            <li>En la celda E6: Indicá si el valor numérico de la celda B6 es mayor a la fracción de un cuarto (<code>1/4</code> o <code>0,25</code>).</li>
            <li>En la celda E7: Indicá si el porcentaje almacenado en B7 es mayor al 30% (representado matemáticamente como <code>0,3</code>).</li>
            <li>En la celda E8: Indicá si la cadena de texto de B8 es mayor alfabéticamente que la letra "R" (recordá que el texto literal va entre comillas).</li>
         </ol>
      `,
      resoluciones: [
         "1. Fórmula en E4: =SI(B4>10; \"Se cumple\"; \"No se cumple\")",
         "2. Fórmula en E6: =SI(B6>1/4; \"Se cumple\"; \"No se cumple\")   (o también =SI(B6>0,25; \"Se cumple\"; \"No se cumple\"))",
         "3. Fórmula en E7: =SI(B7>30%; \"Se cumple\"; \"No se cumple\")  (o también =SI(B7>0,3; \"Se cumple\"; \"No se cumple\"))",
         "4. Fórmula en E8: =SI(B8>\"R\"; \"Se cumple\"; \"No se cumple\")"
      ],
      video: "https://www.youtube.com/embed/ZqR9C7M_g48",
      tip: "¡Atención al comparar textos! Cuando usás operadores de mayor o menor en campos de texto, Excel los evalúa estrictamente bajo orden alfabético de la 'A' a la 'Z'. Por lo tanto, la fórmula `=\"Z\" > \"A\"` devolverá VERDADERO."
   },

   12: {
      titulo: "Clase 12 - Promedios, Estadísticas Básicas y Gestión de Conceptos",
      teoria: `
         <h2>12.1 Introducción a las Funciones de Agregación Estadística</h2>
         <p>En ámbitos corporativos, contables y académicos, rara vez analizamos celdas de forma aislada; necesitamos estudiar conjuntos masivos de datos para obtener indicadores clave de rendimiento (KPIs). Para esto, Excel ofrece funciones estadísticas optimizadas:</p>
         <ul>
            <li><strong>PROMEDIO:</strong> Calcula la media aritmética sumando todos los números del rango seleccionado y dividiéndolos de forma automática por la cantidad de celdas sumadas. Ejemplo: <code>=PROMEDIO(C5:E5)</code>.</li>
            <li><strong>MAX:</strong> Examina el rango seleccionado y nos devuelve únicamente el número más alto del conjunto, omitiendo textos.</li>
            <li><strong>MIN:</strong> Realiza el proceso inverso; busca y devuelve el número más bajo de la lista seleccionada.</li>
            <li><strong>CONTARA:</strong> Cuenta la cantidad de celdas que contienen información (no están vacías). Es ideal para conocer la cantidad de empleados o alumnos activos mediante sus nombres.</li>
         </ul>

         <h2>12.2 Control de Rendimiento Escolar con la Función SI</h2>
         <p>La combinación de funciones estadísticas con lógica condicional nos permite estructurar boletines automáticos en segundos. </p>
         <p>Si calculamos el promedio de un alumno en la celda <code>F5</code>, podemos pedirle a la función <code>SI</code> que compare dicho promedio contra la nota de aprobación mínima (un 6) para asignarle una condición académica textual inmediatamente: "APROBADO" o "DESAPROBADO".</p>
         <p><code>=SI(F5&gt;=6; "APROBADO"; "DESAPROBADO")</code></p>
      `,
      practica: `
         <h3>Consignas de Práctica - Ejercicio 12 (EjAlu-Promedio.xlsx)</h3>
         <p>Trabajando con la tabla de calificaciones del archivo, automatizá el análisis del curso realizando los siguientes cálculos:</p>
         <ol>
            <li>En la columna <strong>PROMEDIO</strong> (rango F5:F8): Calculá el promedio escolar individual de cada alumno contemplando sus tres calificaciones parciales (Notas 1, 2 y 3).</li>
            <li>En la columna <strong>CONCEPTO</strong> (rango G5:G8): Asigná de forma condicional la palabra "APROBADO" si el promedio obtenido por el alumno es mayor o igual a 6. Si es menor, debe mostrar "DESAPROBADO".</li>
            <li>En la celda <strong>D14</strong>: Calculá de forma automatizada la cantidad total de alumnos matriculados en la planilla utilizando una función estadística sobre sus nombres.</li>
         </ol>
      `,
      resoluciones: [
         "1. Fórmula en F5 (copiar hacia abajo hasta F8): =PROMEDIO(C5:E5)",
         "2. Fórmula en G5 (copiar hacia abajo hasta G8): =SI(F5>=6; \"APROBADO\"; \"DESAPROBADO\")",
         "3. Fórmula en D14: =CONTARA(B5:B8)"
      ],
      video: "https://www.youtube.com/embed/L7h8jFq3f5s",
      tip: "¡No confundas CONTAR con CONTARA! La función `CONTAR` sirve solo para registrar celdas que contienen exclusivamente números. Si intentás usarla sobre un listado de nombres de alumnos, el resultado siempre será cero. Para textos, la función correcta es `CONTARA`."
   },

   13: {
      titulo: "Clase 13 - Función SI con Operaciones Matemáticas Integradas",
      teoria: `
         <h2>13.1 Más allá del Texto: Cálculos Dinámicos</h2>
         <p>En el mundo real, la función <code>SI</code> no se utiliza únicamente para mostrar mensajes estáticos en pantalla. Su uso más potente se encuentra en los sectores financieros y de recursos humanos, donde se requiere **ejecutar diferentes cálculos o fórmulas matemáticas** en base al cumplimiento de una regla laboral.</p>
         <p>Recordemos los argumentos del SI:</p>
         <p><code>=SI(Prueba_lógica; Valor_si_verdadero; Valor_si_falso)</code></p>
         <p>En los espacios de salida (Verdadero o Falso) podemos escribir directamente multiplicaciones, sumas u otras funciones lógicas. Excel resolverá el cálculo de forma dinámica solo en la fila donde se cumpla la condición, ahorrándonos procesar planillas gigantescas de forma manual.</p>

         <h2>13.2 Ejemplo de Aplicación de Comisión Variable</h2>
         <p>Si una empresa abona un incentivo del 10% sobre las ventas exclusivamente a aquellos vendedores del sector "Externo", y al sector "Interno" le corresponde un 0%, la fórmula estructurada en la planilla de liquidaciones sería la siguiente:</p>
         <p><code>=SI(Sector="Externo"; Total_Vendido * 10%; 0)</code></p>
         <p>Si el vendedor pertenece a dicho sector, Excel multiplicará su facturación por el 10% y arrojará el bono en pesos. Si no pertenece, colocará un cero directo en la celda.</p>
      `,
      practica: `
         <h3>Consignas de Práctica - Ejercicio 13 (Si-Matemático.xlsx)</h3>
         <p>Completá la planilla de liquidación de sueldos y cargas sociales aplicando la función <code>SI</code> con ecuaciones matemáticas:</p>
         <ol>
            <li>En la columna <strong>Plus por Antigüedad</strong> (Celda F4): Si el empleado tiene más de 5 años de antigüedad (columna D), otorgale una bonificación especial del 15% calculada directamente sobre su Sueldo Básico (columna E). De lo contrario, no le corresponde beneficio alguno (0).</li>
            <li>En la columna <strong>Asignación por Hijo</strong> (Celda G4): Si el empleado posee hijos (cantidad en C4 mayor a 0), se le liquidará un extra de $5000 por cada hijo que tenga (ejemplo: si tiene 2 hijos, cobrará $10.000). Si no tiene hijos, se le asigna 0.</li>
         </ol>
      `,
      resoluciones: [
         "1. Plus Antigüedad en F4 (arrastrar abajo): =SI(D4>5; E4*15%; 0)",
         "2. Asignación Hijo en G4 (arrastrar abajo): =SI(C4>0; C4*5000; 0)"
      ],
      video: "https://www.youtube.com/embed/WbWfIOnS8Gg",
      tip: "¡No multipliques dentro de las comillas! Un error muy frecuente en alumnos es estructurar fórmulas del tipo `=SI(D4>5; \"E4*15%\"; 0)`. Al escribirlo entre comillas, Excel lo tratará como una frase textual y mostrará literalmente la fórmula escrita en vez de resolver la multiplicación matemática."
   },

   14: {
      titulo: "Clase 14 - Función SI Anidada (Múltiples Decisiones Secuenciales)",
      teoria: `
         <h2>14.1 ¿Qué es una Función SI Anidada?</h2>
         <p>La función <code>SI</code> básica tiene una limitación natural: solo nos permite tomar un camino entre dos opciones alternativas (Verdadero o Falso). Sin embargo, en la gestión comercial es sumamente común tener que evaluar escenarios más complejos con **tres, cuatro o más salidas posibles**.</p>
         <p>Para solucionar esto en Excel, recurrimos a la **anidación de funciones**, técnica que consiste en colocar una segunda función <code>SI</code> directamente en la zona de descarte (el argumento *Valor_si_falso*) del primer <code>SI</code>.</p>

         <h2>14.2 Estructura y Funcionamiento del SI Anidado</h2>
         <p>La sintaxis para evaluar tres posibles categorías (como por ejemplo: Principiante, Intermedio o Avanzado) se construye de la siguiente manera:</p>
         <p><code>=SI(Condición1; Respuesta1; SI(Condición2; Respuesta2; Respuesta_defecto))</code></p>
         <p>El flujo que realiza Excel para calcular este valor es secuencial:</p>
         <ol>
            <li>Evalúa la <em>Condición1</em>. Si se cumple, devuelve la <em>Respuesta1</em> y finaliza el cálculo.</li>
            <li>Si no se cumple la primera, salta al descarte donde se encuentra con un nuevo <code>SI</code> y procede a evaluar la <em>Condición2</em>.</li>
            <li>Si esta segunda condición se cumple, arroja la <em>Respuesta2</em>.</li>
            <li>Si ninguna de las condiciones anteriores fue verdadera, finalmente devuelve la <em>Respuesta_defecto</em> que actúa como un filtro residual.</li>
         </ol>
         <p>Es indispensable recordar **cerrar al final de la fórmula tantos paréntesis como funciones SI se hayan abierto** a lo largo de la instrucción (en este caso, dos paréntesis de cierre: <code>))</code>).</p>
      `,
      practica: `
         <h3>Consignas de Práctica - Ejercicio 14 (SisInidado.xlsx)</h3>
         <p>Utilizando el archivo de prácticas, catalogá a tu nómina de personal de forma automatizada mediante una estructura anidada:</p>
         <ol>
            <li>En la columna <strong>Categoría</strong> (rango C4:C8): Analizá los años de antigüedad de cada empleado (columna B) bajo los siguientes tres rangos corporativos:
               <ul>
                  <li>Si la antigüedad es menor a 3 años, la categoría asignada será <strong>"Principiante"</strong>.</li>
                  <li>Si la antigüedad es menor o igual a 8 años (y mayor o igual a 3), la categoría será <strong>"Intermedio"</strong>.</li>
                  <li>Si el empleado posee más de 8 años de antigüedad, la categoría debe ser <strong>"Avanzado"</strong>.</li>
               </ul>
            </li>
         </ol>
      `,
      resoluciones: [
         "Fórmula para Categoría en C4 (copiar hacia abajo hasta C8): =SI(B4<3; \"Principiante\"; SI(B4<=8; \"Intermedio\"; \"Avanzado\"))"
      ],
      video: "https://www.youtube.com/embed/S26fW7Rnd1k",
      tip: "¡El orden de los factores sí altera el producto en el SI Anidado! Excel lee las condiciones de izquierda a derecha. Si ponés una condición muy amplia primero (por ejemplo: `B4<=15`), todas las celdas menores a 15 se detendrán en esa respuesta y nunca llegarán a evaluarse en las condiciones posteriores de menor escala."
   },

   15: {
      titulo: "Clase 15 - Función SI combinada con Operadores Lógicos Y / O",
      teoria: `
         <h2>15.1 La Diferencia entre Anidación e Intersección Lógica</h2>
         <p>Mientras que el <code>SI</code> anidado nos permite elegir un resultado entre tres o más opciones posibles, los operadores lógicos condicionales nos sirven para evaluar **varias condiciones simultáneas para tomar una única decisión**.</p>
         <p>Imaginemos que una entidad bancaria ofrece un crédito hipotecario solo si el solicitante tiene un salario alto **Y** no registra deudas comerciales pendientes. Ambas condiciones deben cumplirse a la vez para aprobar el trámite. Para solucionar esto en Excel de forma directa, acudimos a las funciones lógicas <code>Y</code> y <code>O</code>.</p>

         <h2>15.2 El Operador Lógico Y (Exigente)</h2>
         <p>La función <code>Y</code> evalúa todas las premisas lógicas que coloquemos en su interior y **solo devolverá VERDADERO si absolutamente todas ellas se cumplen**. Si tan solo una de las condiciones es falsa, el veredicto general será FALSO.</p>
         <p>Su sintaxis anidada como prueba lógica del SI es:</p>
         <p><code>=SI(Y(Condición1; Condición2; ...); Valor_si_verdadero; Valor_si_falso)</code></p>

         <h2>15.3 El Operador Lógico O (Flexible)</h2>
         <p>La función <code>O</code> es más flexible. Evalúa las pruebas lógicas internas y **devolverá VERDADERO si al menos una de ellas se cumple**. Solo devolverá FALSO si todas las condiciones analizadas fallan simultáneamente.</p>
         <p>Su sintaxis en combinación con el SI es:</p>
         <p><code>=SI(O(Condición1; Condición2; ...); Valor_si_verdadero; Valor_si_falso)</code></p>
      `,
      practica: `
         <h3>Consignas de Práctica - Ejercicio 15 (Si-Y-O.xlsx)</h3>
         <p>Resolvé la asignación condicional de becas de estudio utilizando los operadores lógicos correspondientes:</p>
         <ol>
            <li>En la columna <strong>Beca de Estudio</strong> (rango E4:E8): Un alumno recibirá la beca (mostrando la leyenda <strong>"OTORGADA"</strong>) únicamente si cumple con dos requisitos obligatorios simultáneos: su promedio general (columna C) es mayor o igual a 8.5, Y además sus ingresos familiares mensuales (columna D) son menores a $150.000. En caso de fallar cualquiera de los dos, debe figurar <strong>"RECHAZADA"</strong>.</li>
         </ol>
      `,
      resoluciones: [
         "Fórmula para Beca en E4 (copiar abajo): =SI(Y(C4>=8,5; D4<150000); \"OTORGADA\"; \"RECHAZADA\")"
      ],
      video: "https://www.youtube.com/embed/Y-7E6_Iof2c",
      tip: "¡No introduzcas la función SI dentro de la función Y! Un error muy común en exámenes es escribir `=SI(Y(SI(C4>=8,5)...))`. Recordá que la función Y (o la función O) solo debe albergar comparaciones puras separadas por punto y coma. El SI va por fuera."
   },

   16: {
      titulo: "Clase 16 - Función CONTAR.SI y Auditoría de Reportes",
      teoria: `
         <h2>16.1 Conteo Condicional de Datos</h2>
         <p>Hasta el momento, conocemos funciones que nos permiten contar celdas de forma indiscriminada (como <code>CONTAR</code> o <code>CONTARA</code>). Sin embargo, en auditorías y control de inventarios, necesitamos contar de manera selectiva: por ejemplo, saber cuántos productos no tienen stock, cuántas facturas están vencidas, o cuántas máquinas fallaron.</p>
         <p>Para esto, Microsoft Excel incorpora la potente función <strong>CONTAR.SI</strong>, la cual analiza un conjunto de celdas y contabiliza únicamente aquellas que coinciden con una condición establecida.</p>
         
         <h2>16.2 Sintaxis Oficial de CONTAR.SI</h2>
         <p>La estructura requiere exactamente de dos argumentos:</p>
         <p><code>=CONTAR.SI(Rango; Criterio)</code></p>
         <ul>
            <li><strong>Rango:</strong> El bloque continuo de celdas que deseamos auditar (ejemplo: el historial de asistencia <code>B4:F4</code>).</li>
            <li><strong>Criterio:</strong> La condición de búsqueda que deben cumplir las celdas para ser contadas. Este criterio puede ser un número directo (ej: <code>0</code>), un texto literal (ej: <code>"OK"</code>), o una comparación lógica con operadores matemáticos (ej: <code>"&gt;=3"</code>).</li>
         </ul>
      `,
      practica: `
         <h3>Consignas de Práctica - Ejercicio 16 (FábricaEmbalajes.xlsx)</h3>
         <p>Trabajando sobre el registro semanal de inyectores de la fábrica de embalajes, aplicá lógica de conteo condicional:</p>
         <ol>
            <li>En la columna <strong>Días con fallas</strong> (Celda G4): Utilizá la función <code>CONTAR.SI</code> para contabilizar cuántas veces falló el inyector durante la semana (cada falla se registra en la planilla con el número <code>0</code>).</li>
            <li>En la columna <strong>Diagnóstico</strong> (Celda I4): Si una máquina falló 3 o más veces dentro de la semana (valor en G4), debés emitir de forma automática la alerta <strong>"Requiere reparación"</strong>. Si falló menos de 3 veces, la celda debe quedar vacía (representado con comillas vacías <code>""</code>).</li>
         </ol>
      `,
      resoluciones: [
         "1. Fórmula para Días con fallas en G4 (arrastrar abajo): =CONTAR.SI(B4:F4; 0)",
         "2. Fórmula para Diagnóstico en I4 (arrastrar abajo): =SI(G4>=3; \"Requiere reparación\"; \"\")"
      ],
      video: "https://www.youtube.com/embed/SshZHeqN4e8",
      tip: "¡Mucha atención al uso de comillas en los criterios de CONTAR.SI! Si tu condición de búsqueda es un número simple o directo (ej: 0), no lleva comillas. Pero si tu condición involucra operadores lógicos comparativos (como `\">=3\"`), debés envolverla obligatoriamente entre comillas dobles."
   }
};

// --- LÓGICA DE CONTROL E INTERACCION DE LA WEB ---

// Array para registrar el progreso del alumno (clases vistas)
let clasesVistas = new Set();

function mostrarClase(numeroClase) {
   const clase = clases[numeroClase];
   const contenedor = document.getElementById("contenidoClase");

   if (!clase) {
      contenedor.innerHTML = `
         <h2>Clase en Desarrollo</h2>
         <p>El contenido didáctico de la Clase ${numeroClase} estará disponible próximamente en la plataforma educativa.</p>
      `;
      return;
   }

   // Generamos el HTML de las resoluciones usando los estilos exactos de tu CSS (.mostrarResolucion y .resolucion)
   let htmlResoluciones = "";
   if (clase.resoluciones && clase.resoluciones.length > 0) {
      htmlResoluciones = `
         <button class="mostrarResolucion" onclick="alternarResolucion()">👁️ Ver Resoluciones Ocultas</button>
         <div id="cajaResolucion" class="resolucion">
            <h4 style="margin-bottom: 10px; color: #217346;">✔ Soluciones de las Fórmulas:</h4>
            <ul style="list-style: square; padding-left: 20px;">
               ${clase.resoluciones.map(res => `<li style="margin-bottom: 8px;">${res}</li>`).join('')}
            </ul>
         </div>
      `;
   }

   // Inyectar dinámicamente todo el contenido formateado y el reproductor de video
   contenedor.innerHTML = `
      <h2>${clase.titulo}</h2>
      
      <div class="seccion-teoria">
         ${clase.teoria}
      </div>

      <div class="seccion-practica" style="background: #fafafa; border: 1px solid #eef0f2; padding: 25px; border-radius: 12px; margin-top: 25px;">
         <h3 style="margin-top:0px; border-bottom: 2px solid #217346; padding-bottom: 8px;">📝 Ejercicios Prácticos de la Clase</h3>
         ${clase.practica}
         ${htmlResoluciones}
      </div>

      <div class="seccion-video" style="margin-top: 30px;">
         <h3>🎥 Video Clase Explicativa</h3>
         <div class="video-container" style="position: relative; padding-bottom: 56.25%; height: 0; overflow: hidden; max-width: 100%; background: #000; border-radius: 12px; margin-top: 15px; box-shadow: 0 4px 15px rgba(0,0,0,0.15);">
            <iframe src="${clase.video}" style="position: absolute; top: 0; left: 0; width: 100%; height: 100%; border: 0;" allowfullscreen></iframe>
         </div>
      </div>

      <div class="seccion-tip" style="background: #fffbeb; border-left: 5px solid #f59e0b; padding: 20px; border-radius: 8px; margin-top: 30px; box-shadow: 0 2px 8px rgba(245, 158, 11, 0.1);">
         <strong style="color: #b45309; font-size: 17px;">💡 Consejo de Oro / Curiosidad:</strong>
         <p style="margin: 8px 0 0 0; color: #78350f; text-align: left; line-height: 1.6;">${clase.tip}</p>
      </div>
   `;

   // Guardar en el set de clases vistas y actualizar el progreso de la barra
   clasesVistas.add(numeroClase);
   actualizarProgreso();

   // Marcar visualmente el botón seleccionado en el menú de clases con el verde de Excel
   const botones = document.querySelectorAll("#menuClases button");
   botones.forEach((btn, index) => {
      if (index + 1 === numeroClase) {
         btn.style.background = "#217346";
         btn.style.color = "white";
         btn.style.fontWeight = "bold";
      } else {
         btn.style.background = "";
         btn.style.color = "";
         btn.style.fontWeight = "";
      }
   });
}

// Función interactiva para alternar la visibilidad de tus resoluciones ocultas
function alternarResolucion() {
   const caja = document.getElementById("cajaResolucion");
   const boton = document.querySelector(".mostrarResolucion");
   if (caja) {
      if (caja.style.display === "block") {
         caja.style.display = "none";
         boton.innerText = "👁️ Ver Resoluciones Ocultas";
      } else {
         caja.style.display = "block";
         caja.style.background = document.body.classList.contains("oscuro") ? "#38493d" : "#eef8f1";
         boton.innerText = "👁️ Ocultar Resoluciones";
      }
   }
}

function actualizarProgreso() {
   const totalClases = 16;
   const totalVistas = clasesVistas.size;
   const porcentaje = (totalVistas / totalClases) * 100;

   // Actualizar elementos visuales en el DOM
   const barra = document.getElementById("barraProgreso");
   const texto = document.getElementById("textoProgreso");

   if (barra && texto) {
      barra.style.width = `${porcentaje}%`;
      texto.innerText = `${totalVistas} / ${totalClases} clases vistas`;
   }
}

// --- INTERACCIONES COMPLEMENTARIAS ---

// Botón Modo Oscuro corregido para usar la clase .oscuro de tu CSS
const botonModoOscuro = document.getElementById("modoOscuro");
if (botonModoOscuro) {
   botonModoOscuro.addEventListener("click", () => {
      document.body.classList.toggle("oscuro");
      if (document.body.classList.contains("oscuro")) {
         botonModoOscuro.innerText = "☀️ Modo claro";
      } else {
         botonModoOscuro.innerText = "🌙 Modo oscuro";
      }
   });
}

// Botón Volver Arriba
const botonVolverArriba = document.getElementById("volverArriba");
if (botonVolverArriba) {
   // Ocultar por defecto al iniciar la carga
   botonVolverArriba.style.display = "none";

   window.addEventListener("scroll", () => {
      if (window.scrollY > 300) {
         botonVolverArriba.style.display = "block";
      } else {
         botonVolverArriba.style.display = "none";
      }
   });

   botonVolverArriba.addEventListener("click", () => {
      window.scrollTo({ top: 0, behavior: 'smooth' });
   });
}