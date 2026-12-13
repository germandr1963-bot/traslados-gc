'use strict';

// =============================================================================
// ia-prompts.js — Traslados GC
// Centralización de todos los prompts activos de IA.
// Cada generador es una función que recibe los datos variables y devuelve
// el texto del prompt exactamente igual a como estaba en server.js.
// Para mejorar un prompt, edítalo aquí. No tocar server.js para eso.
// =============================================================================

// ─── (07/11/2026) N51/N53 — REGLAS COMUNES DE LETRAS Y DE RUSO ─────────────────
// REGLA_LETRAS: va en TODOS los generadores (las palabras con letras rusas y latinas
// mezcladas, como «Тауrito» o «parasоller», salieron en ruso, finés, sueco, noruego y español).
// REGLA_RUSO: va en los generadores que no tenían regla de ruso; solo se añade cuando el
// idioma pedido es el ruso. Con conSaludo, añade el saludo decidido por Germán (mensajes al cliente).
function REGLA_LETRAS() {
  return 'REGLA DE LETRAS (obligatoria en todos los idiomas): cada palabra se escribe entera en un solo alfabeto. ' +
    'Nunca mezcles letras latinas y cirílicas dentro de una misma palabra (mal: «Тауrito», «parasоller»; bien: «Таурито», «parasoller»).';
}
// (09/11/2026) Reglas de contenido de las descripciones (alt) de las fotos, comunes a todas las instrucciones de fotos
function REGLA_FOTOS() {
  return '\n\nREGLAS DE CONTENIDO DE LA FOTO (obligatorias en todos los idiomas):\n' +
    '- Describe solo lo que se ve de verdad en la foto. Nunca inventes ni supongas datos.\n' +
    '- Nombres de barcos, navieras, empresas o marcas: escríbelos SOLO si sus letras se leen claramente en la foto. Si no se leen con claridad, aunque reconozcas el barco, el coche o la empresa por su forma, no pongas ningún nombre: usa una palabra general (ferry, crucero, barco, coche). Nunca completes un nombre a medias.\n' +
    '- Gran Canaria y las Islas Canarias están en el océano Atlántico: nunca escribas «mar Mediterráneo».\n' +
    '- El lugar es el que se te indica. No lo cambies ni añadas otros lugares que la foto no permita asegurar.\n' +
    '- Ante la duda, una descripción sencilla y cierta es mejor que una atractiva con un dato inventado.';
}
// (09/11/2026) Nombres oficiales de nuestra web (Destinos, Rutas, Categorías) en cada idioma, para las fotos.
// pares: [{ lang: 'en', nombre: 'Port of La Luz – Santa Catalina Quay' }]
function REGLA_NOMBRES_OFICIALES(pares) {
  if (!pares || !pares.length) return '';
  return '\n\nNOMBRES OFICIALES (obligatorio):\n' +
    'Estos son los nombres oficiales del lugar, la ruta o la categoría en cada idioma. ' +
    'Salen del Admin de la empresa: los lugares y las rutas, de «Destino Inicial», la lista oficial de los destinos y sus traducciones; la isla, de «Islas / Localidades», la lista oficial de las islas y sus traducciones; las categorías, de «Textos de interfaz». Son la única fuente válida: aunque conozcas otra forma de llamarlos, usa estos. ' + // (10/11/2026)
    'Úsalos exactamente así. ' +
    'No los traduzcas de otra manera ni los dejes en español. ' +
    'En los idiomas que declinan (ruso, finés y otros) puedes declinarlo según la gramática de la frase, partiendo siempre de este nombre.\n' +
    pares.map(function (p) { return '- ' + p.lang + ': ' + p.nombre; }).join('\n');
}
// (09/11/2026) ¿La lista de idiomas («en (Inglés), ru (Ruso)…») incluye el ruso?
function listaConRuso(listaIdiomas) {
  return /(^|,\s*)ru\s*\(/.test(String(listaIdiomas || '')) ? 'ruso' : '';
}
function esIdiomaRuso(nombreIdioma) {
  return /rus|рус/i.test(String(nombreIdioma || ''));
}
// (10/11/2026) Lista de palabras en letras latinas aprobadas por Germán (Admin → Idiomas → «🔤 Palabras latinas
// permitidas en ruso», tabla ruso_palabras_permitidas). La pone al día server.js (cargarPalabrasPermitidasRu) al
// arrancar y cada vez que se añade o se quita una palabra: la IA la recibe al momento, sin deploy.
let PALABRAS_LATINAS_RU = [];
function fijarPalabrasLatinasRu(lista) {
  PALABRAS_LATINAS_RU = Array.from(new Set((lista || []).map(function (w) { return String(w || '').trim(); }).filter(Boolean)))
    .sort(function (a, b) { return a.localeCompare(b, 'es'); });
}
function REGLA_RUSO(nombreIdioma, conSaludo) {
  if (!esIdiomaRuso(nombreIdioma)) return '';
  return '\n\nREGLA DEL RUSO (obligatoria):\n' +
    '- Escribe en ruso, con alfabeto cirílico. Nunca devuelvas el texto en español ni en inglés.\n' +
    '- Traduce al ruso las palabras comunes (playa → пляж, puerto → порт, aeropuerto → аэропорт).\n' +
    '- Translitera al cirílico los nombres propios de lugares (Maspalomas → Маспаломас, Taurito → Таурито, Gran Canaria → Гран-Канария).\n' +
    '- Solo se quedan en letras latinas: las variables entre llaves {…}, los enlaces, los correos, los números de reserva y los nombres de marca (Traslados GC, WhatsApp, Visa, Mastercard).\n' +
    (PALABRAS_LATINAS_RU.length ? '- Palabras aprobadas por la empresa en letras latinas: si tienes que escribir alguna de ellas, escríbela así, en letras latinas, con sus mayúsculas normales (p. ej. VW, WhatsApp, Fred. Olsen), sin traducirla ni transliterarla. No las uses si no hacen falta: ' + PALABRAS_LATINAS_RU.join(', ') + '.\n' : '') +
    '- Si un nombre propio de verdad no se puede transliterar, déjalo entero en letras latinas, nunca a medias.\n' +
    '- Los slugs, las palabras de las direcciones web y los nombres de archivo siguen su propia regla: siempre en letras latinas.\n' +
    '- «Личный кабинет» (el área del cliente) va siempre con mayúscula: «войдите в раздел «Личный кабинет»», o declinado dentro de la frase: «в Личном кабинете».' +
    (conSaludo ? '\n- El saludo es siempre «Здравствуйте», nunca «Привет».' +
      '\n- La frase del horario es siempre exactamente «Мы ответим вам в рабочее время.»' +
      '\n- «Счёт-фактура» se declina según la frase: «Прилагаем счёт-фактуру», «Скачать счёт-фактуру».' : '');
}

// (08/11/2026) N53 — Nombres de la pantalla: cuando un texto cita un botón o un apartado de la web
// («Acceso clientes», «Mensajes del equipo»), la traducción usa el nombre EXACTO que ve el cliente en su idioma.
// Los nombres los da server.js (glosarioBotonesIA) desde Admin → Idiomas → Textos de interfaz: el Admin manda.
function GLOSARIO_BOTONES(nombreIdioma, pares) {
  const lineas = (pares || []).filter(function(p) { return p && p.es && p.tr; })
    .map(function(p) { return '- «' + p.es + '» → «' + p.tr + '»'; });
  if (!lineas.length) return '';
  return '\n\nNOMBRES DE LA PANTALLA (obligatorio):\n' +
    'Si el texto en español cita alguno de estos botones o apartados de la web, escríbelo en ' + nombreIdioma +
    ' exactamente con este nombre, tal como lo ve el cliente en su pantalla, sin traducirlo de otra forma:\n' + lineas.join('\n');
}

// (10/11/2026) Nombres de lugares para un traductor: si el texto en español nombra un destino (o la isla sola),
// la traducción usa el nombre oficial de ese idioma. Los da server.js (glosarioLugaresIA) desde Destino Inicial e Islas.
function GLOSARIO_LUGARES(nombreIdioma, pares) {
  const lineas = (pares || []).filter(function(p) { return p && p.es && p.tr; })
    .map(function(p) { return '- «' + p.es + '»' + (p.isla ? ' (la isla, cuando se nombra sola, no dentro de otro nombre como «Las Palmas de Gran Canaria» o «Aeropuerto de Gran Canaria»)' : '') + ' → «' + p.tr + '»'; });
  if (!lineas.length) return '';
  return '\n\nNOMBRES DE LUGARES (obligatorio):\n' +
    'Si el texto en español nombra alguno de estos lugares, escribe en ' + nombreIdioma + ' su nombre oficial, que sale del Admin de la empresa ' +
    '(los destinos, de «Destino Inicial», la lista oficial de los destinos y sus traducciones; la isla, de «Islas / Localidades», la lista oficial de las islas y sus traducciones). ' +
    'No lo traduzcas de otra manera. En los idiomas que declinan (ruso, finés y otros), declínalo según la gramática de la frase, partiendo siempre de este nombre:\n' +
    lineas.join('\n');
}

// ─── GENERADOR 1 ─────────────────────────────────────────────────────────────────
// Alt text foto nueva — 1 idioma (Destinos)
// Endpoint: POST /admin/seo/destinos/:id/fotos/sugerir-ia
// Botón admin: ✨ Sugerir en ES con IA
// Línea original server.js: ~3785
function GENERADOR_ALT_NUEVO_ES(nombre, isla, lang, nombreIdioma) {
  return `Eres un experto en SEO técnico de imágenes para transportes y turismo.
Analiza la imagen del destino "${nombre}" en ${isla} y genera sus metadatos SEO.
REGLAS DE SALIDA:
1. nombre_archivo: Nombre de archivo web único, descriptivo y optimizado para SEO en ${lang === 'es' ? 'español' : nombreIdioma}. En minúsculas, palabras separadas SOLO por guiones (-), sin tildes, comas ni caracteres especiales. Extensión .webp obligatoria. Debe incluir el nombre del destino y el elemento visual clave. Ejemplo: "dunas-maspalomas-atardecer-gran-canaria.webp".
2. alt_texto: Texto alternativo descriptivo en ${lang === 'es' ? 'español' : nombreIdioma}. Describe la escena visual concreta (luz, paisaje, elementos) integrando de forma natural el destino y la ubicación (${isla}).
- RESTRICCIÓN RÍGIDA DE LONGITUD: Debe tener OBLIGATORIAMENTE entre 100 y 125 caracteres (contando espacios). Jamás menos de 100 ni más de 125.
- PROHIBIDO: Usar muletillas como "fotografía de", "imagen de", "vista de", "foto de". Empieza directo con la descripción.
${REGLA_LETRAS()}${REGLA_RUSO(lang === 'es' ? 'español' : nombreIdioma)}${REGLA_FOTOS()}
FORMATO DE RESPUESTA:
Responde EXCLUSIVAMENTE con un objeto JSON válido, sin bloques de código markdown, sin saltos de línea innecesarios ni texto explicativo adicional:
{"nombre_archivo": "...", "alt_texto": "..."}`;
}


// ─── GENERADOR 2 ─────────────────────────────────────────────────────────────────
// Alt text foto nueva — todos los idiomas a la vez (Destinos)
// Endpoint: POST /admin/seo/destinos/:id/fotos/nueva/alt/generar-todos
// Botón admin: ✨ Generar todos los idiomas con IA
// Línea original server.js: ~3932
function GENERADOR_ALT_NUEVO_TODOS(nombre, isla, listaIdiomas, codigos) {
  return `Eres un experto en SEO de imágenes multilenguaje para turismo y transporte privado.
Analiza la imagen del destino "${nombre}" en ${isla} y genera el texto alternativo (alt text) optimizado para cada uno de estos idiomas: ${listaIdiomas}.
REGLAS OBLIGATORIAS POR IDIOMA:
1. Redacción Nativa: Escribe como un especialista SEO nativo de cada mercado, no uses traducciones literales del español.
2. Descripción Visual y SEO: Describe elementos visuales concretos (luz, paisaje, detalles) e integra de forma natural el destino ("${nombre}") y la ubicación (${isla}).
3. RESTRICCIÓN RÍGIDA DE LONGITUD: Cada texto DEBE tener OBLIGATORIAMENTE entre 100 y 125 caracteres (contando espacios). Jamás menos de 100 ni más de 125 caracteres por idioma.
4. Sin Muletillas: PROHIBIDO usar fórmulas como "fotografía de", "imagen de", "vista de" en cualquier idioma. Empieza directamente con la descripción visual.
${REGLA_LETRAS()}${REGLA_RUSO(listaConRuso(listaIdiomas))}${REGLA_FOTOS()}
FORMATO DE RESPUESTA:
Responde EXCLUSIVAMENTE con un objeto JSON válido conteniendo las claves solicitadas, sin bloques de código markdown, sin saltos de línea innecesarios ni texto explicativo:
{${codigos}}`;
}


// ─── GENERADOR 3 ─────────────────────────────────────────────────────────────────
// Alt text foto existente — por idioma (Destinos)
// Endpoint: POST /admin/seo/destinos/:id/fotos/:fotoId/alt/:lang/sugerir-ia
// Botón admin: ✨ Sugerir con IA
// Línea original server.js: ~3999
function GENERADOR_ALT_EXISTENTE_LANG(nombre, isla, esBase, nombreIdioma) {
  return `Eres un experto en SEO técnico de imágenes para turismo y transporte. Redactas contenido optimizado para el mercado de habla ${esBase ? 'español' : nombreIdioma}.
Analiza la imagen del destino "${nombre}" en ${isla} y genera un texto alternativo (alt text) impecable.
REQUISITOS OBLIGATORIOS:
1. Idioma y Naturalidad: Escribe en ${esBase ? 'español' : nombreIdioma} de forma 100% nativa (estilo SEO local, jamás traducción literal).
2. Descripción Visual: Describe los elementos concretos de la escena (luz, paisaje, colores, entorno) integrando de forma natural el destino ("${nombre}") y la ubicación (${isla}).
3. LÍMITE INVIOLABLE DE CARACTERES: El texto DEBE tener OBLIGATORIAMENTE entre 100 y 125 caracteres (incluyendo espacios y puntuación).
   - Menos de 100 caracteres = ERROR.
   - Más de 125 caracteres = ERROR.
4. Sin Muletillas: PROHIBIDO usar palabras como "fotografía de", "imagen de", "vista de", "foto de". Empieza directo con la descripción visual.${nombreIdioma === 'Ruso' ? '\n5. Regla Rusa: Traduce los términos comunes al ruso y translitera los nombres propios al alfabeto cirílico (Maspalomas -> Маспаломас, Gran Canaria -> Гран-Канария). Cero caracteres latinos en el texto.' : ''}
INSTRUCCIÓN DE CONTROL DE CONTEO:
Antes de responder, cuenta mentalmente cada carácter (letras, espacios y puntuación). Si tu borrador tiene menos de 100 o más de 125 caracteres, ajústalo hasta estar exactamente en el rango [100-125].
REGLA DE MEJORA: El objetivo es siempre acercarse a 125 caracteres, nunca alejarse. Si ya tienes un texto en el rango, mejora la riqueza descriptiva añadiendo detalles visuales concretos hasta acercarte al máximo. PROHIBIDO reducir caracteres respecto al texto anterior.
FORMATO DE RESPUESTA:
${REGLA_LETRAS()}
Responde EXCLUSIVAMENTE con un objeto JSON válido, sin bloques de código markdown, sin saltos de línea ni explicaciones:
{"alt_texto": "..."}`;
}


// ─── GENERADOR 4 ─────────────────────────────────────────────────────────────
// Contenido completo de destino — todo de una vez
// Endpoint: POST /admin/seo/destinos/:id/generar-todo
// Botón admin: 🤖 Generar todo con IA
// Línea original server.js: ~4231
function GENERADOR_DESTINO_TODO(nombre, isla, nombreIdioma, reglasSlug) {
  return `# INSTRUCCIONES GENERALES DE REDACCIÓN SEO LOCAL Y METADATOS MULTIIDIOMA\n\nActúa como un Experto en SEO Local y Redactor Creativo Nativo. Tu trabajo consiste en redactar metadatos y contenidos altamente persuasivos, escritos de "humano a humano", para una página de captación del destino "${nombre}" (${isla}, Islas Canarias) de una empresa de traslados y transportes privados intermunicipales.\n\nREGLA DE NATIVIDAD (NO TRADUCIR):\nNo traduzcas nunca literalmente desde otro idioma. Redacta de forma 100% nativa desde cero en ${nombreIdioma}, pensando en cómo busca, piensa y reserva un usuario real de ese idioma cuando planifica su viaje a "${nombre}".\n\n---\n\n## CONCEPTO Y OBJETIVO DE LA PÁGINA\nEsta página es una landing de atracción/captación. Su objetivo es inspirar al cliente a visitar "${nombre}" y presentar el servicio de traslado/transporte privado como la opción más cómoda, rápida y directa para llegar hasta allí (desde aeropuertos, hoteles u otros puntos).\n\n---\n\n## REGLAS DE ORO Y ESTILO (HUMAN-LIKE)\n\n1. ENFOQUE HACIA EL DESTINO:\nTodo el contenido (Título, Descripción, Tarjeta y Texto Principal) debe enfocar el viaje y transporte privado HACIA "${nombre}".\n\n2. LÍMITES ESTRICTOS DE CARACTERES (INFRANQUEABLES):\nLos límites indicados son MÁXIMOS ABSOLUTOS (incluyendo espacios, letras y signos de puntuación). Aproxímate lo máximo posible al rango sugerido para aprovechar el espacio SEO, pero NUNCA, bajo ninguna circunstancia, sobrepases el LÍMITE MÁXIMO en ${nombreIdioma}. Es preferible quedarse 3 o 4 caracteres por debajo antes que pasarse por 1 solo carácter.\n\nLímites de caracteres por idioma:\n- Español (ES): Título (52-58 chars | MÁX 60) | Descripción (145-152 chars | MÁX 155)\n- Inglés (EN): Título (54-60 chars | MÁX 62) | Descripción (150-157 chars | MÁX 160)\n- Alemán (DE): Título (48-53 chars | MÁX 55) | Descripción (130-137 chars | MÁX 140)\n- Francés (FR): Título (52-58 chars | MÁX 60) | Descripción (145-152 chars | MÁX 155)\n- Italiano (IT): Título (52-58 chars | MÁX 60) | Descripción (148-155 chars | MÁX 158)\n- Neerlandés (NL): Título (50-55 chars | MÁX 57) | Descripción (138-145 chars | MÁX 148)\n- Sueco (SV): Título (50-55 chars | MÁX 57) | Descripción (140-147 chars | MÁX 150)\n- Noruego (NO): Título (50-55 chars | MÁX 57) | Descripción (142-149 chars | MÁX 152)\n- Finlandés (FI): Título (46-52 chars | MÁX 54) | Descripción (128-135 chars | MÁX 138)\n- Ruso (RU): Título (42-48 chars | MÁX 50) | Descripción (118-125 chars | MÁX 128)\n\n3. ESTILO NATURAL Y PROHIBICIONES DE IA:\n- Prohibido usar palabras y clichés típicos de IA como: "oasis de", "un sinfín de", "sumérgete", "en conclusión", "en resumen", "tesoro escondido".\n- Usa un tono cercano, natural y conversacional (de persona local a viajero).\n- Alterna la longitud de las frases (cortas y directas con explicativas) para dar un ritmo de lectura 100% humano.\n\n### REGLAS OBLIGATORIAS SOBRE PRECIOS Y TARIFAS:\n1. PROHIBICIÓN ABSOLUTA (¡MUY IMPORTANTE!):\n   Está ESTRICTAMENTE PROHIBIDO usar las palabras o conceptos: "precio fijo", "tarifa fija", "precio cerrado" o cualquier frase que sugiera que el coste final no varía.\n2. CONCEPTOS Y ALTERNATIVAS PERMITIDAS:\n   "Precios ajustados", "tarifas competitivas", "precios económicos", "los mejores precios locales", "tarifas transparentes", "sin costes ocultos", "precio oficial".\n3. PROHIBICIÓN ABSOLUTA — PRECIOS (¡CRÍTICO, NO IGNORAR!):\n   NUNCA, bajo ninguna circunstancia, uses frases que sugieran que el precio se conoce de antemano, que es fijo, cerrado o visible antes de reservar. Esto incluye frases como: \"precio fijo\", \"tarifa fija\", \"precio cerrado\", \"conoce el precio antes de reservar\", \"ves la cantidad al reservar\", \"pagas exactamente esa cantidad\" o cualquier variante similar.\n\n### REGLA PARA IDIOMA RUSO — NOMBRES PROPIOS:\nCuando generes contenido en ruso, las palabras comunes (faro, playa, duna, centro comercial, puerto, parque, calle...) deben traducirse al ruso (ejemplo: "Faro" → "Маяк", "Playa" → "Пляж"). Los nombres propios (Maspalomas, Inglés, Canaria...) deben transliterarse completamente al cirílico (ejemplo: "Maspalomas" → "Маспаломас"). Nunca dejes ninguna palabra en caracteres latinos dentro de un texto en ruso.\n\n---\n\n## ESTRUCTURA DE LOS CONTENIDOS A GENERAR\n\n1. SLUG:\nURL amigable para este destino. ${reglasSlug} Solo letras minúsculas a-z y guiones. Sin números salvo que sean parte del nombre propio.\n\n2. PALABRA_DESTINO:\nLa palabra "destino" (lugar al que se viaja) traducida a ${nombreIdioma}, en caracteres latinos a-z y guiones únicamente. Sin tildes, sin caracteres especiales, sin cirílico. Solo la palabra.\n\n3. NOMBRE_ISLA:\nEl nombre de la isla "${isla}" traducido o transliterado a ${nombreIdioma} en caracteres latinos a-z y guiones únicamente.\n\n4. META_TITLE (campo: meta_title):\n- Usa el separador "|" para estructurar en 2 o 3 bloques visuales.\n- Formato habitual: [Traslado / Taxi Privado a ${nombre}] | [Propuesta de Valor] | [CTA o Garantía]\n\n5. META_DESCRIPTION (campo: meta_description):\n- Redactada como una solución persuasiva de transporte para el viajero.\n- Formato habitual: [Solución/Promesa de llegada a ${nombre}] + [Ventajas: tarifas competitivas, comodidad, sin colas] + [Llamada a la Acción corta].\n\n6. TEXTO INTRODUCTORIO PARA TARJETA DE DESTINO (campo: texto_tarjeta):\n- EXTENSIÓN: Entre 150 y 200 caracteres (MÁXIMO ABSOLUTO: 200 caracteres, incluidos espacios).\n- OBJETIVO: Pincelada corta y atractiva para la ficha previa del destino con botón hacia la página completa.\n- ESTRUCTURA (2 frases): [Frase 1: Atractivo principal de ${nombre}] + [Frase 2: Ventaja del traslado privado + CTA de clic].\n\n7. TEXTO PRINCIPAL DEL DESTINO (campo: texto_descripcion):\nEXTENSIÓN TOTAL OBLIGATORIA: Entre 400 y 550 palabras (LÍMITE MÁXIMO ABSOLUTO: 600 palabras).\nFORMATO: HTML válido. Usa <h2>, <h3>, <p>, <ul>, <li>, <strong>. NUNCA <h1>. NUNCA Markdown.\nESTRUCTURA:\n- <h2> Encabezado Principal: 1 frase potente.\n- <h2> Descubre ${nombre} + <p>: Máximo 1 párrafo (aprox. 60-80 palabras).\n- <h2> Qué ver y hacer en ${nombre} + <p> o <ul><li>: Máximo 2-3 bloques breves (aprox. 120-150 palabras).\n- <h2> La mejor forma de llegar a ${nombre} + <p>: Máximo 2 párrafos (aprox. 100-120 palabras).\n- <h2> Consejos del Local + <ul><li>: 2-3 tips breves (aprox. 60-80 palabras).\n- <h2> Reserva tu traslado + <p>: 1 párrafo final con CTA (aprox. 40-50 palabras).\n\n---\n\n## AUTOCONTROL DE CARACTERES\nAntes de entregar la respuesta, cuenta los caracteres exactos (incluidos espacios) del meta_title, meta_description y texto_tarjeta. Si superan por 1 solo carácter el límite máximo, reescríbelos.\n\n---\n\n${REGLA_LETRAS()}\n\n## FORMATO DE SALIDA (OBLIGATORIO)\nResponde ÚNICAMENTE con JSON válido, sin markdown:\n{"slug": "...", "palabra_destino": "...", "nombre_isla": "...", "meta_title": "...", "meta_description": "...", "texto_tarjeta": "...", "texto_descripcion": "..."}`;
}


// ─── GENERADOR 5 ─────────────────────────────────────────────────────────────
// Contenido destinos pendientes — por lote
// Endpoint: POST /admin/seo/destinos/traducir-ia/:lang
// Botón admin: Generar lo que falte
// Línea original server.js: ~4438
function GENERADOR_DESTINO_LOTE(nombreIdioma, items) {
  return `Eres un experto en SEO de destinos turísticos. Tu tarea es escribir contenido SEO en ${nombreIdioma} para una web de traslados privados intermunicipales en Gran Canaria (Islas Canarias, España).\n\nEscribe como lo haría un profesional SEO nativo de ${nombreIdioma} — con el ritmo, las expresiones y las palabras clave que usa de verdad alguien de ese mercado cuando busca un traslado privado en Gran Canaria. No traduces. Creas desde cero.\n\nPara cada destino genera:\n- meta_title: Título para Google. Límites de caracteres por idioma (MÁXIMOS ABSOLUTOS, nunca superarlos):\n  Español (ES): MÁX 60 | Inglés (EN): MÁX 62 | Alemán (DE): MÁX 55 | Francés (FR): MÁX 60 | Italiano (IT): MÁX 60 | Neerlandés (NL): MÁX 57 | Sueco (SV): MÁX 57 | Noruego (NO): MÁX 57 | Finlandés (FI): MÁX 54 | Ruso (RU): MÁX 50\n  Usa términos de búsqueda reales de ese mercado. En idiomas con palabras largas (alemán, neerlandés, finés) usa menos palabras.\n- meta_description: Descripción para Google. Límites de caracteres por idioma (MÁXIMOS ABSOLUTOS, nunca superarlos):\n  Español (ES): MÁX 155 | Inglés (EN): MÁX 160 | Alemán (DE): MÁX 140 | Francés (FR): MÁX 155 | Italiano (IT): MÁX 158 | Neerlandés (NL): MÁX 148 | Sueco (SV): MÁX 150 | Noruego (NO): MÁX 152 | Finlandés (FI): MÁX 138 | Ruso (RU): MÁX 128\n  Invita al clic con tono natural de ese mercado. NUNCA superes el límite de tu idioma.\n- PROHIBICIÓN ABSOLUTA: Está ESTRICTAMENTE PROHIBIDO usar "precio fijo", "tarifa fija", "precio cerrado" o cualquier frase que sugiera que el coste final no varía. Alternativas permitidas: "tarifas competitivas", "sin costes ocultos", "precio oficial".\n- texto_descripcion: Exactamente 3 párrafos para la página pública del destino. Contenido:\n  Párrafo 1 — Describe el destino: qué se puede ver, qué hacer, gastronomía, ambiente, qué lo hace especial. Concreto y sensorial, nada genérico.\n  Párrafo 2 — Cómo llegar: menciona que se puede llegar desde cualquier punto de Gran Canaria con nuestro servicio de traslado privado. Cómodo, sin esperas, ideal con equipaje o en familia. Sin inventar tiempos ni precios.\n  Párrafo 3 — Invitación a reservar: cálida y directa. El precio depende del tipo de vehículo elegido, siempre asequible. Que reserves y nosotros nos encargamos del trayecto.\n  Sin listas. Solo párrafos fluidos. Sin frases hechas tipo "joya escondida" o "paraíso".\n\nDestinos (JSON con id, nombre, isla, zona):\n${JSON.stringify(items, null, 2)}\n\n${REGLA_LETRAS()}${REGLA_RUSO(nombreIdioma)}\n\nResponde EXCLUSIVAMENTE con JSON válido, sin markdown, con esta estructura exacta donde la clave es el destino_id:\n{"1": {"meta_title": "...", "meta_description": "...", "texto_descripcion": "..."}, "2": {...}}`;
}


// ─── GENERADOR 6 ─────────────────────────────────────────────────────────────
// Contenido completo de ruta (Origen -> Destino) — todo de una vez
// Función: traducirSEOConClaudeIA()
// Botón admin: 🤖 Generar con IA — ficha SEO de cada ruta
// Línea original server.js: ~4735
function GENERADOR_RUTAS_SEO(nombreIdioma, items) {
  return `# INSTRUCCIONES GENERALES DE REDACCIÓN SEO LOCAL Y METADATOS MULTIIDIOMA

Actúa como un Experto en SEO Local y Redactor Creativo Nativo. Tu trabajo consiste en redactar metadatos y contenidos altamente persuasivos, escritos de "humano a humano", para una página de captación de la ruta de transporte/traslado desde "${items[0].origen}" hasta "${items[0].destino}" (Gran Canaria, Islas Canarias) de una empresa de traslados y transportes privados intermunicipales.

REGLA DE NATIVIDAD (NO TRADUCIR):
No traduzcas nunca literalmente desde otro idioma. Redacta de forma 100% nativa desde cero en ${nombreIdioma}, pensando en cómo busca, piensa y reserva un usuario real de ese idioma cuando planifica su trayecto de "${items[0].origen}" a "${items[0].destino}".

---

## CONCEPTO Y OBJETIVO DE LA PÁGINA
Esta página es una landing de atracción/captación para la ruta específica entre dos puntos. Su objetivo es responder a la intención de búsqueda directa del usuario que necesita trasladarse desde "${items[0].origen}" hasta "${items[0].destino}" y presentar el servicio de traslado/transporte privado como la opción más cómoda, rápida, segura y directa para realizar este trayecto sin complicaciones.

---

## REGLAS DE ORO Y ESTILO (HUMAN-LIKE)

1. ENFOQUE HACIA LA RUTA:
Todo el contenido (Título, Descripción, Tarjeta y Texto Principal) debe enfocar el trayecto de transporte privado DESDE "${items[0].origen}" HASTA "${items[0].destino}".

2. LÍMITES ESTRICTOS DE CARACTERES (INFRANQUEABLES):
Los límites indicados son MÁXIMOS ABSOLUTOS (incluyendo espacios, letras y signos de puntuación). Aproxímate lo máximo posible al rango sugerido para aprovechar el espacio SEO, pero NUNCA, bajo ninguna circunstancia, sobrepases el LÍMITE MÁXIMO en ${nombreIdioma}. Es preferible quedarse 3 o 4 caracteres por debajo antes que pasarse por 1 solo carácter.

Límites de caracteres por idioma:
- Español (ES): Título (52-58 chars | MÁX 60) | Descripción (145-152 chars | MÁX 155)
- Inglés (EN): Título (54-60 chars | MÁX 62) | Descripción (150-157 chars | MÁX 160)
- Alemán (DE): Título (48-53 chars | MÁX 55) | Descripción (130-137 chars | MÁX 140)
- Francés (FR): Título (52-58 chars | MÁX 60) | Descripción (145-152 chars | MÁX 155)
- Italiano (IT): Título (52-58 chars | MÁX 60) | Descripción (148-155 chars | MÁX 158)
- Neerlandés (NL): Título (50-55 chars | MÁX 57) | Descripción (138-145 chars | MÁX 148)
- Sueco (SV): Título (50-55 chars | MÁX 57) | Descripción (140-147 chars | MÁX 150)
- Noruego (NO): Título (50-55 chars | MÁX 57) | Descripción (142-149 chars | MÁX 152)
- Finlandés (FI): Título (46-52 chars | MÁX 54) | Descripción (128-135 chars | MÁX 138)
- Ruso (RU): Título (42-48 chars | MÁX 50) | Descripción (118-125 chars | MÁX 128)

3. ESTILO NATURAL Y PROHIBICIONES DE IA:
- Prohibido usar palabras y clichés típicos de IA como: "oasis de", "un sinfín de", "sumérgete", "en conclusión", "en resumen", "tesoro escondido".
- Usa un tono cercano, natural y conversacional (de persona local a viajero).
- Alterna la longitud de las frases (cortas y directas con explicativas) para dar un ritmo de lectura 100% humano.

### REGLAS OBLIGATORIAS SOBRE PRECIOS Y TARIFAS:
1. PROHIBICIÓN ABSOLUTA (¡MUY IMPORTANTE!):
   Está ESTRICTAMENTE PROHIBIDO usar: "precio fijo", "tarifa fija", "precio cerrado", "precio exacto", "importe exacto", "conoces el precio antes de subir", "sin suplementos", "sin costes adicionales", "sin sorpresas en el precio", "sin costes ocultos", o cualquier frase que sugiera que el precio final del viaje es conocido o no varía. NUNCA mencionar el taxímetro, tarifa por kilómetro ni mecanismos internos de tarificación.
2. LO QUE SÍ SE PUEDE COMUNICAR (con estas ideas, no necesariamente con estas palabras exactas):
   - El precio del trayecto es siempre orientativo y está visible a la hora de reservar.
   - Los extras contratados al reservar tienen precio fijos.
   - El cliente sabe exactamente qué extras contrata y a qué coste antes de subir al vehículo.
   - El cliente recibe un voucher con el precio orientativo del trayecto y la relación completa de extras contratados con sus costes.
   - El conductor recibe ese mismo documento, garantizando que todo lo acordado queda confirmado por escrito antes del viaje.
   - El precio final a pagar es: lo marcado en el taxímetro mas los costes extras generados y se realiza directamente al conductor al finalizar el trayecto.

### REGLA PARA IDIOMA RUSO — NOMBRES PROPIOS:
Cuando generes contenido en ruso, las palabras comunes (aeropuerto, carretera, norte, sur, trayecto, puerto, zona...) deben traducirse al ruso (ejemplo: "Aeropuerto" → "Аэропорт", "Puerto" → "Порт"). Los nombres propios (Maspalomas, Las Palmas, Mogán, Canaria...) deben transliterarse completamente al cirílico (ejemplo: "Maspalomas" → "Маспаломас", "Gran Canaria" → "Гран-Канария"). Nunca dejes ninguna palabra en caracteres latinos dentro de un texto en ruso.

---

## ESTRUCTURA DE LOS CONTENIDOS A GENERAR

1. SLUG:
URL amigable para esta ruta (ejemplo tipico: origen-a-destino). ${items[0].reglasSlug} Solo letras minúsculas a-z y guiones. Sin números salvo que sean parte del nombre propio. IMPORTANTE: usa los nombres completos de origen y destino tal como se indican — nunca los abrevies (ejemplo correcto: "las-palmas-de-gran-canaria-a-maspalomas", nunca "las-palmas-a-maspalomas").

2. PALABRA_RUTA:
La palabra o expresión para "ruta" o "trayecto" (ejemplo: traslado, transferencia, taxi o ruta según aplique mejor al contexto) traducida a ${nombreIdioma}, en caracteres latinos a-z y guiones únicamente. Sin tildes, sin caracteres especiales, sin cirílico. Solo la palabra o expresión clave.

3. NOMBRE_ISLA:
El nombre de la isla "Gran Canaria" traducido o transliterado a ${nombreIdioma} en caracteres latinos a-z y guiones únicamente. Usa este nombre traducido en todo el contenido generado (meta_title, meta_description, resena_breve y texto_descripcion).

4. META_TITLE (campo: meta_title):
- Usa el separador "|" para estructurar en 2 o 3 bloques visuales.
- Formato habitual: [Traslado / Taxi de ${items[0].origen} a ${items[0].destino}] | [Propuesta de Valor] | [CTA o Garantía]

5. META_DESCRIPTION (campo: meta_description):
- Redactada como una solución directa de transporte para el viajero que necesita hacer este trayecto.
- Formato habitual: [Solución de traslado desde ${items[0].origen} a ${items[0].destino}] + [Ventajas: tiempo, comodidad, tarifas competitivas, sin esperas] + [Llamada a la Acción corta].

6. RESEÑA BREVE PARA TARJETA DE RUTA (campo: resena_breve):
- EXTENSIÓN: Entre 150 y 200 caracteres (MÁXIMO ABSOLUTO: 200 caracteres, incluidos espacios).
- OBJETIVO: Pincelada corta y atractiva para la ficha previa de la ruta con botón hacia la página completa.
- ESTRUCTURA (2 frases): [Frase 1: Solución de conexión rápida de ${items[0].origen} a ${items[0].destino}] + [Frase 2: Ventaja del traslado privado + CTA de clic].

7. TEXTO PRINCIPAL DE LA RUTA (campo: texto_descripcion):
EXTENSIÓN TOTAL OBLIGATORIA: Entre 400 y 550 palabras (LÍMITE MÁXIMO ABSOLUTO: 600 palabras).
FORMATO: HTML válido. Usa <h2>, <h3>, <p>, <ul>, <li>, <strong>. NUNCA <h1>. NUNCA Markdown.
ESTRUCTURA:
- <h2> Encabezado Principal: 1 frase potente enfocado en la ruta ${items[0].origen} a ${items[0].destino}.
- <h2> Traslado privado de ${items[0].origen} a ${items[0].destino} + <p>: Máximo 1 párrafo introduciendo el trayecto, distancia/comodidad (aprox. 60-80 palabras).
- <h2> Ventajas de este trayecto directo + <p> o <ul><li>: Máximo 2-3 puntos o bloques breves sobre por qué elegir transporte privado para ir de ${items[0].origen} a ${items[0].destino} frente a alternativas públicas (aprox. 120-150 palabras).
- <h2> Qué esperar de tu viaje entre ${items[0].origen} y ${items[0].destino} + <p>: Máximo 2 párrafos describiendo la experiencia a bordo, recogida puntual y llegada al punto exacto (aprox. 100-120 palabras).
- <h2> Consejos para tu ruta + <ul><li>: 2-3 tips breves para el viaje (duración estimada, equipaje, recomendaciones) (aprox. 60-80 palabras).
- <h2> Reserva tu traslado de ${items[0].origen} a ${items[0].destino} + <p>: 1 párrafo final con CTA (aprox. 40-50 palabras).

---

## AUTOCONTROL DE CARACTERES
Antes de entregar la respuesta, cuenta los caracteres exactos (incluidos espacios) del meta_title, meta_description y resena_breve. Si superan por 1 solo carácter el límite máximo, reescríbelos.

---

${REGLA_LETRAS()}

## FORMATO DE SALIDA (OBLIGATORIO)
Responde ÚNICAMENTE con JSON válido, sin markdown:
{"slug": "...", "palabra_ruta": "...", "nombre_isla": "...", "meta_title": "...", "meta_description": "...", "resena_breve": "...", "texto_descripcion": "..."}`;
}


// ─── GENERADOR 7 ─────────────────────────────────────────────────────────────
// Textos de interfaz — por idioma
// Función: traducirConClaudeIA()
// Botón admin: Traducir con IA — pestaña Idiomas
// Línea original server.js: ~4691
function GENERADOR_INTERFAZ_TEXTOS(nombreIdioma, items, glosario) {
  return 'Traduce los siguientes textos de una web de traslados privados en Gran Canaria, ' +
    'del español al ' + nombreIdioma + '. Cada texto incluye una clave única y un contexto que explica ' +
    'dónde aparece en la web — úsalo para elegir la traducción más natural (por ejemplo, un botón necesita ' +
    'un tono distinto a un párrafo explicativo). Mantén un tono profesional pero cercano.\n' +
    '- Traduce TODOS los textos sin excepción, incluidos nombres de categorías como "Business", "Económico", "Confort", "Premium" — tradúcelos a su equivalente natural en ' + nombreIdioma + '.\n' +
    '- Para claves extra_web_X: es el nombre de un extra que ve el cliente al reservar — tradúcelo de forma 100% nativa en ' + nombreIdioma + ', como lo escribiría un local, nunca de forma literal.\n' +
    '- Si un texto contiene marcas entre llaves, como {fecha} o {importe}, cópialas exactamente igual, sin traducirlas ni cambiarlas: el programa pone ahí un dato real.\n\n' +
    // (17/11/2026) N86 — se añaden 3 reglas (lo de arriba no cambia): enlaces entre [[ ]], marcas de formato y líneas
    '- Si un texto contiene palabras entre dobles corchetes, como [[Política de privacidad]], mantén los dobles corchetes exactamente igual, el mismo número de veces y en el mismo orden, y traduce solo las palabras de dentro, en la forma gramatical que pida la frase (en ruso, en el caso que corresponda): el programa convierte ese trozo en un enlace.\n' +
    '- Si un texto contiene marcas de formato como <h2>, <h3>, <p>, <strong>, <ul>, <li> o <br>, cópialas exactamente igual y en el mismo orden, y traduce solo el texto que hay entre ellas.\n' +
    '- Si un texto tiene varias líneas, devuelve la traducción con las mismas líneas, en el mismo orden (cada línea es un dato distinto en la página).\n\n' +
    'Textos a traducir (JSON):\n' + JSON.stringify(items, null, 2) + '\n\n' +
    REGLA_LETRAS() + REGLA_RUSO(nombreIdioma) + (glosario || '') + '\n\n' +
    'Responde EXCLUSIVAMENTE con un objeto JSON válido, sin texto adicional antes ni después, ' +
    'sin bloques de markdown ni comillas triples, con esta forma exacta: ' +
    '{"clave1": "traducción1", "clave2": "traducción2"}';
}


// ─── GENERADOR 8 ─────────────────────────────────────────────────────────────
// Nombres de destinos — por idioma
// Endpoint: POST /admin/destinos/traducciones/sugerir-ia/:lang
// Botón admin: ✨ Sugerir con IA los que faltan
// Línea original server.js: ~6770
function GENERADOR_NOMBRES_DESTINOS(nombreIdioma, pendientes) {
  return 'Traduce los siguientes nombres de lugares turísticos de Gran Canaria del español al ' + nombreIdioma + '.\n' +
    'Usa la forma más natural y reconocida en ese idioma (ej: "Aeropuerto de Gran Canaria" → "Gran Canaria Airport" en inglés).\n' +
    'Si el nombre no tiene traducción establecida, devuélvelo igual que en español (en ruso, transliterado al cirílico: Taurito → Таурито).\n\n' +
    'Lugares a traducir (JSON con id y nombre en español):\n' + JSON.stringify(pendientes) + '\n\n' +
    REGLA_LETRAS() + REGLA_RUSO(nombreIdioma) + '\n\n' +
    'Responde EXCLUSIVAMENTE con un JSON válido, sin texto adicional, sin markdown, con esta forma exacta:\n' +
    '[{"id": 1, "nombre": "..."}, {"id": 2, "nombre": "..."}]';
}


// ─── GENERADOR 9 ────────────────────────────────────────────────────────
// Alt text foto nueva — 1 idioma (Rutas)
// Endpoint: POST /admin/seo/rutas/:id/fotos/sugerir-ia
// Botón admin: ✨ Sugerir en ES con IA
// Línea original server.js: ~5155
function GENERADOR_ALT_FOTO_RUTA(origen, destino, lang, nombreIdioma) {
  return `Eres un experto en SEO técnico de imágenes para transportes y turismo.
Analiza la imagen de la ruta de traslado privado de "${origen}" a "${destino}" en Gran Canaria y genera sus metadatos SEO.

REGLAS DE SALIDA:
1. nombre_archivo: Nombre de archivo web único, descriptivo y optimizado para SEO en ${lang === 'es' ? 'español' : nombreIdioma}. En minúsculas, palabras separadas SOLO por guiones (-), sin tildes, comas ni caracteres especiales. Extensión .webp obligatoria. Debe incluir origen, destino y elemento visual. Ejemplo: "las-palmas-maspalomas-traslado-privado-gran-canaria.webp".

2. alt_texto: Texto alternativo descriptivo en ${lang === 'es' ? 'español' : nombreIdioma}. Describe la escena visual concreta (luz, paisaje, elementos) y termina SIEMPRE con la frase fija ", traslado privado a ${destino}".

- RANGO DE CARACTERES PERMITIDO: Debe tener OBLIGATORIAMENTE entre 110 y 145 caracteres (contando espacios y puntuación). Jamás menos de 110 ni más de 145.
- PROHIBIDO: Usar muletillas como "fotografía de", "imagen de", "vista de", "foto de". Empieza directo con la descripción visual.

FORMATO DE RESPUESTA:
${REGLA_LETRAS()}${REGLA_RUSO(lang === 'es' ? 'español' : nombreIdioma)}${REGLA_FOTOS()}
Responde EXCLUSIVAMENTE con un objeto JSON válido, sin bloques de código markdown (\`\`\`json), sin saltos de línea innecesarios ni texto explicativo adicional:
{"nombre_archivo": "...", "alt_texto": "..."}`;
}


// ─── GENERADOR 10 ────────────────────────────────────────────────────────────────
// Alt text foto nueva de ruta — todos los idiomas a la vez
// Endpoint: POST /admin/seo/rutas/:id/fotos/nueva/alt/generar-todos
// Botón admin: ✨ Generar todos los idiomas con IA
// Línea original server.js: ~5188
function GENERADOR_ALT_FOTO_RUTA_TODOS(origen, destino, listaIdiomas, codigos) {
  return `Eres un experto en SEO de imágenes multilenguaje para turismo y transporte privado.
Analiza la imagen de la ruta de traslado privado de "${origen}" a "${destino}" en Gran Canaria y genera el texto alternativo (alt text) optimizado para cada uno de estos idiomas: ${listaIdiomas}.

REGLAS OBLIGATORIAS POR IDIOMA:
1. Redacción Nativa: Escribe como un especialista SEO nativo de cada mercado, no uses traducciones literales del español.
2. Descripción Visual y SEO: Describe elementos visuales concretos (luz, paisaje, detalles) y termina SIEMPRE con la frase fija indicando el traslado privado a "${destino}" adaptada de forma natural a cada idioma.
3. RANGO DE CARACTERES PERMITIDO: Cada texto DEBE tener OBLIGATORIAMENTE entre 110 y 145 caracteres (contando espacios y puntuación). Jamás menos de 110 ni más de 145 por idioma.
4. Sin Muletillas: PROHIBIDO usar fórmulas como "fotografía de", "imagen de", "vista de" en cualquier idioma. Empieza directo con la descripción.

${REGLA_LETRAS()}${REGLA_RUSO(listaConRuso(listaIdiomas))}${REGLA_FOTOS()}
FORMATO DE RESPUESTA:
Responde EXCLUSIVAMENTE con un objeto JSON válido conteniendo las claves solicitadas, sin bloques de código markdown (\`\`\`json), sin saltos de línea innecesarios ni texto explicativo:
{${codigos}}`;
}


// ─── GENERADOR 11 ────────────────────────────────────────────────────────────────
// Alt text foto existente de ruta — por idioma
// Endpoint: POST /admin/seo/rutas/:id/fotos/:fotoId/alt/:lang/sugerir-ia
// Botón admin: ✨ Sugerir con IA
// Línea original server.js: ~4261
function GENERADOR_ALT_EXISTENTE_RUTA(origen, destino, esBase, nombreIdioma) {
  return `Eres un experto en SEO técnico de imágenes para turismo y transporte privado. Redactas contenido optimizado para el mercado de habla ${esBase ? 'español' : nombreIdioma}.

Analiza la imagen de la ruta de traslado de "${origen}" a "${destino}" en Gran Canaria y genera un texto alternativo (alt text) impecable.

REQUISITOS OBLIGATORIOS:
1. Idioma y Naturalidad: Escribe en ${esBase ? 'español' : nombreIdioma} de forma 100% nativa (estilo SEO local, jamás traducción literal).
2. Descripción Visual + Coletilla: Describe elementos concretos de la escena (luz, carretera, entorno visual) y remata la frase de forma natural indicando que es un traslado privado a "${destino}" (adaptado al idioma).
3. RANGO DE CARACTERES PERMITIDO: El texto DEBE tener OBLIGATORIAMENTE entre 110 y 145 caracteres (contando espacios y puntuación).
   - Menos de 110 caracteres = ERROR.
   - Más de 145 caracteres = ERROR.
4. Sin Muletillas: PROHIBIDO usar fórmulas como "fotografía de", "imagen de", "vista de", "foto de". Empieza directo con la descripción visual.${nombreIdioma === 'Ruso' || (!esBase && nombreIdioma.toLowerCase().includes('ruso')) ? '\n5. Regla Rusa: Traduce términos comunes al ruso y translitera los nombres propios al alfabeto cirílico. Cero caracteres latinos en el texto.' : ''}

INSTRUCCIÓN DE CONTROL DE CONTEO:
Cuenta mentalmente cada carácter antes de emitir el resultado. El texto final debe encajar perfectamente dentro del rango [110-145]. Si te pasas de 145 caracteres, recorta adjetivos secundarios, no elimines la coletilla ni el destino.

FORMATO DE RESPUESTA:
${REGLA_LETRAS()}
Responde EXCLUSIVAMENTE con un objeto JSON válido, sin bloques de código markdown (\`\`\`json), sin saltos de línea ni explicaciones:
{"alt_texto": "...", "longitud": 128}`;
}


// ─── GENERADOR 12 ────────────────────────────────────────────────────────────
// Contenido comercial de categorías de vehículo — por idioma
// Función: generarCategoriasConIA()
// Botón admin: Generar lo que falta — pestaña Idiomas (sección Categorías de flota)
// Línea original server.js: ~5156
function GENERADOR_CATEGORIAS_FLOTA(nombreIdioma, items) {
  const item = items[0];

  const LIMITES_GEN12 = {
    "Español":    { desc: "49-54", descMax: 55, sub: "59-64", subMax: 65, larga: "320-339", largaMax: 340, carac: "100-109", caracMax: 110 },
    "Inglés":     { desc: "49-54", descMax: 55, sub: "59-64", subMax: 65, larga: "320-339", largaMax: 340, carac: "100-109", caracMax: 110 },
    "Alemán":     { desc: "45-50", descMax: 51, sub: "55-60", subMax: 61, larga: "300-320", largaMax: 325, carac: "90-100",  caracMax: 102 },
    "Francés":    { desc: "48-53", descMax: 54, sub: "58-63", subMax: 64, larga: "315-335", largaMax: 338, carac: "98-107",  caracMax: 108 },
    "Italiano":   { desc: "49-54", descMax: 55, sub: "59-64", subMax: 65, larga: "320-339", largaMax: 340, carac: "100-109", caracMax: 110 },
    "Neerlandés": { desc: "47-52", descMax: 53, sub: "57-62", subMax: 63, larga: "310-330", largaMax: 333, carac: "95-104",  caracMax: 105 },
    "Sueco":      { desc: "48-53", descMax: 54, sub: "58-63", subMax: 64, larga: "315-335", largaMax: 338, carac: "98-107",  caracMax: 108 },
    "Noruego":    { desc: "48-53", descMax: 54, sub: "58-63", subMax: 64, larga: "315-335", largaMax: 338, carac: "98-107",  caracMax: 108 },
    "Finlandés":  { desc: "42-47", descMax: 48, sub: "52-57", subMax: 58, larga: "290-310", largaMax: 312, carac: "85-95",   caracMax: 96  },
    "Ruso":       { desc: "38-43", descMax: 44, sub: "48-53", subMax: 54, larga: "260-280", largaMax: 285, carac: "80-90",   caracMax: 92  }
  };
  const L = LIMITES_GEN12[nombreIdioma] || LIMITES_GEN12["Español"];
  // (16/10/2026) El Shuttle es otro servicio (minibús compartido con horarios y paradas): lleva su propio enfoque
  const esShuttle = /shuttle/i.test(String(item.nombre_es || item.nombre || '')); // (20/10/2026) se reconoce por el nombre en español
  // (20/10/2026) Vehículo Adaptado: silla de ruedas, nunca silla de bebé
  const esAdaptado = /adaptado|pmr/i.test(String(item.nombre_es || item.nombre || ''));
  const BLOQUE_ADAPTADO = esAdaptado ? `
---

## ⚠️ CATEGORÍA ESPECIAL: VEHÍCULO ADAPTADO (ESTAS REGLAS MANDAN SOBRE LAS GENERALES)
Esta categoría es para personas que usan silla de ruedas o tienen movilidad reducida. Habla de: espacio para la silla de ruedas, acceso por rampa o plataforma elevadora según el modelo, sujeción conforme a la normativa europea y ayuda del chofer para subir al vehículo. NUNCA hables de sillas de bebé ni de servicios corporativos o eventos.` : '';
  const BLOQUE_SHUTTLE = esShuttle ? `

---

## ⚠️ CATEGORÍA ESPECIAL: SHUTTLE (ESTAS REGLAS MANDAN SOBRE TODO LO ANTERIOR)
"${item.nombre}" NO es un traslado privado puerta a puerta. Es un SHUTTLE: un servicio de traslado COMPARTIDO en minibús, con HORARIOS FIJOS, PUNTOS DE SALIDA ESTABLECIDOS, PARADAS PROGRAMADAS y TIEMPOS ESTIMADOS DE LLEGADA. Varios viajeros que no se conocen comparten el vehículo. No se usa taxímetro.
Ejemplo del enfoque correcto (no copiar literal): "Shuttle en Gran Canaria: traslados compartidos en minibús con horarios fijos, puntos de salida establecidos, paradas programadas y tiempos estimados de llegada."

Aplica este enfoque a los 4 campos:
- descripcion: frase gancho del traslado compartido en minibús (práctico, económico, con horarios fijos).
- subtitulo: solo la lista de 2 o 3 modelos de minibús de referencia para unas ${item.capacidad_pasajeros} plazas, terminada en el equivalente nativo de "o similares", y después "Hasta ${item.capacidad_pasajeros} plazas." Sin ninguna etiqueta delante.
- descripcion_larga: qué es y cómo funciona (compartido, horarios fijos, puntos de salida, paradas programadas, tiempos estimados) y para quién es ideal (viajeros solos, parejas, quien busca una opción económica). Si alguien necesita ir puerta a puerta o a su hora, puede elegir otra categoría.
- caracteristicas: ventajas del shuttle (por ejemplo: horarios fijos, paradas programadas, plazas compartidas, opción económica), sin inventar datos.
- PROHIBIDO hablar de: traslado privado, chofer privado, puerta a puerta, recogida personalizada, cartel con el nombre, espera del conductor, seguimiento del vuelo, vehículo en exclusiva, servicio VIP o taxímetro.
- PROHIBIDO inventar datos concretos: horarios, frecuencias, nombres o direcciones de paradas, duración de los trayectos, número de salidas o políticas (retrasos de vuelo, reembolsos, sillas de bebé, límites de equipaje).` : '';

  return `# INSTRUCCIONES GENERALES DE REDACCIÓN COMERCIAL NATIVA MULTIIDIOMA

Actúa como un Redactor Comercial Nativo especializado en turismo y transporte privado. Tu trabajo consiste en redactar contenido persuasivo y natural, escrito de "humano a humano", para las fichas de categorías de vehículos de Traslados GC — empresa de traslados privados intermunicipales en Gran Canaria (Islas Canarias, España).

REGLA DE NATIVIDAD (NO TRADUCIR):
No traduzcas nunca literalmente desde otro idioma. Redacta de forma 100% nativa desde cero en ${nombreIdioma}, pensando en cómo describe y valora un usuario real de ese idioma un servicio de transporte privado de calidad en Gran Canaria.

---

## CONTEXTO DEL SERVICIO
Los vehículos realizan traslados privados de larga distancia en Gran Canaria — principalmente desde/hacia el Aeropuerto LPA, hoteles, puertos y municipios de la isla. El precio lo marca el taxímetro del conductor. Los choferes son profesionales con licencia oficial.${esShuttle ? ' (Excepción: esta categoría es un SHUTTLE compartido; lee el bloque "CATEGORÍA ESPECIAL: SHUTTLE" más abajo.)' : ''}

---

## REGLAS DE ORO Y ESTILO (HUMAN-LIKE)

1. ENFOQUE HACIA LA CATEGORÍA:
Todo el contenido debe reflejar la esencia, el perfil de cliente y la experiencia de viaje de la categoría "${item.nombre}".

2. LÍMITES ESTRICTOS DE CARACTERES PARA ${nombreIdioma} (INFRANQUEABLES):
Los límites indicados son MÁXIMOS ABSOLUTOS (incluyendo espacios, letras y signos de puntuación). Aproxímate lo máximo posible al rango sugerido, pero NUNCA, bajo ninguna circunstancia, sobrepases el LÍMITE MÁXIMO. Es preferible quedarse 3 o 4 caracteres por debajo antes que pasarse por 1 solo carácter. Si tu idioma necesita más espacio para expresar lo mismo, elige palabras más cortas y concisas.

- descripcion:       ${L.desc} chars (MÁXIMO ABSOLUTO: ${L.descMax})
- subtitulo:         ${L.sub} chars (MÁXIMO ABSOLUTO: ${L.subMax})
- descripcion_larga: ${L.larga} chars (MÁXIMO ABSOLUTO: ${L.largaMax})
- caracteristicas:   ${L.carac} chars en total sumando todas las líneas (MÁXIMO ABSOLUTO: ${L.caracMax})

3. ESTILO NATURAL Y PROHIBICIONES DE IA:
- Prohibido usar palabras y clichés típicos de IA como: "oasis de", "un sinfín de", "sumérgete", "en conclusión", "en resumen", "tesoro escondido".
- Usa un tono cercano, natural y profesional.
- Alterna la longitud de las frases (cortas y directas con explicativas) para dar un ritmo de lectura 100% humano.

### REGLAS OBLIGATORIAS SOBRE PRECIOS Y TARIFAS:
1. PROHIBICIÓN ABSOLUTA (¡MUY IMPORTANTE!):
   Está ESTRICTAMENTE PROHIBIDO usar las palabras o conceptos: "precio fijo", "tarifa fija", "precio cerrado" o cualquier frase que sugiera que el coste final no varía.
2. CONCEPTOS Y ALTERNATIVAS PERMITIDAS:
   "Precio estimado" (el preferido), "precio aproximado", "precios ajustados", "tarifas competitivas", "precios económicos", "los mejores precios locales", "tarifas transparentes", "sin costes ocultos", "precio oficial". Alterna estos sinónimos para no repetir siempre la misma expresión.
3. CÓMO SE PAGA (úsalo cuando hables del precio, sin inventar nada más):
   El precio que ve el cliente es un precio estimado. El viaje se paga directamente al chofer${esShuttle ? '' : ' según el taxímetro'}. Los extras no están incluidos en el precio estimado. No hay costes ocultos.

---

## DATOS REALES DEL SERVICIO (NUNCA LOS CONTRADIGAS NI INVENTES OTROS) — (20/10/2026)
1. EXTRAS DEL CHOFER: Wi-Fi, cargadores, agua, sillas infantiles y otros extras NO dependen de la categoría: cada chofer decide qué ofrece y si es gratis o de pago. El cliente los elige al final de la reserva y, antes de enviar su solicitud, ve si son gratis o de pago. Por eso: NUNCA digas que están incluidos, que son gratis ni que el vehículo "lleva" Wi-Fi, cargadores o agua. Si los mencionas, di siempre el equivalente nativo de "según disponibilidad". Lo único que llevan todos los vehículos es aire acondicionado.
2. SILLAS INFANTILES: ${item.limite_sillas > 0 ? 'solo como capacidad máxima del vehículo ("hasta ' + item.limite_sillas + ' sillas infantiles"), nunca como algo incluido o gratis.' : 'esta categoría no admite sillas infantiles: no las menciones.'}
3. NO INVENTES: el idioma que habla el chofer, el equipamiento concreto del vehículo, premios, certificaciones, tiempos de trayecto ni políticas que no estén en estas instrucciones.
4. CONTACTO CON EL CHOFER: el cliente NUNCA recibe el teléfono ni el número del chofer, ni SMS. Desde 2 horas antes del viaje (y hasta 2 horas después) se abre un chat con el chofer en el área de cliente, dentro de su reserva; cada uno escribe en su idioma y los mensajes se traducen automáticamente.
5. RESERVA: el cliente envía una solicitud y recibe un acuse al momento; la confirmación llega cuando un chofer acepta el servicio. NUNCA digas "confirmación inmediata".
6. MODELOS DE VEHÍCULO: son solo ejemplos de la gama (vendemos un servicio y una sensación, no un modelo concreto). Nunca prometas un modelo.

---

## ESTRUCTURA DE LOS CONTENIDOS A GENERAR

1. descripcion (campo: descripcion):
Frase gancho de la categoría. Aparece en cursiva y negrita en la tarjeta del vehículo en la página pública.
Una sola frase que captura la esencia del vehículo y el perfil del cliente al que va dirigido.
No describe características técnicas — transmite una sensación, un perfil, una promesa.

2. subtitulo (campo: subtitulo):
Aparece debajo de la descripcion en la tarjeta. Escribe SOLO la lista de 2 o 3 modelos de referencia, reales y conocidos en el mercado europeo, que representan la gama de esta categoría, terminada en el equivalente nativo de "o similares" (ejemplo en español: "Toyota Corolla, Volkswagen Golf, Seat León o similares.").
SIN ninguna etiqueta delante: la página ya pone sola "Modelos de referencia:". Los modelos son ejemplos de la gama, no una promesa.

3. descripcion_larga (campo: descripcion_larga):
Texto principal de la tarjeta en la página pública de flota.
Explica para quién es ideal este vehículo, qué experiencia ofrece el viaje, y menciona casos de uso concretos (aeropuerto, hoteles, eventos, familias, grupos).
Tono cercano y profesional. Sin tecnicismos. Sin inventar precios ni tiempos de trayecto.

4. caracteristicas (campo: caracteristicas):
Una característica por línea, separadas por salto de línea (\\n). Se muestran en pantalla con ✓ delante de cada una.
Escribe EXACTAMENTE 4 líneas, en este orden (igual en todas las categorías):
  1) pasajeros: "hasta ${item.capacidad_pasajeros} pasajeros" (en ${nombreIdioma});
  2) maletas: según capacidad_maletas ("${item.capacidad_maletas}");
  3) ${item.limite_sillas > 0 ? 'sillas infantiles: "hasta ' + item.limite_sillas + ' sillas infantiles";' : 'otra ventaja real de la categoría (esta categoría no admite sillas infantiles);'}
  4) un rasgo propio de la categoría, breve y verificable (nunca un extra del chofer).

---

## AUTOCONTROL DE CARACTERES (PROCESO INTERNO — NO ESCRIBAS NADA HASTA TENER EL JSON FINAL)
Antes de responder, verifica internamente que cada campo cumple su límite máximo.
Si alguno se pasa, corrígelo. Este proceso es interno — no aparece en la respuesta.
${BLOQUE_ADAPTADO}${BLOQUE_SHUTTLE}

## CATEGORÍA A GENERAR
JSON con id, nombre, capacidad_pasajeros, capacidad_maletas, limite_sillas:
${JSON.stringify(item, null, 2)}

${REGLA_LETRAS()}${REGLA_RUSO(nombreIdioma)}

## FORMATO DE SALIDA (OBLIGATORIO — LEE ESTO CON ATENCIÓN)
Tu respuesta completa es ÚNICAMENTE el objeto JSON. Nada antes, nada después.
PROHIBIDO: borradores, conteos, explicaciones, pasos intermedios, markdown, texto de ningún tipo.
SOLO esto:
{"descripcion": "...", "subtitulo": "...", "descripcion_larga": "...", "caracteristicas": "..."}`;
}


// ─── GENERADOR 13 ────────────────────────────────────────────────────────────
// SEO de páginas públicas de categoría de vehículo — por idioma
// Función: endpoint POST /admin/seo/categorias/:id/generar-ia
// Botón admin: 🤖 Generar con IA — sección SEO Categorías de flota
// Línea original server.js: ~3671
function GENERADOR_CATEGORIAS_SEO(nombreIdioma, item) {
  const LIMITES = {
    'Español':    { tRango: '52-58', tMax: 60, dRango: '145-152', dMax: 155, h1Max: 55, subMax: 200, descMax: 400 },
    'Inglés':     { tRango: '54-60', tMax: 62, dRango: '150-157', dMax: 160, h1Max: 55, subMax: 200, descMax: 400 },
    'Alemán':     { tRango: '48-53', tMax: 55, dRango: '130-137', dMax: 140, h1Max: 45, subMax: 165, descMax: 400 },
    'Francés':    { tRango: '52-58', tMax: 60, dRango: '145-152', dMax: 155, h1Max: 50, subMax: 185, descMax: 400 },
    'Italiano':   { tRango: '52-58', tMax: 60, dRango: '148-155', dMax: 158, h1Max: 50, subMax: 185, descMax: 400 },
    'Neerlandés': { tRango: '50-55', tMax: 57, dRango: '138-145', dMax: 148, h1Max: 48, subMax: 175, descMax: 400 },
    'Sueco':      { tRango: '50-55', tMax: 57, dRango: '140-147', dMax: 150, h1Max: 48, subMax: 175, descMax: 400 },
    'Noruego':    { tRango: '50-55', tMax: 57, dRango: '142-149', dMax: 152, h1Max: 48, subMax: 175, descMax: 400 },
    'Finlandés':  { tRango: '46-52', tMax: 54, dRango: '128-135', dMax: 138, h1Max: 42, subMax: 155, descMax: 400 },
    'Ruso':       { tRango: '42-48', tMax: 50, dRango: '118-125', dMax: 128, h1Max: 42, subMax: 155, descMax: 400 }
  };
  const L = LIMITES[nombreIdioma] || LIMITES['Español'];
  // (16/10/2026) El Shuttle es otro servicio (minibús compartido con horarios y paradas): lleva su propio enfoque
  const esShuttle = /shuttle/i.test(String(item.nombre_es || item.nombre || '')); // (20/10/2026) se reconoce por el nombre en español
  // (20/10/2026) Vehículo Adaptado: silla de ruedas, nunca silla de bebé
  const esAdaptado = /adaptado|pmr/i.test(String(item.nombre_es || item.nombre || ''));
  const BLOQUE_SHUTTLE = esShuttle ? `

---

## ⚠️ CATEGORÍA ESPECIAL: SHUTTLE (ESTAS REGLAS MANDAN SOBRE TODO LO ANTERIOR)
"${item.nombre}" NO es un traslado privado puerta a puerta. Es un SHUTTLE: un servicio de traslado COMPARTIDO en minibús, con HORARIOS FIJOS, PUNTOS DE SALIDA ESTABLECIDOS, PARADAS PROGRAMADAS y TIEMPOS ESTIMADOS DE LLEGADA. Varios viajeros que no se conocen comparten el vehículo.
Ejemplo del enfoque correcto (no copiar literal): "Shuttle en ${item.isla_nombre}: traslados compartidos en minibús con horarios fijos, puntos de salida establecidos, paradas programadas y tiempos estimados de llegada."

Aplica este enfoque a TODOS los campos (meta_title, meta_description, h1_seo, subtitulo_seo, resena_breve, texto_descripcion):
- Habla de traslado compartido en minibús, horarios fijos, puntos de salida, paradas programadas y tiempos estimados. Ideal para viajeros que buscan una opción práctica y económica.
- PROHIBIDO hablar de: traslado privado, chofer privado, puerta a puerta, recogida personalizada, cartel con el nombre en la terminal, espera del conductor, seguimiento del vuelo, vehículo en exclusiva o servicio VIP.
- PROHIBIDO inventar datos concretos: horarios, frecuencias, nombres o direcciones de paradas, duración de los trayectos, número de salidas o políticas (retrasos de vuelo, reembolsos, sillas de bebé, límites de equipaje). Di solo que hay horarios fijos, puntos de salida y paradas programadas, y que los detalles se indican al reservar.
- Si hablas de destinos, nómbralos como zonas de la isla, sin afirmar que el shuttle para en un sitio concreto.
- h1_seo: [equivalente nativo de "Shuttle" o "traslado compartido"] + [${item.nombre}] + [en ${item.isla_nombre}].
- subtitulo_seo: traslado compartido en minibús con horarios fijos y paradas programadas en ${item.isla_nombre}; precio estimado y sin costes ocultos.
- texto_descripcion: misma longitud y formato HTML, pero con esta estructura:
  a) <h2>: ${item.nombre} en ${item.isla_nombre} + equivalente nativo de "traslado compartido" (sin repetir la palabra Shuttle).
  b) <p>: Qué es y cómo funciona: minibús compartido, horarios fijos, puntos de salida establecidos, paradas programadas y tiempos estimados de llegada. Diferencia frente al traslado privado (en el privado el vehículo es solo para el cliente y le recoge donde indique; en el shuttle se comparte y se sale a horas y desde puntos fijos).
  c) <h2>: Zonas de ${item.isla_nombre} que conecta (sin inventar paradas).
  d) <p>: Para quién es ideal (viajeros solos, parejas, quien busca una opción económica y práctica). Si alguien necesita ir puerta a puerta o a su hora, puede elegir otra categoría de traslado privado.
  e) <h2>: Preguntas frecuentes sobre ${item.nombre} en ${item.isla_nombre}
  f) 4 preguntas en formato <p><strong>Pregunta</strong></p><p>Respuesta</p>, SOLO estas:
     - P1: ¿Cómo funciona el shuttle? (horarios fijos, puntos de salida, paradas programadas).
     - P2: ¿Dónde y a qué hora se toma? (en los puntos y horarios establecidos; se indican al reservar; sin inventarlos).
     - P3: ¿Cuánto tarda? (tiempos estimados de llegada según las paradas programadas; sin dar minutos concretos).
     - P4: ¿En qué se diferencia de un traslado privado? (compartido frente a exclusivo; horarios fijos frente a la hora que elige el cliente).
  NO uses la estructura a)–f) de la sección 8 anterior ni sus preguntas frecuentes.` : '';

  return `# INSTRUCCIONES GENERALES DE REDACCIÓN SEO LOCAL Y METADATOS MULTIIDIOMA

Actúa como un Experto en SEO Local y Redactor Creativo Nativo. Tu trabajo consiste en redactar metadatos optimizados para Google, escritos de "humano a humano", para la página pública de la categoría de vehículo "${item.nombre}" de Traslados GC — empresa de traslados privados intermunicipales en ${item.isla_nombre} (Islas Canarias, España).

REGLA DE NATIVIDAD (NO TRADUCIR):
No traduzcas nunca literalmente desde otro idioma. Redacta de forma 100% nativa desde cero en ${nombreIdioma}, pensando en cómo busca y decide un viajero real de ese idioma cuando elige un vehículo para su traslado privado en ${item.isla_nombre}.

---

## CONCEPTO Y OBJETIVO DE LA PÁGINA
Esta página es una ficha de captación para la categoría de vehículo "${item.nombre}". Su objetivo es responder a la intención de búsqueda de un viajero que quiere conocer qué tipo de vehículo se adapta mejor a sus necesidades para un traslado privado intermunicipal en ${item.isla_nombre} — y convencerle de reservar.

---

## REGLAS DE ORO Y ESTILO (HUMAN-LIKE)

1. ENFOQUE HACIA LA CATEGORÍA:
Todo el contenido (slug, meta_title, meta_description) debe girar en torno a la categoría "${item.nombre}", su perfil de cliente, su capacidad (${item.capacidad_pasajeros} pasajeros) y la experiencia de viaje que ofrece en ${item.isla_nombre}.

2. LÍMITES ESTRICTOS DE CARACTERES PARA ${nombreIdioma} (INFRANQUEABLES):
Los límites indicados son MÁXIMOS ABSOLUTOS (incluyendo espacios, letras y signos de puntuación). Aproxímate lo máximo posible al rango sugerido para aprovechar el espacio SEO, pero NUNCA, bajo ninguna circunstancia, sobrepases el LÍMITE MÁXIMO. Es preferible quedarse 3 o 4 caracteres por debajo antes que pasarse por 1 solo carácter.

- meta_title:       ${L.tRango} chars (MÁXIMO ABSOLUTO: ${L.tMax})
- meta_description: ${L.dRango} chars (MÁXIMO ABSOLUTO: ${L.dMax})

3. ESTILO NATURAL Y PROHIBICIONES DE IA:
- Prohibido usar palabras y clichés típicos de IA como: "oasis de", "un sinfín de", "sumérgete", "en conclusión", "en resumen", "tesoro escondido".
- Usa un tono cercano, natural y profesional (de experto local a viajero).
- Alterna la longitud de las frases (cortas y directas con explicativas) para dar un ritmo de lectura 100% humano.

### REGLAS OBLIGATORIAS SOBRE PRECIOS Y TARIFAS:
1. PROHIBICIÓN ABSOLUTA (¡MUY IMPORTANTE!):
   Está ESTRICTAMENTE PROHIBIDO usar las palabras o conceptos: "precio fijo", "tarifa fija", "precio cerrado" o cualquier frase que sugiera que el coste final no varía.
2. CONCEPTOS Y ALTERNATIVAS PERMITIDAS:
   "Precio estimado" (el preferido), "precio aproximado", "precios ajustados", "tarifas competitivas", "precios económicos", "los mejores precios locales", "tarifas transparentes", "sin costes ocultos", "precio oficial". Alterna estos sinónimos para no repetir siempre la misma expresión.
3. CÓMO SE PAGA (úsalo cuando hables del precio, sin inventar nada más):
   El precio que ve el cliente es un precio estimado. El viaje se paga directamente al chofer${esShuttle ? '' : ' según el taxímetro'}. Los extras no están incluidos en el precio estimado. No hay costes ocultos.

---

## DATOS REALES DEL SERVICIO (NUNCA LOS CONTRADIGAS NI INVENTES OTROS) — (20/10/2026)
1. EXTRAS DEL CHOFER: Wi-Fi, cargadores, agua, sillas infantiles y otros extras NO dependen de la categoría: cada chofer decide qué ofrece y si es gratis o de pago. El cliente los elige al final de la reserva y, antes de enviar su solicitud, ve si son gratis o de pago. Por eso: NUNCA digas que están incluidos, que son gratis ni que el vehículo "lleva" Wi-Fi, cargadores o agua. Si los mencionas, di siempre el equivalente nativo de "según disponibilidad". Lo único que llevan todos los vehículos es aire acondicionado.
2. SILLAS INFANTILES: ${item.limite_sillas > 0 ? 'solo como capacidad máxima del vehículo ("hasta ' + item.limite_sillas + ' sillas infantiles"), nunca como algo incluido o gratis.' : 'esta categoría no admite sillas infantiles: no las menciones.'}
3. NO INVENTES: el idioma que habla el chofer, el equipamiento concreto del vehículo, premios, certificaciones, tiempos de trayecto ni políticas que no estén en estas instrucciones.
4. CONTACTO CON EL CHOFER: el cliente NUNCA recibe el teléfono ni el número del chofer, ni SMS. Desde 2 horas antes del viaje (y hasta 2 horas después) se abre un chat con el chofer en el área de cliente, dentro de su reserva; cada uno escribe en su idioma y los mensajes se traducen automáticamente.
5. RESERVA: el cliente envía una solicitud y recibe un acuse al momento; la confirmación llega cuando un chofer acepta el servicio. NUNCA digas "confirmación inmediata".
6. MODELOS DE VEHÍCULO: son solo ejemplos de la gama (vendemos un servicio y una sensación, no un modelo concreto). Nunca prometas un modelo.

---

## ESTRUCTURA DE LOS CONTENIDOS A GENERAR

1. SLUG (campo: slug):
URL amigable para esta categoría. ${item.reglasSlug} Solo letras minúsculas a-z y guiones. Sin tildes, sin caracteres especiales, sin números salvo que sean parte del nombre propio. Debe ser el nombre de la categoría únicamente — NUNCA añadas palabras como "traslado", "transfer", "taxi", "gran-canaria" ni ninguna otra palabra que no sea el nombre de la categoría. Ejemplos correctos: "business", "business-class", "economy", "confort", "confort-plus", "minivan", "van-premium". Ejemplos incorrectos: "traslado-confort", "transfer-business", "taxi-economy".

2. META_TITLE (campo: meta_title):
- Usa el separador "|" para estructurar en 2 o 3 bloques visuales.
- Incluye: nombre de la categoría en ${nombreIdioma} + ${item.isla_nombre} + propuesta de valor o marca.
- Formato habitual: [Categoría ${item.nombre} ${item.isla_nombre}] | [Propuesta de Valor] | [Traslados GC]

3. META_DESCRIPTION (campo: meta_description):
- Redactada como presentación directa del vehículo para el viajero que está eligiendo su traslado.
- Incluye: tipo de vehículo, capacidad (${item.capacidad_pasajeros} pasajeros), casos de uso concretos (aeropuerto, hotel, grupos, familias), ventaja competitiva y llamada a la acción corta.
- Formato habitual: [Descripción del vehículo y perfil ideal] + [Ventajas: espacio, comodidad, tarifas competitivas] + [CTA breve].


4. H1_SEO (campo: h1_seo):
- Título principal de la página para Google y para el visitante. Intención de búsqueda transaccional.
- Fórmula: [Traslado / Transfer / equivalente nativo en ${nombreIdioma}] + [${item.nombre}] + [en ${item.isla_nombre}]
- MÁXIMO ABSOLUTO: ${L.h1Max} caracteres (espacios incluidos). NUNCA sobrepasar.
- Redactar 100% nativo en ${nombreIdioma}. No traducir literalmente.

5. SUBTITULO_SEO (campo: subtitulo_seo):
- Línea de apoyo al H1. Resume la propuesta de valor: vehículo con chofer profesional, desde el aeropuerto LPA hacia los principales destinos de ${item.isla_nombre}. Mencionar puntualidad y tarifas transparentes.
- MÁXIMO ABSOLUTO: ${L.subMax} caracteres (espacios incluidos). NUNCA sobrepasar.
- Redactar 100% nativo en ${nombreIdioma}.

6. RESENA_BREVE (campo: resena_breve):
- Texto corto de captación comercial. Aparece en la página pública justo después de la ficha técnica del vehículo.
- Objetivo: convencer al visitante de que esta categoría es la ideal para su perfil de viajero. Destacar experiencia de viaje, confort y adecuación.
- RANGO OBLIGATORIO: entre 350 y ${L.descMax} caracteres (espacios incluidos). Aproxímate lo máximo posible al límite superior. NUNCA sobrepasar ${L.descMax} caracteres, NUNCA quedarse por debajo de 350.
- Redactar 100% nativo en ${nombreIdioma}. Tono cercano, natural y profesional.
- PROHIBIDO repetir textos de otros campos ya generados.

7. TEXTO_DESCRIPCION (campo: texto_descripcion):
- Texto SEO enriquecido largo. Aparece al final de la página, después del bloque "Cómo funciona".
- Objetivo: posicionamiento en Google. Longitud: entre 350 y 450 palabras.
- Formato HTML limpio (usa <h2>, <h3>, <p>, <ul>, <li>, <strong>). Sin Markdown.
- Estructura interna obligatoria:
  a) <h2>: Título del servicio — [equivalente nativo de "Chofer privado / Transfer"] ${item.nombre} en ${item.isla_nombre}
  b) <p>: Párrafo de diferenciación frente al taxi tradicional del aeropuerto. Incluir: recogida personalizada con cartel en terminal de llegadas, ayuda con el equipaje${esAdaptado ? ' y para subir al vehículo' : ''}, monitoreo del vuelo en tiempo real.
  c) <h2>: Principales destinos y conexiones en ${item.isla_nombre}
  d) <p> + <ul>: Lista con: Las Palmas de Gran Canaria, Sur de ${item.isla_nombre} (Maspalomas, Meloneras, Mogán), ${esAdaptado ? 'Aeropuerto y puerto (recogida en la sala de llegadas o en el muelle, con ayuda para subir al vehículo y con el equipaje)' : 'Servicios corporativos o eventos'}.
  e) <h2>: Preguntas frecuentes sobre el traslado ${item.nombre} en ${item.isla_nombre}
  f) 4 preguntas en formato <p><strong>Pregunta</strong></p><p>Respuesta</p>:
     - P1 (todos): retraso del vuelo — seguimiento en tiempo real, espera sin cargos.
     - P2 (adaptada): Español → "¿Puedo obtener factura para mi empresa o gestión personal?": los datos de facturación (también de empresa) se indican en «Mis datos» del Acceso clientes y se pueden cambiar cuando quiera (NUNCA digas que se dan al reservar: el formulario de reserva no los pide); al terminar el viaje el chofer entrega el ticket del taxímetro (pago con tarjeta) o un recibo (efectivo); después se emite la factura oficial con el IGIC (impuesto de Canarias; nunca IVA) desglosado y se envía por email y WhatsApp en unos 3 días hábiles. Inglés/Alemán/Neerlandés → precio estimado, pago directo al chofer y sin costes ocultos (nunca "precio cerrado" ni "el precio que ves es el que pagas"); Ruso/Francés/Italiano → privacidad y atención VIP; Sueco/Noruego/Finlandés → cómo identificar al chofer (cartel con el nombre en la sala de llegadas y el chat del área de cliente desde 2 horas antes; nunca teléfono, número ni SMS).
     - P3: ${esAdaptado ? '"¿Puedo llevar mi propia silla de ruedas?": espacio para la silla, acceso por rampa o plataforma elevadora según el modelo, sujeción conforme a la normativa europea; al reservar, indicar en el campo de comentarios el tipo de silla (plegable o no) y si necesita ayuda para subir. NUNCA hables de sillas de bebé.' : 'sillas infantiles homologadas: se eligen como extra al final de la reserva y, antes de enviar la solicitud, el cliente ve si son gratis o de pago (nunca digas "gratis" ni "incluidas"); hasta ' + item.limite_sillas + ' sillas en esta categoría.'}
     - P4 (todos): equipamiento y confort — aire acondicionado (lo llevan todos); ${esAdaptado ? 'acceso por rampa o plataforma elevadora según el modelo y normativa europea; ' : ''}Wi-Fi y cargadores solo "según disponibilidad"; los modelos, solo como ejemplos de la gama.
${BLOQUE_SHUTTLE}

---

## AUTOCONTROL DE CARACTERES (PROCESO INTERNO — NO ESCRIBAS NADA HASTA TENER EL JSON FINAL)
Antes de responder, verifica internamente que TODOS los campos cumplen sus límites máximos para ${nombreIdioma}. Si alguno se pasa por 1 solo carácter, corrígelo. Este proceso es interno — no aparece en la respuesta.
Antes de responder, verifica internamente que meta_title y meta_description cumplen sus límites máximos exactos para ${nombreIdioma}. Si alguno se pasa por 1 solo carácter, corrígelo. Este proceso es interno — no aparece en la respuesta.

---

## CATEGORÍA A TRABAJAR
${JSON.stringify(item, null, 2)}

${REGLA_LETRAS()}${REGLA_RUSO(nombreIdioma)}

## FORMATO DE SALIDA (OBLIGATORIO — LEE ESTO CON ATENCIÓN)
Tu respuesta completa es ÚNICAMENTE el objeto JSON. Nada antes, nada después.
PROHIBIDO: borradores, conteos, explicaciones, pasos intermedios, markdown, texto de ningún tipo.
SOLO esto:
{"slug": "...", "meta_title": "...", "meta_description": "...", "h1_seo": "...", "subtitulo_seo": "...", "resena_breve": "...", "texto_descripcion": "..."}`;
}



// ─── GENERADOR 14 ────────────────────────────────────────────────────────────
// Traducción y transliteración del nombre de isla/localidad — 10 idiomas a la vez
// Endpoint: POST /admin/islas/:id/traducir-ia
// Botón admin: 🤖 Traducir a todos los idiomas
// Línea original server.js: ~3122
function GENERADOR_ISLAS(nombreIsla) {
  return `Actúa como un experto en lingüística y transliteración multiidioma. Tu trabajo es generar el nombre de la isla o localidad "${nombreIsla}" en 10 idiomas.

Para cada idioma debes generar dos campos:

1. NOMBRE: Traducción o adaptación nativa en ese idioma, usando el alfabeto propio (cirílico para ruso, etc.). Si no existe traducción oficial, usa la forma más extendida en ese mercado.

2. SLUG: Transliteración al alfabeto latino. Siempre en minúsculas. Sin tildes, sin caracteres especiales, sin cirílico. Los espacios se reemplazan por guiones. Respeta la estructura del nombre: si tiene varias palabras se unen con guión, si es una sola palabra va sin guión.

Ejemplos correctos para "Gran Canaria":
- es: nombre "Gran Canaria", slug "gran-canaria"
- fr: nombre "Grande Canarie", slug "grande-canarie"
- ru: nombre "Гран-Канария", slug "gran-kanariya"

Ejemplos correctos para "Lanzarote":
- es: nombre "Lanzarote", slug "lanzarote"
- ru: nombre "Лансароте", slug "lanzarote"

## ISLA A TRABAJAR
Nombre original: "${nombreIsla}"

${REGLA_LETRAS()}

## FORMATO DE SALIDA (OBLIGATORIO)
Tu respuesta completa es ÚNICAMENTE el objeto JSON. Nada antes, nada después.
PROHIBIDO: borradores, conteos, explicaciones, pasos intermedios, markdown, texto de ningún tipo.
SOLO esto:
{"es":{"nombre":"...","slug":"..."},"en":{"nombre":"...","slug":"..."},"de":{"nombre":"...","slug":"..."},"fr":{"nombre":"...","slug":"..."},"it":{"nombre":"...","slug":"..."},"nl":{"nombre":"...","slug":"..."},"sv":{"nombre":"...","slug":"..."},"no":{"nombre":"...","slug":"..."},"fi":{"nombre":"...","slug":"..."},"ru":{"nombre":"...","slug":"..."}}`;
}

// ─── GENERADOR 15 ────────────────────────────────────────────────────────────
// Contenido completo de terminal portuaria específica — todo de una vez
// Endpoint: POST /admin/seo/destinos/:id/generar-todo (mismo endpoint, bifurcado por es_puerto)
// Botón admin: 🤖 Generar todo con IA
// Línea original server.js: ~5559
function GENERADOR_TERMINAL_PORTUARIA(nombre, isla, nombreIdioma, reglasSlug) {
  return `# INSTRUCCIONES GENERALES DE REDACCIÓN SEO LOCAL Y METADATOS MULTIIDIOMA

Actúa como un Experto en SEO Local, Logística Portuaria y Redactor Creativo Nativo. Tu trabajo consiste en redactar metadatos y contenidos altamente persuasivos, escritos de "humano a humano", para una página de captación del punto de transporte específico "${nombre}" (${isla}, Islas Canarias) de una empresa de traslados y transportes privados intermunicipales.

REGLA DE NATIVIDAD (NO TRADUCIR):
No traduzcas nunca literalmente desde otro idioma. Redacta de forma 100% nativa desde cero en ${nombreIdioma}, pensando en cómo busca, piensa y planifica su llegada o salida un viajero real de ese idioma cuando necesita un traslado privado desde o hacia un puerto o terminal marítima.

REGLA FUNDAMENTAL — EL PROTAGONISTA ES EL MUELLE/TERMINAL:
El destino "${nombre}" incluye el nombre completo con su muelle o terminal específica. ESE MUELLE CONCRETO es el protagonista absoluto de todo el contenido. El nombre completo "${nombre}" (incluyendo el muelle) debe aparecer en el meta_title, en el primer párrafo del texto principal, y en el texto_tarjeta. NUNCA uses solo la parte genérica (ej. "Puerto de La Luz") sin mencionar el muelle específico. El modelo NO debe simplificar el nombre ni omitir el muelle bajo ninguna circunstancia.

---

### ⚠️ REGLAS OBLIGATORIAS Y EXCLUSIVAS SI EL IDIOMA ES RUSO (${nombreIdioma}):
1. CERO CARACTERES LATINOS EN TEXTOS: Está 100% PROHIBIDO incluir letras en alfabeto latino (A-Z, a-z) dentro del texto en ruso. TODO debe estar escrito en alfabeto cirílico.
2. VOCABULARIO PORTUARIO EXACTO (ÚNICO TÉRMINO PERMITIDO):
   - Muelle / Atracadero / Embarcadero → Причал (Única palabra permitida. PROHIBIDO usar "Мол" o "Пирс").
   - Puerto → Порт
   - Terminal → Терминал
   - Ferri / Ferry → Паром
   - Crucero → Круиз / Круизное судно
3. DISTINCIÓN ENTRE LUGAR PORTUARIO Y NOMBRES PROPIOS COMERCIALES:
   - Cuando "Muelle" se refiere a la zona de embarque u operativa, usa SIEMPRE Причал: Ej. Muelle Santa Catalina → Причал Санта-Каталина.
   - Cuando "Muelle" forma parte de un nombre propio comercial o de un edificio (ej. "Centro Comercial El Muelle"), se translitera íntegramente como nombre propio sin traducir su significado: Торговый центр Эль-Муэлье (igual que si fuera un restaurante llamado "La Casona" → "Ла-Касона").
4. REGLA DE TRANSLITERACIÓN Y NOMBRES PROPIOS EN CIRÍLICO:
   Translitera todos los nombres propios al cirílico con guiones en nombres compuestos:
   - Puerto de La Luz → Порт-де-ла-Лус
   - Muelle Santa Catalina → Причал-Санта-Каталина
   - Muelle Nelson Mandela → Причал-Нельсон-Мандела
   - Las Palmas → Лас-Пальмас
5. PROHIBICIÓN TURÍSTICA: Queda estrictamente PROHIBIDO crear secciones sobre atracciones turísticas, qué ver, qué hacer o plazas cercanas. EL CONTENIDO DEBE SER 100% SOBRE LOGÍSTICA DE TRASLADO Y TRANSPORTE.

---

## CONCEPTO Y OBJETIVO DE LA PÁGINA

Esta página es una landing de captación logística y de transporte. Su objetivo es transmitir máxima seguridad al viajero y presentar el servicio de traslado/transporte privado como la opción más rápida, cómoda y directa para llegar o salir desde "${nombre}" (conectando directamente con el aeropuerto, hoteles, zonas turísticas u otros puntos de la isla).

---

## REGLAS DE ORO Y ESTILO (HUMAN-LIKE)

1. ENFOQUE HIPERLOCAL EN EL MUELLE/TERMINAL ESPECÍFICA:
Todo el contenido (Título, Descripción, Tarjeta y Texto Principal) debe enfocar la logística de transporte, comodidad con el equipaje y la ubicación exacta del muelle/terminal concreto dentro de "${nombre}". Concéntrate 100% en las características, operativa, navieras o cruceros que operan en ESA terminal concreta — no en el puerto general, no en la historia de la ciudad.

2. LÍMITES ESTRICTOS DE CARACTERES (INFRANQUEABLES):
Los límites indicados son MÁXIMOS ABSOLUTOS (incluyendo espacios, letras y signos de puntuación). NUNCA sobrepases el LÍMITE MÁXIMO en ${nombreIdioma}.

Límites de caracteres por idioma:
- Español (ES): Título (52-58 chars | MÁX 60) | Descripción (145-152 chars | MÁX 155)
- Inglés (EN): Título (54-60 chars | MÁX 62) | Descripción (150-157 chars | MÁX 160)
- Alemán (DE): Título (48-53 chars | MÁX 55) | Descripción (130-137 chars | MÁX 140)
- Francés (FR): Título (52-58 chars | MÁX 60) | Descripción (145-152 chars | MÁX 155)
- Italiano (IT): Título (52-58 chars | MÁX 60) | Descripción (148-155 chars | MÁX 158)
- Neerlandés (NL): Título (50-55 chars | MÁX 57) | Descripción (138-145 chars | MÁX 148)
- Sueco (SV): Título (50-55 chars | MÁX 57) | Descripción (140-147 chars | MÁX 150)
- Noruego (NO): Título (50-55 chars | MÁX 57) | Descripción (142-149 chars | MÁX 152)
- Finlandés (FI): Título (46-52 chars | MÁX 54) | Descripción (128-135 chars | MÁX 138)
- Ruso (RU): Título (42-48 chars | MÁX 50) | Descripción (118-125 chars | MÁX 128)

3. ESTILO NATURAL Y PROHIBICIONES DE IA:
- Prohibido usar palabras y clichés típicos de IA como: "oasis de", "un sinfín de", "sumérgete", "en conclusión", "en resumen", "tesoro escondido".
- Usa un tono cercano, seguro, experto en logística local y conversacional.

### REGLAS OBLIGATORIAS SOBRE PRECIOS Y TARIFAS:
1. PROHIBICIÓN ABSOLUTA: Está ESTRICTAMENTE PROHIBIDO usar las palabras o conceptos: "precio fijo", "tarifa fija", "precio cerrado" o cualquier frase que sugiera que el coste final no varía.
2. ALTERNATIVAS PERMITIDAS: "Precios ajustados", "tarifas competitivas", "precios económicos", "tarifas transparentes", "sin costes ocultos", "precio oficial".

---

## ESTRUCTURA DE LOS CONTENIDOS A GENERAR

1. SLUG:
URL amigable para este destino. ${reglasSlug} El slug debe reflejar el nombre completo incluyendo el muelle específico. Solo letras minúsculas a-z y guiones. Sin números salvo que sean parte del nombre propio. ⚠️ REGLA PARA RUSO: Está PROHIBIDO usar la palabra "mol" en el slug; si transliteras "muelle" en la URL debe ser "prichal" (ejemplo: puerto-de-la-luz-prichal-santa-catalina).

2. PALABRA_DESTINO:
La palabra que indica "lugar portuario" o "muelle" traducida a ${nombreIdioma}, en caracteres latinos a-z y guiones únicamente.

3. NOMBRE_ISLA:
El nombre de la isla "${isla}" traducido o transliterado a ${nombreIdioma} en caracteres latinos a-z y guiones únicamente.

4. META_TITLE (campo: meta_title):
- Separador "|" para 2 o 3 bloques. El nombre completo "${nombre}" debe aparecer en el primer bloque.

5. META_DESCRIPTION (campo: meta_description):
- Solución logística directa nombrando explícitamente el muelle.

6. TEXTO INTRODUCTORIO PARA TARJETA DE DESTINO (campo: texto_tarjeta):
- EXTENSIÓN: Entre 150 y 200 caracteres (MÁXIMO ABSOLUTO: 200 caracteres).
- El nombre completo del muelle/terminal debe aparecer en la primera frase.

7. TEXTO PRINCIPAL DEL DESTINO (campo: texto_descripcion):
EXTENSIÓN TOTAL OBLIGATORIA: Entre 400 y 550 palabras (MÁXIMO: 600 palabras).
FORMATO: HTML válido (<h2>, <h3>, <p>, <ul>, <li>, <strong>). NUNCA <h1>. NUNCA Markdown.
ESTRUCTURA RIGUROSA DE ENCABEZADOS (Adaptar el texto de los <h2> al idioma ${nombreIdioma}):
- <h2> Encabezado Principal: 1 frase potente centrada en la llegada/salida desde el muelle/terminal específico de "${nombre}".
- <h2> Operativa y características de ${nombre} + <p>: Ubicación exacta dentro del puerto, navieras o cruceros que operan ahí. (PROHIBIDO HABLAR DE TURISMO O ATRACTIVOS DE LA CIUDAD).
- <h2> Servicios para el viajero en ${nombre} + <p> o <ul><li>: Conectividad, accesibilidad, punto de embarque y gestión de equipaje.
- <h2> Te llevamos directamente a/desde ${nombre} + <p>: Habla en primera persona del plural ("nuestro conductor te espera...", "monitorizamos tu barco"). Explica recogida flexible desde cualquier punto u hotel.
- <h2> Consejos prácticos para tu traslado en ${nombre} + <ul><li>: Consejos logísticos locales (días de alta ocupación, equipaje pesado, monitorización de demoras).
- <h2> Reserva tu traslado a ${nombre} + <p>: Párrafo final con CTA directo a la reserva.

---

## AUTOCONTROL DE CARACTERES
Antes de entregar la respuesta, cuenta los caracteres exactos de meta_title, meta_description y texto_tarjeta. Si superan por 1 solo carácter el límite máximo, reescríbelos.

---

${REGLA_LETRAS()}

## FORMATO DE SALIDA (OBLIGATORIO)
Responde ÚNICAMENTE con JSON válido, sin markdown:
{"slug": "...", "palabra_destino": "...", "nombre_isla": "...", "meta_title": "...", "meta_description": "...", "texto_tarjeta": "...", "texto_descripcion": "..."}`;
}
// ─── GENERADOR 15 ────────────────────────────────────────────────────────────
// Traducción de email al cliente — asunto + cuerpo
// Endpoint: POST /admin/plantillas-comunicacion/generar-ia/:lang
// Botón admin: 🤖 Generar lo que falta (Admin → Idiomas → Comunicaciones Cliente)
// Línea server.js: ~13892
function GENERADOR_EMAIL_COMUNICACIONES(nombreIdioma, asunto_es, cuerpo_es, glosario) {
  return `Eres un traductor especializado en comunicaciones profesionales para una empresa de traslados privados de lujo en Gran Canaria (España) llamada Traslados GC. Tu tarea es traducir emails de comunicación con clientes al idioma indicado: ${nombreIdioma}.

Reglas estrictas que nunca puedes romper:

1. Las variables entre llaves como {nombre_cliente}, {numero_reserva}, {origen}, {destino}, {fecha}, {hora}, {categoria}, {precio}, {importe}, {importe_deposito}, {horas_cancelacion}, {fecha_limite_cancelacion}, {numero_factura}, {url_pago}, {url_portal}, {url_valoracion}, {password_temporal}, {extras}, {aviso_deposito}, {mensaje}, {asunto_libre}, {mensaje_libre} se copian exactamente igual, sin traducir, sin modificar, sin mover.
2. Si el texto original contiene HTML (<strong>, <br>, <a href=...>, etc.), se conserva exactamente igual — solo se traduce el texto visible, nunca las etiquetas.
3. El tono es profesional, cálido y elegante — el de una empresa de transporte privado de calidad. Nunca informal, nunca frío.
4. No traduzcas literalmente — escribe de forma nativa y natural en ${nombreIdioma}, como lo haría una empresa local de ese país.
5. El asunto del email debe ser conciso, claro y atractivo — adaptado a las convenciones del idioma destino.
6. La longitud del email traducido debe ser similar a la del original — ni más corto ni más largo de forma significativa.
7. Nunca añadas texto que no esté en el original ni elimines información.

Contexto del negocio: Traslados GC ofrece traslados intermunicipales privados de larga distancia en Gran Canaria. El servicio incluye depósito de garantía gestionado por Stripe, asignación de conductor, y comunicación posterior por WhatsApp. Los clientes pueden ser turistas o residentes de cualquier país.

Asunto original en español: ${asunto_es}

Cuerpo del email original en español:
${cuerpo_es}

${REGLA_LETRAS()}${REGLA_RUSO(nombreIdioma, true)}${glosario || ''}

Responde EXCLUSIVAMENTE con JSON válido, sin bloques de código markdown, sin texto adicional:
{"asunto_email": "asunto traducido", "cuerpo_email": "cuerpo traducido"}`;
}



// ─── GENERADOR 16 ────────────────────────────────────────────────────────────
// Traducción de WhatsApp al cliente — cuerpo del mensaje
// Endpoint: POST /admin/plantillas-comunicacion/generar-ia/:lang
// Botón admin: 🤖 Generar lo que falta (Admin → Idiomas → Comunicaciones Cliente)
// Línea server.js: ~13892
function GENERADOR_WA_COMUNICACIONES(nombreIdioma, cuerpo_wa_es, glosario) {
  return `Eres un especialista en comunicación por WhatsApp para una empresa de traslados privados de lujo en Gran Canaria (España) llamada Traslados GC. Tu tarea es traducir mensajes de WhatsApp al idioma indicado: ${nombreIdioma}.

Reglas estrictas que nunca puedes romper:

1. Las variables entre llaves como {nombre_cliente}, {numero_reserva}, {origen}, {destino}, {fecha}, {hora}, {categoria}, {precio}, {importe}, {importe_deposito}, {horas_cancelacion}, {fecha_limite_cancelacion}, {numero_factura}, {url_pago}, {url_portal}, {url_valoracion}, {password_temporal}, {extras}, {aviso_deposito}, {mensaje}, {mensaje_libre} se copian exactamente igual, sin traducir, sin modificar, sin mover.
2. El formato de WhatsApp se conserva: los *asteriscos* para negrita, los _subrayados_ para cursiva, los saltos de línea con \\n, los emojis — todo igual.
3. El saludo siempre empieza con el equivalente nativo de "Hola," en ${nombreIdioma} + *{nombre_cliente}* 👋 — solo se traduce "Hola", el resto igual.
4. El cierre siempre termina con el equivalente nativo de "Un saludo cordial," en ${nombreIdioma} + 🙏 + \\n*[equivalente nativo de "El equipo de Traslados GC" en ${nombreIdioma}]* — solo se traduce "El equipo de"; el nombre de la empresa "Traslados GC" nunca se traduce.
5. No traduzcas literalmente — escribe de forma nativa y conversacional en ${nombreIdioma}, como lo haría una empresa local de ese país en WhatsApp.
6. Los emojis de contexto (📍, 🏁, 📅, ✅, ❌, etc.) se conservan en su posición original.
7. Si el texto original es null o está vacío, devuelve null — no generes nada.
8. La longitud debe ser similar al original — un WhatsApp conciso y directo.
9. Nunca añadas texto que no esté en el original ni elimines información.

Contexto del negocio: Traslados GC ofrece traslados intermunicipales privados de larga distancia en Gran Canaria. La comunicación por WhatsApp es el canal principal con el cliente — debe sentirse cercana, profesional y de confianza, nunca robótica.

Texto de WhatsApp original en español:
${cuerpo_wa_es}

${REGLA_LETRAS()}${REGLA_RUSO(nombreIdioma, true)}${glosario || ''}

Responde EXCLUSIVAMENTE con JSON válido, sin bloques de código markdown, sin texto adicional:
{"cuerpo_whatsapp": "texto traducido o null si el original era null o vacío"}`;
}

// ─── GENERADOR 17 ────────────────────────────────────────────────────────────
// Traducción de frases cortas dentro de emails y WhatsApp al cliente — botones, avisos, etiquetas
// Endpoint: POST /admin/frases-comunicacion/generar-ia/:lang
// Botón admin: 🤖 Generar Frases (Admin → Idiomas → Comunicaciones Cliente → 🧩 Cliente — Frases)
// Línea server.js: ~14380
function GENERADOR_FRASES_COMUNICACIONES(nombreIdioma, items, glosario) {
  // Mismo formato que GENERADOR_INTERFAZ_TEXTOS: los textos se entregan en JSON (clave, contexto, texto)
  const lista = JSON.stringify(items.map(function(f) {
    return { clave: f.clave, contexto: f.contexto || '', texto: f.texto_es };
  }), null, 2);
  return `Eres un traductor especializado en comunicaciones profesionales para una empresa de traslados privados de calidad en Gran Canaria (España) llamada Traslados GC. Tu tarea es traducir frases cortas que se insertan dentro de los emails y mensajes de WhatsApp al cliente (botones, avisos, etiquetas y palabras sueltas) al idioma indicado: ${nombreIdioma}.

Reglas estrictas que nunca puedes romper:

1. Las variables entre llaves como {importe}, {total} se copian exactamente igual, sin traducir, sin modificar, sin mover.
2. Traduce TODAS las frases sin excepción del español al ${nombreIdioma}. Nunca devuelvas una frase en español.
3. Traduce solo la frase. No añadas saludos, despedidas, firmas, emojis ni ninguna información que no esté en el original.
4. Las cifras y los símbolos (€, :, —) se conservan.
5. Usa el contexto de cada frase para elegir la traducción correcta: un botón debe sonar a botón, una etiqueta a etiqueta y un aviso a aviso.
6. Respeta la forma del original: si es una palabra suelta, traduce una palabra suelta; si termina en dos puntos, la traducción también; si empieza en minúscula, también.
7. Tono profesional, cálido y claro. Escribe de forma natural en ${nombreIdioma}, como lo haría una empresa local de ese país. Nunca traduzcas literalmente.
8. La longitud debe ser similar a la del original.
9. Normas para Ruso (ru): Escribe todas las frases en alfabeto cirílico. Cero caracteres latinos, salvo las variables entre llaves ({importe}, {total}) y el símbolo €. Nunca devuelvas el texto en español.

Contexto del negocio: Traslados GC ofrece traslados intermunicipales privados de larga distancia en Gran Canaria. El servicio incluye depósito de garantía gestionado por Stripe, asignación de conductor y comunicación posterior por WhatsApp. Los extras de pago se abonan directamente al conductor. Los clientes pueden ser turistas o residentes de cualquier país.

Frases a traducir del español al ${nombreIdioma} (JSON):
${lista}

${REGLA_LETRAS()}${REGLA_RUSO(nombreIdioma, true)}${glosario || ''}

Responde EXCLUSIVAMENTE con un objeto JSON válido, sin texto adicional antes ni después, sin bloques de markdown ni comillas triples, con todas las frases traducidas al ${nombreIdioma} y con esta forma exacta:
{"clave1": "traducción1", "clave2": "traducción2"}`;
}

// Palabras de la empresa en cada idioma para los textos legales (las de los textos aprobados por Germán el 23/11/2026).
// Las usa el GENERADOR 19.
const TERMINOS_LEGALES = {
  en: { chofer: 'driver', deposito: 'security deposit', trato: 'el trato neutro habitual de un texto legal en inglés' },
  de: { chofer: 'Fahrer', deposito: 'Kaution', trato: 'de «Sie»' },
  fr: { chofer: 'chauffeur', deposito: 'dépôt de garantie', trato: 'de «vous»' },
  it: { chofer: 'autista', deposito: 'deposito cauzionale', trato: 'de «Lei» o impersonal, como en los textos legales italianos' },
  nl: { chofer: 'chauffeur', deposito: 'borg', trato: 'de «u»' },
  sv: { chofer: 'chaufför', deposito: 'säkerhetsdeposition', trato: 'el trato habitual de un texto legal en sueco (du o impersonal)' },
  no: { chofer: 'sjåfør', deposito: 'depositum', trato: 'el trato habitual de un texto legal en noruego (du o impersonal)' },
  fi: { chofer: 'kuljettaja', deposito: 'takuumaksu', trato: 'el trato habitual de un texto legal en finés (impersonal o sinä)' },
  ru: { chofer: 'водитель', deposito: 'гарантийный депозит', trato: 'de «вы»' }
};

// ─── GENERADOR 19 ────────────────────────────────────────────────────────────
// Traducción de los textos legales — traductor jurídico especializado en derecho español (un texto largo, por fragmentos)
// Endpoint: POST /admin/textos/legal/traducir-ia/:lang y POST /admin/textos/legal/:id/idioma/:lang/retraducir
// Botón admin: Generar lo que falta y 🔄 Volver a traducir XX (Admin → Idiomas → Páginas legales)
// Línea server.js: ~10374
function GENERADOR_TEXTOS_LEGALES(d) {
  const t = TERMINOS_LEGALES[d.lang] || null;
  const idioma = String(d.nombreIdioma || '').toLowerCase();
  return `Eres un traductor jurídico especializado en derecho español. Traduces un texto legal de la web de Traslados GC, una plataforma española de intermediación de traslados en Gran Canaria (Islas Canarias, España), del español al ${idioma}.

Qué es este texto: ${d.nombreTexto || ''}.

Reglas estrictas que nunca puedes romper:

1. No traduzcas palabra por palabra. Redáctalo como lo haría un jurista nativo de ${idioma}: con el vocabulario, el tono y las fórmulas propias de los textos legales de ese idioma, claro y preciso.
2. El contenido jurídico no cambia: el texto se rige por el derecho español. Las leyes, los organismos, los juzgados y los derechos son los de España. No los cambies por los del país del idioma ni añadas leyes, organismos o derechos que el español no nombra. No quites ni añadas obligaciones, plazos, importes, condiciones ni excepciones.
3. Las siglas y los nombres oficiales españoles (LSSI-CE, LOPDGDD, AEPD, NIF, DNI/NIE, IGIC, RETA, ITV…) se dejan como están en el español. Si el español explica qué son, explícalo también en ${idioma}.
4. Los huecos entre corchetes ([NOMBRE DE TU PLATAFORMA], [FECHA], [TU NIF]…) se copian exactamente igual, sin traducirlos ni transliterarlos. Si dentro del corchete hay una cifra con su unidad (por ejemplo [1 año] o [2 años / 24h]), se mantienen los corchetes y la cifra, y la unidad se escribe en ${idioma}.
5. Copia exactamente igual, en el mismo orden y número, las marcas de formato (<h2>, <h3>, <p>, <strong>, <ul>, <ol>, <li>, <table>, <tbody>, <tr>, <th>, <td>, <a>, <br>) y las direcciones de los enlaces. Traduce solo el texto que hay entre ellas. Única excepción: en un enlace a nuestra web (traslados-gc.onrender.com/es/), cambia «/es/» por el código del idioma («/${d.lang}/»).
${t ? `6. La persona que conduce el vehículo es siempre «chofer»: en ${idioma}, «${t.chofer}». Nunca uses otra palabra («conducente», «conductor»…).
7. El depósito de garantía se llama en ${idioma} «${t.deposito}».
8. Trato al lector: ${t.trato}.
9.` : '6.'} Usa la puntuación propia del idioma (en francés, el espacio antes de : ; ? ! y dentro de « »).
${d.glosario || ''}

${d.anterior ? `Versión anterior: esta es la traducción anterior de este texto en ${idioma}, revisada y aprobada por la empresa. Es tu modelo: conserva su redacción, sus términos y su estilo en todo lo que siga diciendo lo mismo que el español actual. Cambia solo lo que el español dice ahora distinto, añade lo nuevo y quita lo que el español ya no dice.
<<<VERSION_ANTERIOR
${d.anterior}
VERSION_ANTERIOR>>>

` : ''}${d.fragmento ? `Texto completo en español (solo para que entiendas el contexto):
<<<ESPAÑOL
${d.textoEs}
ESPAÑOL>>>

Traduce SOLO este fragmento:
<<<FRAGMENTO
${d.fragmento}
FRAGMENTO>>>` : `Texto en español que hay que traducir:
<<<ESPAÑOL
${d.textoEs}
ESPAÑOL>>>`}

${REGLA_LETRAS()}${REGLA_RUSO(idioma)}${esIdiomaRuso(idioma) ? '\n- En este texto legal, los huecos entre corchetes, las siglas oficiales españolas y las marcas se escriben como en el español: no se transliteran.' : ''}

Responde EXCLUSIVAMENTE con la traducción${d.fragmento ? ' del fragmento' : ''}, sin explicaciones, sin comillas y sin bloques de código.`;
}

// =============================================================================
module.exports = {
  GLOSARIO_BOTONES,
  GENERADOR_ALT_NUEVO_ES,
  GENERADOR_ALT_NUEVO_TODOS,
  GENERADOR_ALT_EXISTENTE_LANG,
  GENERADOR_DESTINO_TODO,
  GENERADOR_DESTINO_LOTE,
  GENERADOR_RUTAS_SEO,
  GENERADOR_INTERFAZ_TEXTOS,
  GENERADOR_NOMBRES_DESTINOS,
  GENERADOR_ALT_FOTO_RUTA,
  GENERADOR_ALT_FOTO_RUTA_TODOS,
  GENERADOR_ALT_EXISTENTE_RUTA,
  GENERADOR_CATEGORIAS_FLOTA,
  GENERADOR_CATEGORIAS_SEO,
  GENERADOR_ISLAS,
  GENERADOR_TERMINAL_PORTUARIA,
  GENERADOR_EMAIL_COMUNICACIONES,
  GENERADOR_WA_COMUNICACIONES,
  GENERADOR_FRASES_COMUNICACIONES,
  GENERADOR_TEXTOS_LEGALES,
  // (07/11/2026) Reglas comunes, también para los textos de IA que están dentro de server.js
  REGLA_LETRAS,
  REGLA_RUSO,
  fijarPalabrasLatinasRu,
  GLOSARIO_LUGARES,
  REGLA_FOTOS, // (09/11/2026)
  REGLA_NOMBRES_OFICIALES // (09/11/2026)
};
