# -*- coding: utf-8 -*-
"""
GENERADOR DE DEMOS VOZZY
Uso:
  python3 generar_demo.py "Nombre del negocio"          -> busca el lead en el Excel y genera su demo
  python3 generar_demo.py --lista "La Isla" "Dominican Blower" ...
  python3 generar_demo.py --todos --estado Connecticut  -> genera todos los de un estado

Sin APIs, sin créditos. Corre local en 1 segundo por demo.
Personalización en 3 capas:
  1) Datos duros del Excel: nombre, ciudad/barrio, rubro
  2) Guion curado por rubro (barbería, salón dominicano, estética, uñas, notario/multiservicios, genérico)
  3) DOLOR REAL: si la columna "Señal de fuga" trae quejas de reseñas, el primer mensaje
     del cliente simulado ES esa queja. (Editable a mano en DOLORES_MANUALES para el top-20.)
"""
import openpyxl, json, re, sys, os, unicodedata

EXCEL = 'vozzy_leads_maestro_UNIFICADO_21estados.xlsx'
HOJA = 'MAESTRO 21 ESTADOS'
TEMPLATE = 'template_demo.html'
SALIDA = 'demos'
WHATSAPP_DAN = '1XXXXXXXXXX'  # <-- tu numero con codigo de pais, sin +

# ---------------- dolores curados a mano (top leads) ----------------
# clave: fragmento del nombre en minusculas -> primer mensaje del cliente + linea de intro
DOLORES_MANUALES = {
  'la isla': {
    'primer_msg': 'Hola, fui la semana pasada y estaba cerrado aunque Google decía abierto 😕 ¿hoy sí están atendiendo?',
    'intro': 'Tus reseñas mencionan clientes que llegaron y encontraron cerrado, y horarios de Google desactualizados.',
  },
  'dominican blower': {
    'primer_msg': 'Hola! ¿Me pueden decir cuánto cuesta un blower? Les mando foto de mi pelo para que vean el largo',
    'intro': 'Tus clientas hoy preguntan precios por teléfono mandando fotos — cada llamada perdida es una clienta que se va al salón de al lado.',
  },
  'latinos multiservices': {
    'primer_msg': 'Buenas, necesito hacer mis taxes y una carta notariada. ¿Qué documentos llevo y cuándo me pueden atender?',
    'intro': 'Hoy agendas todo por WhatsApp a mano — cada mensaje que se queda en visto fuera de horario es un cliente que llama al de la otra cuadra.',
  },
  'ruth dominican': {
    'primer_msg': 'Hola, aparté cita la otra vez y nadie me confirmó, no supe si ir 😔 ¿puedo agendar para el sábado?',
    'intro': 'Tus reseñas mencionan citas que quedaron sin confirmar.',
  },
  'elsa beauty': {
    'primer_msg': 'Hola! Pasé por el salón y estaba cerrado, ¿qué horario tienen esta semana?',
    'intro': 'Trabajas sola — cuando estás con una clienta, el teléfono suena y nadie contesta.',
  },
}

# ---------------- guiones por rubro ----------------
def guion(rubro, negocio, dolor_msg):
    r = (rubro or '').lower()
    if 'barber' in r:
        return [
          {'who':'cliente','text': dolor_msg or 'Hola, ¿tienen turno para corte hoy en la tarde?'},
          {'who':'bot','text': f'¡Hola! 👋 Gracias por escribir a {negocio}. Sí, hoy atendemos con normalidad. Tengo espacio a las 4:30 pm y a las 6:00 pm. ¿Cuál te queda mejor?'},
          {'who':'cliente','text':'A las 6 mejor. ¿Cuánto está el corte con barba?'},
          {'who':'bot','text':'Corte + barba está en $35. Te agendo hoy 6:00 pm entonces. ¿A nombre de quién?'},
          {'who':'cliente','text':'Carlos'},
          {'who':'bot','text':'Listo Carlos ✅ Hoy 6:00 pm, corte + barba. Te mando recordatorio 1 hora antes. Si algo cambia, respóndeme por aquí y te reacomodo sin problema. ¡Te esperamos! 💈'},
        ]
    if 'dominican' in r or 'salón dominicano' in r or 'salon dominicano' in r:
        return [
          {'who':'cliente','text': dolor_msg or 'Hola, ¿cuánto está el lavado y blower? Tengo el pelo largo'},
          {'who':'bot','text': f'¡Hola mi amor! 💕 Bienvenida a {negocio}. Lavado + blower está desde $40; con pelo largo puede ser $45–50, la estilista te confirma al llegar. ¿Quieres que te aparte un turno?'},
          {'who':'cliente','text':'Sí, ¿tienen algo el sábado en la mañana?'},
          {'who':'bot','text':'El sábado tengo 9:30 am y 11:00 am disponibles. ¿Cuál prefieres?'},
          {'who':'cliente','text':'9:30 está perfecto. Me llamo María'},
          {'who':'bot','text':'¡Quedaste María! ✅ Sábado 9:30 am, lavado + blower. Te confirmo por aquí el viernes. Si necesitas dobles o tratamiento, me avisas y le digo a la estilista que separe más tiempo 💇🏽‍♀️'},
        ]
    if 'notari' in r or 'multiserv' in r or 'impuesto' in r or 'tax' in r or 'seguro' in r:
        return [
          {'who':'cliente','text': dolor_msg or 'Buenas, ¿hacen taxes? ¿Qué necesito llevar?'},
          {'who':'bot','text': f'¡Buenas! Gracias por escribir a {negocio}. Sí hacemos taxes ✅ Para empezar necesitas: ID o pasaporte, Social o ITIN, y tus W-2 o 1099. ¿Es declaración personal o de negocio?'},
          {'who':'cliente','text':'Personal, y también necesito notariar una carta'},
          {'who':'bot','text':'Perfecto, lo hacemos todo en una sola visita. Tengo mañana 10:00 am o jueves 3:00 pm. La notarización trae costo aparte de $10. ¿Cuál horario te sirve?'},
          {'who':'cliente','text':'Mañana a las 10'},
          {'who':'bot','text':'Agendado ✅ Mañana 10:00 am — taxes personales + notarización. Trae los documentos que te mencioné y la carta sin firmar (se firma frente al notario). Te mando recordatorio hoy en la noche. ¡Aquí te esperamos!'},
        ]
    if 'uña' in r or 'nail' in r:
        return [
          {'who':'cliente','text': dolor_msg or 'Hola! ¿Hacen acrílicas? ¿Cuánto cuestan?'},
          {'who':'bot','text': f'¡Hola! 💅 Gracias por escribir a {negocio}. Sí hacemos acrílicas — juego completo desde $45 según diseño. ¿Tienes alguna foto del estilo que quieres?'},
          {'who':'cliente','text':'Sí, algo sencillo francés. ¿Tienen hoy?'},
          {'who':'bot','text':'Francés clásico está en $50. Hoy tengo 2:00 pm y 5:30 pm. ¿Te aparto alguno?'},
          {'who':'cliente','text':'5:30 porfa, soy Jessica'},
          {'who':'bot','text':'¡Listo Jessica! ✅ Hoy 5:30 pm, acrílicas francés. Dura aprox 1h 30min. Te mando recordatorio antes. ¡Nos vemos! ✨'},
        ]
    if 'est' in r and ('tica' in r or 'spa' in r):
        return [
          {'who':'cliente','text': dolor_msg or 'Hola, ¿hacen limpieza facial? ¿Necesito cita?'},
          {'who':'bot','text': f'¡Hola! 🌿 Bienvenida a {negocio}. Sí hacemos limpieza facial profunda — $60, dura 50 min. Atendemos con cita para dedicarte el tiempo completo. ¿Qué día te gustaría?'},
          {'who':'cliente','text':'¿El viernes en la tarde tienen?'},
          {'who':'bot','text':'El viernes tengo 3:00 pm y 5:00 pm libres. ¿Cuál te acomoda?'},
          {'who':'cliente','text':'3 pm. Ana López'},
          {'who':'bot','text':'Agendada Ana ✅ Viernes 3:00 pm, limpieza facial profunda. Ven con la cara sin maquillaje si puedes. Te confirmo el jueves por aquí 💆🏽‍♀️'},
        ]
    # genérico salón/peluquería
    return [
      {'who':'cliente','text': dolor_msg or 'Hola, ¿están atendiendo hoy? ¿Necesito cita?'},
      {'who':'bot','text': f'¡Hola! 👋 Gracias por escribir a {negocio}. Sí estamos atendiendo. Trabajamos con cita para no hacerte esperar — tengo hoy 4:00 pm o mañana 10:30 am. ¿Cuál te queda mejor?'},
      {'who':'cliente','text':'Hoy a las 4. ¿Qué precios manejan?'},
      {'who':'bot','text':'Te paso los principales: corte desde $25, color desde $65, peinado desde $35. ¿Qué servicio quieres para hoy?'},
      {'who':'cliente','text':'Corte nomás. Soy Luis'},
      {'who':'bot','text':'¡Listo Luis! ✅ Hoy 4:00 pm, corte. Te mando recordatorio 1 hora antes. Cualquier cambio me escribes por aquí. ¡Te esperamos!'},
    ]

# ---------------- helpers ----------------
def slug(s):
    s = unicodedata.normalize('NFKD', s).encode('ascii','ignore').decode()
    return re.sub(r'[^a-z0-9]+','-', s.lower()).strip('-')

def dolor_de_senal(senal):
    """Extrae un primer mensaje del cliente desde la señal de fuga si contiene una queja real."""
    if not senal: return None, None
    s = senal.lower()
    if 'cerrado' in s or 'horario' in s:
        return ('Hola, pasé y estaba cerrado aunque Google decía abierto 😕 ¿hoy sí están atendiendo?',
                'Tus reseñas mencionan horarios confusos — clientes que llegan y encuentran cerrado.')
    if 'cita fallida' in s or 'no atendida' in s or 'sin confirmar' in s:
        return ('Hola, la otra vez aparté cita y nadie me confirmó 😔 ¿puedo agendar de nuevo?',
                'Tus reseñas mencionan citas que quedaron sin confirmar.')
    if 'precio' in s and ('teléfono' in s or 'telefono' in s or 'foto' in s):
        return ('Hola, ¿me dicen precios? Les mando una foto para que vean cómo lo tengo',
                'Tus clientes hoy preguntan precios llamando o mandando fotos — y cada llamada perdida se va a la competencia.')
    if 'whatsapp' in s and 'manual' in s:
        return (None, 'Hoy agendas por WhatsApp a mano — los mensajes fuera de horario se quedan en visto.')
    return None, None

def genera(fila, template):
    num, estado, ciudad, negocio, rubro, tel, rating, reviews, senal, link, web, lote = fila[:12]
    negocio = str(negocio).strip()
    key = negocio.lower()
    manual = next((v for k,v in DOLORES_MANUALES.items() if k in key), None)
    if manual:
        dolor_msg, intro = manual['primer_msg'], manual['intro']
    else:
        dolor_msg, intro = dolor_de_senal(str(senal or ''))
    intro = intro or f'Hoy tus clientes te escriben y llaman a toda hora — y cuando estás ocupado, nadie responde.'
    convo = guion(str(rubro or ''), negocio, dolor_msg)
    outro = f'Cada mensaje sin responder en {ciudad} es una cita que se lleva otro negocio.'
    cta = f'Hola Dan, vi el demo de {negocio} y quiero saber más'
    html = (template
        .replace('{{NEGOCIO}}', negocio)
        .replace('{{INICIAL}}', negocio[0].upper())
        .replace('{{CIUDAD}}', str(ciudad or ''))
        .replace('{{INTRO_LINEA}}', intro)
        .replace('{{OUTRO_LINEA}}', outro)
        .replace('{{WHATSAPP_DAN}}', WHATSAPP_DAN)
        .replace('{{CTA_TEXTO}}', cta.replace(' ', '%20'))
        .replace('{{CONVO_JSON}}', json.dumps(convo, ensure_ascii=False)))
    return slug(negocio) + '.html', html

def main():
    args = sys.argv[1:]
    wb = openpyxl.load_workbook(EXCEL, data_only=True)
    ws = wb[HOJA]
    filas = list(ws.iter_rows(min_row=2, values_only=True))
    modo_chat = '--chat' in args
    template = open(TEMPLATE if modo_chat else 'template_web.html', encoding='utf-8').read()
    os.makedirs(SALIDA, exist_ok=True)

    objetivo = []
    if '--todos' in args:
        estado = args[args.index('--estado')+1] if '--estado' in args else None
        objetivo = [f for f in filas if not estado or str(f[1]).lower()==estado.lower()]
    else:
        nombres = [a for a in args if not a.startswith('--')]
        for n in nombres:
            hit = [f for f in filas if n.lower() in str(f[3]).lower()]
            if not hit:
                print(f'⚠️  No encontrado en el maestro: {n}'); continue
            objetivo.extend(hit[:1])

    for f in objetivo:
        fn, html = (genera if modo_chat else genera_web_v3)(f, template)
        open(os.path.join(SALIDA, fn), 'w', encoding='utf-8').write(html)
        print(f'✅ {f[3]} ({f[1]}) -> {SALIDA}/{fn}')
    print(f'\nTotal: {len(objetivo)} demos generados.')


# ==================== V2: PÁGINA WEB PERSONALIZADA ====================
PALETAS = {
  'barberia':   {'C_TINTA':'#131a24','C_FONDO':'#f2efe8','C_ACENTO':'#b8860b','C_ACENTO2':'#1f2c3d','C_CLARO':'#f2efe8'},
  'dominicano': {'C_TINTA':'#33101f','C_FONDO':'#fdf3f0','C_ACENTO':'#c2185b','C_ACENTO2':'#7b1f47','C_CLARO':'#fdf3f0'},
  'estetica':   {'C_TINTA':'#1e2a24','C_FONDO':'#f1f4ee','C_ACENTO':'#4c7a5e','C_ACENTO2':'#2c4436','C_CLARO':'#f1f4ee'},
  'unas':       {'C_TINTA':'#2a1b33','C_FONDO':'#f7f2fa','C_ACENTO':'#8e44ad','C_ACENTO2':'#5b2c7d','C_CLARO':'#f7f2fa'},
  'servicios':  {'C_TINTA':'#122417','C_FONDO':'#f0f4ef','C_ACENTO':'#1a6b45','C_ACENTO2':'#0d3d27','C_CLARO':'#f0f4ef'},
  'salon':      {'C_TINTA':'#241419','C_FONDO':'#faf4ef','C_ACENTO':'#b4462e','C_ACENTO2':'#6e2a1c','C_CLARO':'#faf4ef'},
}
def clasifica(rubro):
    r = (rubro or '').lower()
    if 'barber' in r: return 'barberia'
    if 'dominican' in r: return 'dominicano'
    if 'uña' in r or 'nail' in r: return 'unas'
    if 'notari' in r or 'multiserv' in r or 'impuesto' in r or 'tax' in r or 'seguro' in r: return 'servicios'
    if ('est' in r and 'tica' in r) or 'spa' in r: return 'estetica'
    return 'salon'

COPY = {
  'barberia': {
    'tagline':'Cortes con precisión, barba definida y el ambiente de barbería de barrio que ya conoces. Reserva en segundos por WhatsApp — sin llamadas, sin esperas.',
    'servicios':[('Corte clásico','Tijera o máquina, acabado con navaja','$25'),
                 ('Corte + barba','El combo completo','$35'),
                 ('Diseño / líneas','Detalle personalizado','$10+'),
                 ('Niños','Menores de 12','$18')],
    'hook':'¿Eres el dueño de {negocio}?'
  },
  'dominicano': {
    'tagline':'El blower dominicano de verdad — lavado, secado y ese brillo que solo sabemos dar. Aparta tu turno por WhatsApp y llega directo a tu silla.',
    'servicios':[('Lavado + blower','El clásico de la casa','$40+'),
                 ('Dobles / rolos','Con secadora','$45+'),
                 ('Tratamiento profundo','Keratina, hidratación','$60+'),
                 ('Tinte + blower','Color completo','$85+')],
    'hook':'¿Eres la dueña de {negocio}?'
  },
  'estetica': {
    'tagline':'Cuidado facial y corporal con cita — para que cada sesión sea tu momento, sin salas de espera. Agenda por WhatsApp al instante.',
    'servicios':[('Limpieza facial profunda','50 min','$60'),
                 ('Facial hidratante','40 min','$50'),
                 ('Depilación cejas','Diseño incluido','$15'),
                 ('Masaje relajante','60 min','$70')],
    'hook':'¿Eres la dueña de {negocio}?'
  },
  'unas': {
    'tagline':'Acrílicas, gel y diseños que duran — hechos con calma y con cita, para que salgas con las manos que querías. Reserva por WhatsApp.',
    'servicios':[('Acrílicas juego completo','Según diseño','$45+'),
                 ('Gel / semipermanente','Manos','$35'),
                 ('Francés clásico','Manos','$50'),
                 ('Pedicure spa','Con masaje','$40')],
    'hook':'¿Eres la dueña de {negocio}?'
  },
  'servicios': {
    'tagline':'Taxes, notarizaciones y trámites — en español, sin vueltas y con cita para no hacerte perder el día. Escríbenos por WhatsApp y te decimos exactamente qué llevar.',
    'servicios':[('Declaración de taxes personal','W-2 / 1099','$120+'),
                 ('Taxes de negocio','Self-employed / LLC','$250+'),
                 ('Notarización','Por documento','$10'),
                 ('ITIN / trámites','Consulta primero','Cotizar')],
    'hook':'¿Eres el dueño de {negocio}?'
  },
  'salon': {
    'tagline':'Corte, color y peinado con cita — llega a tu hora y sal como querías. Reserva por WhatsApp en menos de un minuto.',
    'servicios':[('Corte de dama','Lavado incluido','$25+'),
                 ('Color completo','Desde raíz','$65+'),
                 ('Peinado / evento','Ondas, recogido','$35+'),
                 ('Corte caballero','Clásico','$20')],
    'hook':'¿Eres quien maneja {negocio}?'
  },
}

def genera_web(fila, template):
    num, estado, ciudad, negocio, rubro, tel, rating, reviews, senal, link, web, lote = fila[:12]
    negocio = str(negocio).strip()
    cat = clasifica(str(rubro or ''))
    pal = PALETAS[cat]; cp = COPY[cat]
    key = negocio.lower()
    manual = next((v for k,v in DOLORES_MANUALES.items() if k in key), None)
    dolor_msg = manual['primer_msg'] if manual else dolor_de_senal(str(senal or ''))[0]
    convo = guion(str(rubro or ''), negocio, dolor_msg)
    # rating real
    try:
        rt = float(rating); rv = int(reviews)
        stars = '★'*round(rt) + '☆'*(5-round(rt))
        rating_block = f'<span class="s">{stars}</span> {rt} · <a href="{link}" target="_blank">{rv} reseñas en Google</a>'
    except (TypeError, ValueError):
        rating_block = f'<a href="{link}" target="_blank">Ver en Google Maps ↗</a>'
    serv_html = '\n'.join(
        f'<div class="serv-row"><div><div class="n">{n}</div><div class="d">{d}</div></div><div class="p">{p}</div></div>'
        for n,d,p in cp['servicios'])
    telefono = str(tel) if tel and 'PEND' not in str(tel).upper() else 'Por WhatsApp'
    cta = f'Hola Dan, vi la página de {negocio} y quiero saber más'
    html = template
    for k,v in pal.items(): html = html.replace('{{'+k+'}}', v)
    html = (html
        .replace('{{NEGOCIO}}', negocio)
        .replace('{{INICIAL}}', negocio[0].upper())
        .replace('{{CIUDAD}}', str(ciudad or ''))
        .replace('{{TAGLINE}}', cp['tagline'])
        .replace('{{RATING_BLOCK}}', rating_block)
        .replace('{{SERVICIOS_HTML}}', serv_html)
        .replace('{{MAPS_LINK}}', str(link or '#'))
        .replace('{{TELEFONO}}', telefono)
        .replace('{{DUENO_HOOK}}', cp['hook'].format(negocio=negocio))
        .replace('{{WHATSAPP_DAN}}', WHATSAPP_DAN)
        .replace('{{CTA_TEXTO}}', cta.replace(' ','%20'))
        .replace('{{CONVO_JSON}}', json.dumps(convo, ensure_ascii=False)))
    return slug(negocio) + '-web.html', html


import json as _json
try:
    ENRIQ = _json.load(open('enriquecido.json', encoding='utf-8'))
except FileNotFoundError:
    ENRIQ = {}

DIAS = {'Monday':'Lun','Tuesday':'Mar','Wednesday':'Mié','Thursday':'Jue','Friday':'Vie','Saturday':'Sáb','Sunday':'Dom'}
def formatea_horario(hours):
    if not hours: return 'Lun–Sáb<br>9:00 am – 7:00 pm'
    # agrupa días consecutivos con el mismo horario
    parsed = []
    for h in hours:
        d, _, t = h.partition(': ')
        t = t.replace('\u202f',' ').replace('\u2009',' ').replace('\u2013','–').replace('Closed','Cerrado')
        parsed.append((DIAS.get(d,d), t.strip()))
    grupos = []
    for d,t in parsed:
        if grupos and grupos[-1][2]==t: grupos[-1][1]=d
        else: grupos.append([d,d,t])
    lineas = []
    for a,b,t in grupos:
        rango = a if a==b else f'{a}–{b}'
        lineas.append(f'{rango}: {t}')
    return '<br>'.join(lineas)

def genera_web_v3(fila, template):
    num, estado, ciudad, negocio, rubro, tel, rating, reviews, senal, link, web, lote = fila[:12]
    negocio = str(negocio).strip()
    cat = clasifica(str(rubro or ''))
    pal = PALETAS[cat]; cp = COPY[cat]
    key = negocio.lower()
    enr = next((v for k,v in ENRIQ.items() if k in key), {})
    manual = next((v for k,v in DOLORES_MANUALES.items() if k in key), None)
    dolor_msg = manual['primer_msg'] if manual else dolor_de_senal(str(senal or ''))[0]
    convo = guion(str(rubro or ''), negocio, dolor_msg)
    rt_v = enr.get('rating', rating); rv_v = enr.get('reviews', reviews)
    tel_v = enr.get('tel', tel)
    try:
        rt = float(rt_v); rv = int(rv_v)
        stars = '★'*round(rt) + '☆'*(5-round(rt))
        rating_block = f'<span class="s">{stars}</span> {rt} · <a href="{link}" target="_blank">{rv} reseñas en Google</a>'
    except (TypeError, ValueError):
        rating_block = f'<a href="{link}" target="_blank">Ver en Google Maps ↗</a>'
    serv_html = '\n'.join(
        f'<div class="serv-row"><div><div class="n">{n}</div><div class="d">{d}</div></div><div class="p">{p}</div></div>'
        for n,d,p in cp['servicios'])
    quote_html = ''
    if enr.get('quote'):
        quote_html = f'''<section class="quote rv"><span class="qmark">"</span><p>{enr['quote']}</p><div class="who">— Reseña real en tu Google Maps</div></section>'''
    marquee = ''.join(f'<span>{x}</span><span>✦</span>' for x in
        ['Citas por WhatsApp', str(ciudad or '').upper(), 'Respuesta inmediata', 'Español · English'])
    telefono = str(tel_v) if tel_v and 'PEND' not in str(tel_v).upper() else 'Por WhatsApp'
    cta = f'Hola Dan, vi la página de {negocio} y quiero saber más'
    import urllib.parse
    html = template
    for k,v in pal.items(): html = html.replace('{{'+k+'}}', v)
    html = (html
        .replace('{{NEGOCIO}}', negocio)
        .replace('{{INICIAL}}', negocio[0].upper())
        .replace('{{CIUDAD}}', str(ciudad or ''))
        .replace('{{TAGLINE}}', cp['tagline'])
        .replace('{{RATING_BLOCK}}', rating_block)
        .replace('{{SERVICIOS_HTML}}', serv_html)
        .replace('{{QUOTE_HTML}}', quote_html)
        .replace('{{MARQUEE}}', marquee)
        .replace('{{HORARIO}}', formatea_horario(enr.get('hours')))
        .replace('{{MAPS_LINK}}', str(link or '#'))
        .replace('{{TELEFONO}}', telefono)
        .replace('{{DUENO_HOOK}}', cp['hook'].format(negocio=negocio))
        .replace('{{WHATSAPP_DAN}}', WHATSAPP_DAN)
        .replace('{{CTA_TEXTO}}', urllib.parse.quote(cta))
        .replace('{{CONVO_JSON}}', json.dumps(convo, ensure_ascii=False)))
    return slug(negocio) + '-web.html', html

if __name__ == '__main__':
    main()
