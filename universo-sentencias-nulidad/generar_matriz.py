# -*- coding: utf-8 -*-
"""Genera la matriz del universo de 40 sentencias del TEPJF sobre nulidad de
elección por violación a principios constitucionales (1997-2025)."""

from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

PORTAL = "Portal de sentencias TEPJF (buscar por expediente)"

# Nº, Expediente, Órgano, Año, Elección impugnada, Entidad, Régimen, Principios,
# Sentido, Cuestión probatoria, Verificación, Fuente
FILAS = [
 (1, "SUP-JRC-487/2000 y acumulado SUP-JRC-489/2000", "Sala Superior", 2000,
  "Gubernatura", "Tabasco",
  "Causal abstracta (construcción jurisprudencial; arts. 39, 41, 99 y 116 CPEUM)",
  "Elecciones libres y auténticas; sufragio libre; equidad",
  "Nulidad decretada",
  "Caso fundacional. Acredita compra masiva de votos y uso de recursos públicos a partir de un cúmulo indiciario; fija la tríada gravedad – generalidad – determinancia como carga de la parte actora.",
  "A – identificada con fuente", PORTAL),
 (2, "SUP-JRC-200/2001", "Sala Superior", 2001,
  "Ayuntamiento / cargo local (por confirmar)", "Por confirmar",
  "Causal abstracta", "Certeza y legalidad", "Por confirmar",
  "Expediente localizado en el corpus del portal dentro de la línea de nulidad por principios; revisar apartado de pruebas.",
  "B – expediente localizado; materia por confirmar",
  "https://www.te.gob.mx/sentenciasHTML/convertir/expediente/SUP-JRC-00200-2001"),
 (3, "SUP-JRC-233/2001", "Sala Superior", 2001,
  "Cargo local (por confirmar)", "Por confirmar",
  "Causal abstracta", "Certeza y legalidad", "Por confirmar",
  "Localizada por búsqueda de 'nulidad de la elección' + principios rectores; verificar si hubo pronunciamiento probatorio.",
  "B – expediente localizado; materia por confirmar",
  "https://www.te.gob.mx/sentenciasHTML/convertir/expediente/SUP-JRC-233-2001-"),
 (4, "SUP-JRC-376/2003", "Sala Superior", 2003,
  "Cargo local (por confirmar)", "Por confirmar",
  "Causal abstracta", "Certeza y legalidad", "Por confirmar",
  "Aparece en el corpus de sentencias de nulidad del periodo de vigencia de la causal abstracta.",
  "B – expediente localizado; materia por confirmar",
  "https://www.te.gob.mx/sentenciasHTML/convertir/expediente/SUP-JRC-00376-2003"),
 (5, "SUP-JRC-548/2003 y acumulados SUP-JRC-551/2003 y SUP-JRC-552/2003", "Sala Superior", 2003,
  "Ayuntamiento (Zamora)", "Michoacán",
  "Causal abstracta y causal genérica", "Principios rectores del proceso electoral",
  "Nulidad no decretada (por confirmar el resolutivo)",
  "La coalición actora invocó simultáneamente causal abstracta y genérica; la Sala examina si el material probatorio acredita irregularidades generalizadas y determinantes.",
  "A – identificada con fuente",
  "https://www.te.gob.mx/sentenciasHTML/convertir/expediente/SUP-JRC-548-2003-"),
 (6, "SUP-JIN-212/2006", "Sala Superior", 2006,
  "Presidencia de la República", "Federal",
  "Causal abstracta / principios constitucionales (art. 41 CPEUM)",
  "Certeza", "Pretensión desestimada",
  "Niega el recuento total de las 130,477 casillas solicitado como vía para acreditar la nulidad: fija que la petición probatoria debe justificarse casilla por casilla y no de forma genérica.",
  "A – identificada con fuente", PORTAL),
 (7, "SUP-JRC-604/2007 y acumulado SUP-JRC-605/2007", "Sala Superior", 2007,
  "Ayuntamiento (Yurécuaro)", "Michoacán",
  "Nulidad por violación a principios constitucionales (art. 130 CPEUM)",
  "Laicidad / separación Iglesia-Estado; libertad del sufragio",
  "Nulidad decretada",
  "Valora propaganda religiosa en actos proselitistas: prueba documental y testimonial contextualizada; sostiene que la causal no requiere previsión literal en la ley.",
  "A – identificada con fuente",
  "https://www.te.gob.mx/sentenciasHTML/convertir/expediente/SUP-JRC-0604-2007"),
 (8, "SUP-JRC-11/2009", "Sala Superior", 2009,
  "Cargo local (por confirmar)", "Por confirmar",
  "Principios constitucionales (post reforma 2007)", "Certeza y legalidad", "Por confirmar",
  "Expediente del corpus posterior a la supresión legislativa de la causal abstracta; útil para medir el repliegue probatorio del periodo.",
  "B – expediente localizado; materia por confirmar",
  "https://www.te.gob.mx/media/SentenciasN/pdf/Superior/SUP-JRC-0011-2009.htm"),
 (9, "SUP-JRC-27/2009", "Sala Superior", 2009,
  "Cargo local", "Por confirmar",
  "Principios constitucionales", "Certeza y legalidad",
  "Nulidad no decretada",
  "Desarrolla la determinancia como requisito de procedencia y sostiene que la nulidad solo procede cuando las violaciones sustanciales están 'plenamente acreditadas'.",
  "A – identificada con fuente",
  "https://www.scjn.gob.mx/sites/default/files/sentencias_salas_tepjf/documento/2017-04/SUP-JRC-27-2009.pdf"),
 (10, "SUP-JRC-306/2011", "Sala Superior", 2011,
  "Cargo local (por confirmar)", "Por confirmar",
  "Principios constitucionales", "Certeza, legalidad, equidad", "Por confirmar",
  "Expediente localizado en la búsqueda temática de nulidad de elección; verificar el apartado de valoración probatoria.",
  "B – expediente localizado; materia por confirmar",
  "https://www.te.gob.mx/sentenciasHTML/convertir/expediente/SUP-JRC-00306-2011"),
 (11, "SUP-JIN-359/2012", "Sala Superior", 2012,
  "Presidencia de la República", "Federal",
  "Principios constitucionales (arts. 41 y 134 CPEUM)",
  "Equidad, libertad del sufragio, imparcialidad en el uso de recursos",
  "Nulidad no decretada (agravios infundados)",
  "Pieza central del universo: fija carga y estándar de prueba en el sistema dispositivo, descarta la eficacia probatoria de notas periodísticas e indicios aislados y exige acreditar hechos, gravedad y determinancia.",
  "A – identificada con fuente",
  "https://www.te.gob.mx/sites/default/files/68_sup_jin_359_2012.pdf"),
 (12, "SUP-REC-1092/2015", "Sala Superior", 2015,
  "Ayuntamiento (Chiautla)", "Estado de México",
  "Nulidad por violación a principios constitucionales (art. 130 CPEUM)",
  "Laicidad / separación Iglesia-Estado",
  "Nulidad decretada",
  "Acredita la participación del candidato en misa de 'bendición del proyecto' con invitaciones difundidas; valora la prueba en su contexto comunitario y la diferencia entre primero y segundo lugar.",
  "A – identificada con fuente", PORTAL),
 (13, "SUP-JRC-678/2015 y acumulado SUP-JDC-1272/2015", "Sala Superior", 2015,
  "Gubernatura", "Colima",
  "Principios constitucionales (art. 134 CPEUM y 59 Const. local)",
  "Neutralidad, imparcialidad y equidad",
  "Nulidad decretada",
  "Valora la intervención indebida de funcionarios del gobierno estatal como conjunto de irregularidades graves; ordena elección extraordinaria. Caso obligado para el análisis de determinancia cualitativa.",
  "A – identificada con fuente",
  "https://www.te.gob.mx/sentenciasHTML/convertir/expediente/SUP-JRC-00678-2015"),
 (14, "SX-JRC-16/2016", "Sala Regional Xalapa", 2016,
  "Ayuntamiento (por confirmar)", "Tercera circunscripción",
  "Principios constitucionales", "Certeza y legalidad", "Por confirmar",
  "Expediente localizado en búsqueda de nulidad por principios en Sala Xalapa; verificar materia y valoración probatoria.",
  "B – expediente localizado; materia por confirmar",
  "https://www.te.gob.mx/sentenciasHTML/convertir/expediente/SX-JRC-0016-2016-"),
 (15, "SX-JRC-85/2017", "Sala Regional Xalapa", 2017,
  "Ayuntamiento (por confirmar)", "Tercera circunscripción",
  "Principios constitucionales", "Certeza y legalidad", "Por confirmar",
  "Localizada en el mismo corpus regional; contrastar con SUP-REC-1343/2017 y SUP-REC-1401/2017.",
  "B – expediente localizado; materia por confirmar",
  "https://www.te.gob.mx/sentenciasHTML/convertir/expediente/SX-JRC-0085-2017-"),
 (16, "SUP-REC-1343/2017", "Sala Superior", 2017,
  "Ayuntamiento (Tamiahua, según nota periodística)", "Veracruz",
  "Nulidad constitucional por rebase de tope de gastos (art. 41, base VI CPEUM)",
  "Equidad en la contienda",
  "Nulidad decretada",
  "Sustenta la nulidad en el dictamen de fiscalización del INE (rebase de 63.73%) y construye la determinancia en clave cuantitativa y cualitativa. Confirmar identidad del municipio en el expediente.",
  "A – identificada con fuente (municipio por confirmar)",
  "https://www.te.gob.mx/EE/SUP/2017/REC/1343/SUP_2017_REC_1343-682182.pdf"),
 (17, "SUP-REC-1401/2017 y acumulados", "Sala Superior", 2017,
  "Ayuntamientos (por confirmar)", "Veracruz",
  "Nulidad constitucional por rebase de tope de gastos", "Equidad", "Por confirmar",
  "Bloque paralelo al SUP-REC-1343/2017; útil para comparar el uso probatorio de los dictámenes de fiscalización.",
  "B – expediente localizado; materia por confirmar",
  "https://www.te.gob.mx/media/SentenciasN/pdf/Superior/SUP-REC-1401-2017.pdf"),
 (18, "SUP-JDC-1014/2017 y acumulado SUP-JRC-398/2017", "Sala Superior", 2017,
  "Gubernatura", "Coahuila",
  "Principios constitucionales y art. 41, base VI CPEUM",
  "Equidad; legalidad en el financiamiento y gasto",
  "Validez confirmada (nulidad negada)",
  "Sede del estándar reiterado: para anular, las pruebas deben acreditar 'más allá de toda duda' irregularidades graves, generalizadas y con impacto real y tangible en el resultado.",
  "A – identificada con fuente", PORTAL),
 (19, "SUP-JRC-399/2017", "Sala Superior", 2017,
  "Gubernatura (cadena impugnativa Coahuila)", "Coahuila",
  "Principios constitucionales", "Equidad y legalidad", "Por confirmar",
  "Integra la cadena impugnativa de la elección de Coahuila 2017; revisar tratamiento de dictámenes de fiscalización.",
  "B – expediente localizado; materia por confirmar",
  "https://www.te.gob.mx/sentenciasHTML/convertir/expediente/SUP-JRC-0399-2017-"),
 (20, "SUP-JRC-171/2018", "Sala Superior", 2018,
  "Gubernatura", "Puebla",
  "Principios constitucionales", "Certeza, imparcialidad, legalidad, máxima publicidad, objetividad",
  "Revoca y ordena recuento total (nulidad no decretada en esa etapa)",
  "Ordena el recuento de la totalidad de casillas de los 26 distritos como remedio probatorio previo a resolver la pretensión de nulidad.",
  "A – identificada con fuente",
  "https://www.te.gob.mx/sentenciasHTML/convertir/expediente/SUP-JRC-0171-2018-"),
 (21, "SUP-REC-1638/2018 y acumulados", "Sala Superior", 2018,
  "Ayuntamiento (Monterrey)", "Nuevo León",
  "Nulidad por violación a principios constitucionales",
  "Certeza; autenticidad del sufragio",
  "Nulidad decretada",
  "Caso paradigmático de valoración probatoria: cadena de custodia, 28 paquetes no contabilizados, 69 faltantes al cierre de bodega y recuento con lonas; determinancia por diferencia de 4,679 votos (menos de 1%).",
  "A – identificada con fuente",
  "https://www.te.gob.mx/media/SentenciasN/pdf/Superior/SUP-REC-1638-2018.pdf"),
 (22, "Sala Regional Monterrey – juicio de inconformidad, distrito 01 (Jesús María), 2018 (expediente por confirmar)",
  "Sala Regional Monterrey", 2018,
  "Diputación federal, distrito 01", "Aguascalientes",
  "Principios constitucionales (arts. 41 y 134 CPEUM)",
  "Imparcialidad y equidad",
  "Nulidad decretada",
  "Tiene por acreditadas intervenciones del gobernador el día de la jornada, calificadas como sustantivas, generalizadas y determinantes. Falta capturar la clave exacta del expediente (SM-JIN).",
  "B – caso identificado; expediente por confirmar", PORTAL),
 (23, "SCM-JRC-212/2018", "Sala Regional Ciudad de México", 2018,
  "Cargo local (por confirmar)", "Cuarta circunscripción",
  "Principios constitucionales", "Certeza y legalidad", "Por confirmar",
  "Expediente localizado en el corpus regional 2018; verificar si hubo pretensión de nulidad de elección.",
  "B – expediente localizado; materia por confirmar",
  "https://www.te.gob.mx/sentenciasHTML/convertir/expediente/SCM-JRC-0212-2018-"),
 (24, "SUP-REC-1890/2018", "Sala Superior", 2018,
  "Cargo local (Ciudad de México)", "Ciudad de México",
  "Principios constitucionales", "Certeza; laicidad (por confirmar)", "Por confirmar",
  "Citada junto con la línea de laicidad; confirmar materia y valoración probatoria.",
  "B – expediente localizado; materia por confirmar",
  "https://www.te.gob.mx/media/SentenciasN/pdf/Superior/SUP-REC-1890-2018.pdf"),
 (25, "SUP-JRC-166/2021 y acumulados SUP-JRC-167/2021 y SUP-JRC-180/2021", "Sala Superior", 2021,
  "Gubernatura", "Michoacán",
  "Principios constitucionales", "Libertad del sufragio; certeza; autenticidad",
  "Nulidad no decretada",
  "Planteamiento novedoso de violencia generalizada e injerencia del crimen organizado: exige que la incidencia probada en algunas secciones tenga efecto generalizado o trascendente para toda la entidad.",
  "A – identificada con fuente",
  "https://www.te.gob.mx/media/SentenciasN/pdf/superior/SUP-JRC-0166-2021.pdf"),
 (26, "SG-JRC-304/2021 y relacionados", "Sala Regional Guadalajara", 2021,
  "Ayuntamiento (San Pedro Tlaquepaque)", "Jalisco",
  "Principios constitucionales (art. 130 CPEUM)", "Laicidad",
  "Acredita la violación pero no decreta la nulidad (revocada por Sala Superior)",
  "Contraste probatorio clave: da por probada la intervención del ministro de culto y, pese a ello, no la estima determinante; la Sala Superior revierte esa conclusión.",
  "A – identificada con fuente", PORTAL),
 (27, "SUP-REC-1874/2021 y acumulado SUP-REC-1876/2021", "Sala Superior", 2021,
  "Ayuntamiento (San Pedro Tlaquepaque)", "Jalisco",
  "Principios constitucionales (art. 130 CPEUM)", "Laicidad / separación Iglesia-Estado",
  "Nulidad decretada",
  "Fija el test de valoración: contexto sociopolítico, jerarquía del ministro de culto, contenido del mensaje y cercanía con la jornada; determinancia con diferencia de 2,529 votos (1.29%).",
  "A – identificada con fuente",
  "https://www.te.gob.mx/sentenciasHTML/convertir/expediente/SUP-REC-1874-2021"),
 (28, "SUP-REC-1861/2021", "Sala Superior", 2021,
  "Ayuntamiento (Iliatenco)", "Guerrero",
  "Principios constitucionales; violencia política en razón de género",
  "Certeza; paridad; derecho a ser votada libre de violencia",
  "Nulidad decretada",
  "Primera nulidad por VPG: valora 14 pintas con mensajes discriminatorios bajo perspectiva de género e interseccional; determinancia con 53 votos de diferencia (0.97%).",
  "A – identificada con fuente",
  "https://www.te.gob.mx/Informacion_juridiccional/sesion_publica/ejecutoria/sentencias/SUP-REC-1861-2021.pdf"),
 (29, "SUP-REC-2136/2021", "Sala Superior", 2021,
  "Ayuntamiento (San Pablo Villa de Mitla)", "Oaxaca",
  "Nulidad constitucional por rebase de tope de gastos (art. 41, base VI CPEUM)",
  "Equidad en la contienda",
  "Nulidad decretada",
  "La prueba determinante es el dictamen de fiscalización del INE; discute el traslado del rebase acreditado en sede administrativa al juicio de nulidad.",
  "A – identificada con fuente", PORTAL),
 (30, "SX-JDC-1635/2021 y acumulado SX-JRC-653/2021", "Sala Regional Xalapa", 2021,
  "Ayuntamiento (Amatitlán)", "Veracruz",
  "Nulidad constitucional por rebase de tope de gastos", "Equidad",
  "Nulidad decretada",
  "Rebase acreditado de 18.78%; aplica el umbral del 5% de rebase y el de diferencia menor al 5% entre primero y segundo lugar como reglas de determinancia tasada.",
  "A – identificada con fuente",
  "https://www.te.gob.mx/media/SentenciasN/pdf/xalapa/SX-JDC-1635-2021.pdf"),
 (31, "SX-JDC-1667/2021", "Sala Regional Xalapa", 2021,
  "Ayuntamiento (Tlacotepec de Mejía)", "Veracruz",
  "Nulidad constitucional por rebase de tope de gastos", "Equidad",
  "Nulidad decretada",
  "Rebase acreditado de 40.54% con la misma metodología probatoria del caso Amatitlán; par ideal para comparar magnitudes de rebase.",
  "A – identificada con fuente", PORTAL),
 (32, "Sala Regional Xalapa, elección de Salina Cruz, 2021 (expediente por confirmar)",
  "Sala Regional Xalapa", 2021,
  "Ayuntamiento (Salina Cruz)", "Oaxaca",
  "Principios constitucionales", "Legalidad y certeza",
  "Nulidad decretada",
  "Anula por vicios en la etapa de resultados (cómputo); complementa al caso Monterrey en materia de certeza documental. Falta capturar la clave del expediente.",
  "B – caso identificado; expediente por confirmar", PORTAL),
 (33, "SX-JRC-472/2021 y acumulado", "Sala Regional Xalapa", 2021,
  "Ayuntamiento (por confirmar)", "Tercera circunscripción",
  "Nulidad de votación en casillas y principios constitucionales", "Certeza y legalidad",
  "Nulidad parcial (18 casillas) y modificación de resultados",
  "Contrasta el estándar de la nulidad de casilla con el de la nulidad de elección; útil como contraste metodológico del universo.",
  "A – identificada con fuente",
  "https://www.te.gob.mx/media/SentenciasN/pdf/xalapa/SX-JRC-0472-2021.pdf"),
 (34, "SUP-JIN-256/2025", "Sala Superior", 2025,
  "Magistraturas del Tribunal de Disciplina Judicial (elección judicial)", "Federal",
  "Principios constitucionales", "Libertad del sufragio; equidad; autenticidad",
  "Nulidad no decretada (pretensión infundada)",
  "La mayoría estima no acreditadas la elaboración de los 'acordeones', su distribución masiva, su uso en la jornada ni su carácter determinante; se aportaron 87 acordeones físicos, 225 en fotografía o captura, 3 videos, 17 publicaciones de Facebook y 16 de X. Votos en contra de Otálora Malassis y Rodríguez Mondragón (3-2).",
  "A – identificada con fuente", PORTAL),
 (35, "SUP-JRC-79/2022 y acumulados SUP-JRC-80/2022 y SUP-JRC-81/2022", "Sala Superior", 2022,
  "Gubernatura", "Aguascalientes",
  "Nulidad constitucional por rebase de tope de gastos (art. 41, base VI CPEUM)", "Equidad",
  "Nulidad no decretada",
  "Confirma al tribunal local (TEEA-REN-019/2022): no quedo demostrado que la candidatura ganadora rebasara el tope de gastos, de modo que la pretension de nulidad carece de sustento probatorio.",
  "A – identificada con fuente",
  "https://te.gob.mx/sentenciasHTML/convertir/expediente/SUP-JRC-0079-2022"),
 (36, "SUP-JRC-82/2022", "Sala Superior", 2022,
  "Gubernatura", "Hidalgo",
  "Principios constitucionales (arts. 41 y 134 CPEUM)", "Imparcialidad, neutralidad y equidad",
  "Validez confirmada (nulidad negada)",
  "Analiza actos indebidos de gobierno como posible causa de invalidez y concluye que el material probatorio no acredita gravedad, generalidad ni determinancia.",
  "A – identificada con fuente",
  "https://www.te.gob.mx/sentenciasHTML/convertir/expediente/SUP-JRC-82-2022"),
 (37, "SUP-JRC-108/2023", "Sala Superior", 2023,
  "Gubernatura", "Coahuila",
  "Principios constitucionales", "Certeza y legalidad en cómputos",
  "Validez confirmada (nulidad negada)",
  "Reitera el estándar: las pruebas deben acreditar más allá de cualquier duda irregularidades graves, generalizadas y con impacto real y tangible en el resultado.",
  "A – identificada con fuente",
  "https://www.te.gob.mx/media/SentenciasN/pdf/Superior/SUP-JRC-0108-2023.pdf"),
 (38, "SUP-REC-2522/2024 (revisa sentencia de Sala Regional Toluca)", "Sala Superior", 2024,
  "Ayuntamiento (Irimbo)", "Michoacán",
  "Principios constitucionales; violencia política en razón de género",
  "Certeza; derecho a ser votada libre de violencia",
  "Nulidad confirmada",
  "Confirma la invalidez decretada en la cadena local/regional al tener por acreditada la VPG contra una candidata; revisa exhaustividad y congruencia en la valoración de pruebas.",
  "A – identificada con fuente",
  "https://www.te.gob.mx/sentenciasHTML/convertir/expediente/SUP-REC-2522-2024"),
 (39, "SUP-JIN-201/2024 / SUP-JIN-214/2024 / SUP-JIN-155/2024 (bloque presidencial 2024)",
  "Sala Superior", 2024,
  "Presidencia de la República (impugnaciones distritales)", "Federal",
  "Principios constitucionales (arts. 41 y 134 CPEUM)",
  "Equidad e imparcialidad",
  "Agravios infundados; validez de la elección",
  "Los actores alegan irregularidades graves en preparación y campañas que afectarían la equidad; la Sala examina la suficiencia del material probatorio para sostener la pretensión de nulidad.",
  "A – identificada con fuente",
  "https://www.te.gob.mx/media/SentenciasN/pdf/Superior/SUP-JIN-0201-2024.pdf"),
 (40, "SUP-JIN-194/2025 y acumulados", "Sala Superior", 2025,
  "Ministras y ministros de la SCJN (elección judicial)", "Federal",
  "Principios constitucionales", "Libertad del sufragio; equidad; autenticidad",
  "Nulidad no decretada",
  "Cierre del universo: la mayoría concluye que el material probatorio (3,187 'acordeones', capturas, videos y notas) no acredita plenamente su existencia, distribución ni influencia determinante. Voto disidente de Otálora Malassis.",
  "A – identificada con fuente",
  "https://justiciaabierta.net/expediente/sup-jin-194-2025-y-acumulados/"),
]

SUPLENTES = [
 ("SX-JRC-407/2021", "Sala Regional Xalapa", 2021, "Exige precisión probatoria al identificar puntualmente las casillas impugnadas; localizada en el corpus de nulidad 2021."),
 ("Elección de magistraturas del Tribunal de Disciplina Judicial, 2025 (expediente por confirmar)",
  "Sala Superior", 2025, "Valida la elección pese a los 'acordeones'; el debate central es probatorio (87 acordeones físicos, 225 en fotografía o captura, 3 videos de TikTok, 17 publicaciones de Facebook y 16 de X)."),
 ("SUP-JIN-253/2025", "Sala Superior", 2025, "Pretensión de nulidad de la elección de ministras y ministros; se desecha (sin valoración de fondo del material probatorio)."),
 ("SUP-JIN-248/2025 y acumulado", "Sala Superior", 2025, "Impugna el acuerdo INE/CG564/2025 de declaración de validez; desechamiento."),
 ("SUP-JIN-307/2025 y acumulados", "Sala Superior", 2025, "Desechamiento por falta de interés jurídico o legítimo."),
 ("SUP-JRC-101/2022", "Sala Superior", 2022, "Da origen, junto con SUP-JRC-166/2021 y acumulados, al Protocolo del INE para prevenir factores de riesgo en procesos electorales."),
 ("SUP-REC-109/2013", "Sala Superior", 2013, "Recurso de reconsideración localizado en la búsqueda temática; verificar pretensión de nulidad."),
 ("SUP-JRC-131/2010 y SUP-JRC-412/2010", "Sala Superior", 2010, "Expedientes del periodo posterior a la supresión de la causal abstracta."),
 ("SUP-JRC-79/2009", "Sala Superior", 2009, "Corpus de nulidad 2009; verificar materia."),
 ("SG-JRC-7/2011", "Sala Regional Guadalajara", 2011, "Localizada en búsqueda de nulidad por principios en sala regional."),
 ("SUP-REC-167/2016 y SUP-REC-503/2015", "Sala Superior", "2015-2016", "Expedientes citados en el corpus; verificar si contienen pretensión de nulidad de elección."),
]

HDRS = ["Nº", "Expediente (y acumulados)", "Órgano jurisdiccional", "Año de resolución",
        "Elección impugnada", "Entidad / ámbito", "Régimen normativo aplicable",
        "Principio(s) constitucional(es) invocado(s)", "Sentido del fallo",
        "Pronunciamiento sobre valoración del material probatorio",
        "Grado de verificación", "Fuente / liga para consulta"]

AZUL = "1F3864"
GRIS = "F2F2F2"
FUENTE = "Arial"

thin = Side(style="thin", color="BFBFBF")
BORDE = Border(left=thin, right=thin, top=thin, bottom=thin)

wb = Workbook()

# ------------------------------------------------------------------ Hoja 1
ws = wb.active
ws.title = "Universo (40)"
ws["A1"] = ("Universo de 40 sentencias del TEPJF que resuelven medios de impugnación con "
            "pretensión de nulidad de elección por violación a principios constitucionales (1997-2025)")
ws["A1"].font = Font(name=FUENTE, size=13, bold=True, color=AZUL)
ws.merge_cells("A1:L1")
ws["A2"] = ("Criterio de inclusión: la nulidad fue solicitada y el fallo se pronunció sobre la valoración "
            "del material probatorio. Verificar cada ficha en el portal de sentencias del TEPJF antes de citarla.")
ws["A2"].font = Font(name=FUENTE, size=9, italic=True, color="595959")
ws.merge_cells("A2:L2")
ws.row_dimensions[1].height = 34
ws.row_dimensions[2].height = 26

for c, h in enumerate(HDRS, start=1):
    cell = ws.cell(row=4, column=c, value=h)
    cell.font = Font(name=FUENTE, size=10, bold=True, color="FFFFFF")
    cell.fill = PatternFill("solid", fgColor=AZUL)
    cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    cell.border = BORDE
ws.row_dimensions[4].height = 42

for i, fila in enumerate(FILAS):
    r = 5 + i
    for c, val in enumerate(fila, start=1):
        cell = ws.cell(row=r, column=c, value=val)
        cell.font = Font(name=FUENTE, size=9)
        cell.alignment = Alignment(vertical="top", wrap_text=True,
                                   horizontal="center" if c in (1, 4) else "left")
        cell.border = BORDE
        if i % 2 == 1:
            cell.fill = PatternFill("solid", fgColor=GRIS)
    ws.row_dimensions[r].height = 78

anchos = {"A": 5, "B": 34, "C": 20, "D": 9, "E": 24, "F": 17, "G": 27,
          "H": 26, "I": 22, "J": 52, "K": 24, "L": 40}
for col, w in anchos.items():
    ws.column_dimensions[col].width = w
ws.freeze_panes = "A5"
ws.auto_filter.ref = f"A4:L{4 + len(FILAS)}"

# ------------------------------------------------------------------ Hoja 2
r2 = wb.create_sheet("Resumen")
r2["A1"] = "Composición del universo"
r2["A1"].font = Font(name=FUENTE, size=12, bold=True, color=AZUL)
first, last = 5, 4 + len(FILAS)

bloques = [
    ("Por órgano jurisdiccional", "C", [
        "Sala Superior", "Sala Regional Xalapa", "Sala Regional Guadalajara",
        "Sala Regional Monterrey", "Sala Regional Ciudad de México"]),
    ("Por grado de verificación", "K", [
        "A – identificada con fuente", "A – identificada con fuente (municipio por confirmar)",
        "A – identificada con fuente (entidad por confirmar)",
        "B – expediente localizado; materia por confirmar",
        "B – caso identificado; expediente por confirmar"]),
]
row = 3
for titulo, col, valores in bloques:
    r2.cell(row=row, column=1, value=titulo).font = Font(name=FUENTE, size=10, bold=True)
    row += 1
    for v in valores:
        r2.cell(row=row, column=1, value=v).font = Font(name=FUENTE, size=10)
        c = r2.cell(row=row, column=2,
                    value=f"=COUNTIF('Universo (40)'!${col}${first}:${col}${last},A{row})")
        c.font = Font(name=FUENTE, size=10)
        row += 1
    r2.cell(row=row, column=1, value="Total").font = Font(name=FUENTE, size=10, bold=True)
    t = r2.cell(row=row, column=2, value=f"=SUM(B{row-len(valores)}:B{row-1})")
    t.font = Font(name=FUENTE, size=10, bold=True)
    row += 2

r2.cell(row=row, column=1, value="Sentencias que decretan o confirman la nulidad").font = Font(name=FUENTE, size=10, bold=True)
r2.cell(row=row, column=2, value=f"=COUNTIF('Universo (40)'!$I${first}:$I${last},\"*ulidad decretada*\")+COUNTIF('Universo (40)'!$I${first}:$I${last},\"*ulidad confirmada*\")").font = Font(name=FUENTE, size=10)
row += 1
r2.cell(row=row, column=1, value="Sentencias que niegan la nulidad o confirman la validez").font = Font(name=FUENTE, size=10, bold=True)
r2.cell(row=row, column=2, value=f"=COUNTIF('Universo (40)'!$I${first}:$I${last},\"*no decretada*\")+COUNTIF('Universo (40)'!$I${first}:$I${last},\"*Validez confirmada*\")+COUNTIF('Universo (40)'!$I${first}:$I${last},\"*infundados*\")+COUNTIF('Universo (40)'!$I${first}:$I${last},\"*desestimada*\")").font = Font(name=FUENTE, size=10)
row += 1
r2.cell(row=row, column=1, value="Fichas con sentido pendiente de confirmar").font = Font(name=FUENTE, size=10, bold=True)
r2.cell(row=row, column=2, value=f"=COUNTIF('Universo (40)'!$I${first}:$I${last},\"Por confirmar\")").font = Font(name=FUENTE, size=10)
r2.column_dimensions["A"].width = 58
r2.column_dimensions["B"].width = 12

# ------------------------------------------------------------------ Hoja 3
r3 = wb.create_sheet("Suplentes")
r3["A1"] = "Expedientes de reserva (sustituyen a cualquier ficha que no sobreviva a la verificación)"
r3["A1"].font = Font(name=FUENTE, size=12, bold=True, color=AZUL)
for c, h in enumerate(["Expediente / caso", "Órgano", "Año", "Nota"], start=1):
    cell = r3.cell(row=3, column=c, value=h)
    cell.font = Font(name=FUENTE, size=10, bold=True, color="FFFFFF")
    cell.fill = PatternFill("solid", fgColor=AZUL)
    cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
for i, fila in enumerate(SUPLENTES):
    for c, val in enumerate(fila, start=1):
        cell = r3.cell(row=4 + i, column=c, value=val)
        cell.font = Font(name=FUENTE, size=9)
        cell.alignment = Alignment(vertical="top", wrap_text=True)
    r3.row_dimensions[4 + i].height = 46
for col, w in {"A": 42, "B": 24, "C": 10, "D": 78}.items():
    r3.column_dimensions[col].width = w

# ------------------------------------------------------------------ Hoja 4
r4 = wb.create_sheet("Nota metodológica")
NOTA = [
 ("Objeto", "Universo de 40 sentencias de la Sala Superior y de las Salas Regionales del TEPJF que resuelven medios de impugnación con pretensión de nulidad de elección por violación a principios constitucionales, 1997-2025."),
 ("Criterio de inclusión", "Se incluye toda resolución en que (i) la nulidad de la elección fue solicitada como pretensión y (ii) el fallo se pronunció sobre la valoración del material probatorio (existencia de los hechos, calidad e idoneidad de las pruebas, carga y estándar, gravedad, generalidad y determinancia)."),
 ("Criterio de exclusión", "Se excluyen desechamientos y sobreseimientos sin estudio de fondo probatorio (p. ej., SUP-JIN-248/2025, SUP-JIN-253/2025 y SUP-JIN-307/2025), así como las sentencias que solo resuelven nulidad de votación recibida en casilla, salvo cuando sirven de contraste metodológico expreso."),
 ("Periodo y cortes", "1997-2025, con tres subperiodos: (a) 1997-1999, antecedentes previos a la construcción de la causal; (b) 2000-2007, vigencia jurisprudencial de la causal abstracta desde SUP-JRC-487/2000; (c) 2007-2014 y 2014-2025, nulidad por violación a principios constitucionales y causales constitucionales expresas del artículo 41, base VI, de la CPEUM."),
 ("Advertencia sobre 1997-1999", "En ese tramo el universo es prácticamente vacío: la pretensión de nulidad de elección por violación a principios constitucionales se consolida hasta 2000. Los antecedentes del periodo son de orden jurisprudencial (tesis XLI/97 y jurisprudencia sobre conservación de los actos públicos válidamente celebrados), no sentencias que resuelvan esa pretensión."),
 ("Fuentes", "Búsqueda documental en el portal de sentencias del TEPJF y en literatura especializada del propio Tribunal (Comentarios a las sentencias, 50 lecciones de justicia electoral, blog de la ponencia De la Mata), más notas de prensa para identificar casos por municipio."),
 ("Limitación de esta versión", "El entorno en que se elaboró esta matriz no tuvo acceso directo al portal del TEPJF (bloqueo de red). Las fichas marcadas con grado B requieren abrir el expediente y confirmar materia, sentido y apartado probatorio antes de integrarlas a la tesis."),
 ("Uso sugerido", "Cada ficha debe complementarse con: ponencia, votación (unanimidad o mayoría), votos particulares o concurrentes, tipo de prueba decisiva (documental pública, técnica, indiciaria, dictamen de fiscalización, prueba pericial) y la fórmula de determinancia empleada (cuantitativa, cualitativa o mixta)."),
]
r4["A1"] = "Nota metodológica"
r4["A1"].font = Font(name=FUENTE, size=12, bold=True, color=AZUL)
for i, (k, v) in enumerate(NOTA):
    a = r4.cell(row=3 + i * 2, column=1, value=k)
    a.font = Font(name=FUENTE, size=10, bold=True)
    a.alignment = Alignment(vertical="top")
    b = r4.cell(row=3 + i * 2, column=2, value=v)
    b.font = Font(name=FUENTE, size=10)
    b.alignment = Alignment(vertical="top", wrap_text=True)
    r4.row_dimensions[3 + i * 2].height = 62
r4.column_dimensions["A"].width = 26
r4.column_dimensions["B"].width = 96

out = "/home/user/111/universo-sentencias-nulidad/Universo_40_sentencias_nulidad_TEPJF_1997-2025.xlsx"
wb.save(out)
print("guardado:", out, "| filas:", len(FILAS))
