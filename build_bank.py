"""Собирает банк тем (Excel) из выдачи + ручные кластеры тем."""
import pandas as pd
from openpyxl.styles import Alignment, Font
from openpyxl.utils import get_column_letter

import glob

import config as C

KEEP = list(C.NICHES)  # в банк попадают только активные ниши из config.py
SRC = sorted(glob.glob('output/yt_research_*.xlsx'))[-1]  # последний прогон
STAMP = SRC.split('_')[-1][:-5]
OUT = f'output/bank_tem_{STAMP}.xlsx'

s = pd.read_excel(SRC, sheet_name='Выдача')
s = s[s.niche.isin(KEEP)]
s = s.sort_values('views', ascending=False).drop_duplicates(['niche', 'lang', 'video_id'])
a = s['lang_audio'].fillna('').str[:2]
s = s[(a == s['lang']) | (a == '')]
hits = s[(s.views >= 50000) & (s.views_per_sub.fillna(0) >= 5) & (s.channel_subs.fillna(1e9) < 1_500_000)]
hits = hits.sort_values(['niche', 'lang', 'views_per_sub'], ascending=[True, True, False])
hits = hits[['niche', 'lang', 'title', 'views', 'views_per_sub', 'channel', 'channel_subs',
             'duration_s', 'age_days', 'published', 'url', 'thumbnail', 'query']].copy()
hits['duration_s'] = hits['duration_s'] // 60
hits = hits.rename(columns={'views_per_sub': 'просмотры/подписчики', 'duration_s': 'длительность_мин'})

FAM = [
    ("Невестка/свекровь против пожилого родителя", "ES ★★★, EN ★★, DE ★★",
     "Su nuera la corrió en Nochebuena… sin saber que era la dueña de la fábrica (1M, 8k подп.)\nMi nuera me echó del coche de boda; retiré los 88 coches que yo pagué",
     "Рассказ от лица бабушки/дедушки; невестка унижает → выясняется, что дом/ранчо/бизнес на имени пожилого",
     "Сменить рассказчика: невестка сама рассказывает, как ошиблась; «я подслушала разговор невестки с её матерью»"),
    ("Наследство и жадные родственники", "EN ★★★, ES ★★★, DE ★★★",
     "Family Laughed at Her $1 Inheritance—Next Morning, a Second Lawyer… (3M, 32k)\nSus Hijos Pelearon su Herencia Frente a Ella… Sin Saber que Ya Era del Nieto (1M, 5k)\nSie teilten Opas Erbe auf und überließen mir den blinden Hund. Im Halsband steckte ein Zettel (334k)",
     "Смешное/«пустое» наследство (1$, старый дом, собака, ранчо) оказывается главным; второй адвокат / второе завещание",
     "Предмет-загадка в наследстве (ключ, кассета, рецепт); наследство достаётся сиделке/соседу; «завещание прочитали на поминках вслух»"),
    ("Неблагодарные взрослые дети", "EN ★★★, DE ★★, ES ★★",
     "My Son Called Police to Remove Me From “His” House — The Officer Knew My Name From the Title\nMy Son Texted: “Dad Can’t Join the Cruise — My Wife Wants Only Family” (2.6M, 13k)\nMein Sohn forderte: „Gib mir die Hälfte deiner Rente!“",
     "Родителя выгоняют/исключают → он тихо продаёт дом / отменяет оплату / раскрывает документы",
     "Взгляд внука, который встаёт на сторону деда; «я подслушала, что сын называет меня обузой, и записала это»"),
    ("Унижение на семейном событии → разворот", "EN ★★★, DE ★★★, ES ★★",
     "Familie blamiert sie auf der Hochzeit – dann sagt ein Witwer: „Tun Sie so, als gehörten Sie zu mir“\nHer Family Humiliated Her at the Funeral—Now the True Heiress…\nMi hijastra dijo: “No vengas a mi boda”… cancelé la celebración que yo había pagado",
     "Свадьба / похороны / Рождество / юбилей / встреча выпускников: публичное унижение и публичная расплата",
     "Сезонно: Рождество, Новый год, День благодарения. Сейчас ноябрь, самое время для рождественских сюжетов"),
    ("Скрытое богатство / недооценённый человек", "EN ★★★, DE ★★★, ES ★★★",
     "Humillaron al VAGABUNDO del rancho… sin saber que ERA el nuevo DUEÑO (5.8M, 16k)\nBeim Klassentreffen wollten sie sie demütigen – Doch dann erfuhren sie, wem das Luxushotel gehörte!\nHe cheated on his wife not knowing everything he owned belonged to her",
     "Формула «…sin saber que / ohne zu ahnen / not knowing», герой оказывается владельцем",
     "Тайный владелец: уборщица, водитель, бабушка в автобусе; «я 30 лет скрывала от мужа свою зарплату»"),
    ("Миллионер + бедная героиня / ребёнок", "DE ★★★, EN ★★",
     "„Iss du, mein Schatz“ – sie verzichtete aufs Essen, ohne zu ahnen, dass der CEO sie beobachtete (147k при ~0 подп.)\nKellnerin hilft jeden Morgen altem Mann – doch dann betreten seine Anwälte mit 4 Bodyguards das Café\nThe Millionaire’s Grandma Chose the Delivery Girl (7.4M, 40k)",
     "Акт доброты к незнакомцу → он оказывается миллионером/CEO",
     "В DE это самый массовый шаблон, но он уже перегрет. Лучше перевернуть: миллионер проверяет семью, притворяясь бедным"),
    ("Измена (с табу-поворотом)", "ES ★★★, EN ★★",
     "Lo Que Pasó con Mi Yerno Mientras Mi Hija No Estaba (913k, 5k)\nMi Esposo Me Escribió Desde Noruega… y el Marido De Su Amante Nos Expuso\nHusband Cheated Because I Was Disabled. I Divorced Him — And Crushed His Company",
     "Измена + неожиданный участник (зять, подруга, сестра); месть через деньги/бизнес",
     "«Узнала об измене из посылки / почтальона / умных часов», сюжет вокруг технологий"),
    ("Тайна, раскрытая после смерти", "DE ★★, ES ★★, EN ★★",
     "WAHRE GESCHICHTE: 40 Jahre lang log sie mich an. Erst nach ihrem Tod verstand ich warum (372k, 5k)\nVOLVÍ DEL FUNERAL CON UNA HERENCIA SECRETA… Y OÍ EL PLAN DE MI FAMILIA",
     "Письмо / дневник / второй адрес находят после похорон",
     "«Второй муж/жена на похоронах», «ребёнок, о котором никто не знал», «ключ от банковской ячейки»"),
    ("НОВОЕ: Любимчик и козёл отпущения среди детей", "DE ★★★, EN ★★",
     "Mein Vater sagte: „Das Baby deiner Schwester ist das erste Enkelkind!“ (38x к медиане канала)\nMeine Eltern feierten die Verlobung meiner Schwester an meinem Geburtstag–dann fanden sie meinen Brief (39x)\nMy Parents Said You're Not Invited At My Sister's Wedding — 3 Days Later They Begged Me To Pay $38,000 (279k)",
     "Рассказчик — молодой взрослый, родители предпочитают брата или сестру → публичный разворот; 10–15 мин (DE), 50–60 мин (EN)",
     "Привязать к праздникам (Рождество, день рождения, юбилей); «родители продали мой подарок сестре»"),
    ("НОВОЕ: «Перестал(а) платить за семью»", "ES ★★★, DE ★★, EN ★★",
     "Tiraron mis cosas en bolsas negras… así que dejé de pagar su casa (303x)\nEl Año Que Dejé De Pagar La Navidad (94x, 307k)\nNachdem ich alle Rechnungen bezahlt hatte, warf mich meine Schwiegermutter hinaus (43x)",
     "Герой тайно содержал семью → его выгоняют/унижают → он перестаёт платить, и всё рушится",
     "Сезонный вариант: «в этом году я не оплачу Рождество». Сейчас самое время"),
    ("НОВОЕ: Тайное сообщение / шёпот-предупреждение", "EN ★★★, DE ★★",
     "At my sister's baby shower, my husband texted from across the room: Don't eat anything she hands you (35x)\nNach dem Unfall meines Mannes flüsterte ein alter Patient: „Lauf!“ (68k)\nAt my baby shower, my 11 year old niece texted me from across the room",
     "Короткая фраза-предупреждение в названии, интрига с первой секунды",
     "Варианты: записка в кармане, сообщение от незнакомого номера, ребёнок шепчет на ухо"),
    ("НОВОЕ: Бросил(а) → она стала успешной", "ES ★★★, EN ★★",
     "Abandonó a su esposa en silla de ruedas y ella se ganó la lotería (13.7M)\nAbandonó a su esposa en el campo pero ella regresó para ser exitosa (6M)\nEngañó a su esposa sin imaginar que ella se hará millonaria (11.8M)",
     "Предательство → взлёт героини → встреча через годы",
     "Рассказ от лица того, кто бросил («я ушёл от больной жены — через 5 лет…»)\n"
     "Обновление 2026-11-23: Abandonó a su esposo en silla de ruedas y terminó llevándose una sorpresa (13.7M, Historias reales); ESP/EN: сильнее всего зеркальный вариант — бросила ЖЕНА"),
    ("НОВОЕ 2026-11-23: Суд / зал заседаний + скрытая личность героини", "DE ★★★, EN ★★",
     "„Sie ist eine Betrügerin!“ — Sekunden später verstummte der ganze Gerichtssaal (73k, 32x)\nMein Vater nannte mich vor Gericht „nur eine Kellnerin“ — bis ich meine wahre Identität enthüllte (61k, 26x)\nMein Vater Wollte Mich Rauswerfen – Vor Gericht Kam Die Schockierende Wahrheit Ans Licht (21k, 9x)",
     "Родня тащит героиню в суд за наследство/дом → она молчит → адвокат передаёт судье письмо/документ, зал встаёт. Кульминация в одной фразе судьи",
     "Ход для канала A: вдова 65+ в суде против сына/невестки, «судья узнал моё имя»; документ — завещание мужа или дарственная, подписанная 20 лет назад"),
    ("НОВОЕ 2026-11-23: «Тайный статус» — военная / генерал / позывной", "DE ★★★ (SchwarzeRache), EN ★★",
     "Mein Vater verspottete mich beim BBQ – Dann landete ein Militärflugzeug auf seinem Rasen\nMeine Schwester demütigte mich vor allen – Dann erkannte mich ein 4-Sterne-General\n„Blamier uns nicht!“ sagte meine Mutter – Sekunden später erkannte ein Navy SEAL mich als „Valkyrie“",
     "Американский шаблон «семья считает неудачницей → её узнаёт генерал/SEAL по позывному», массово переведён на немецкий. Превью — женщина в форме US Army",
     "Канал перегрет одним шаблоном (десятки роликов 8–30x). Адаптация без военщины: «меня узнал главврач / директор банка / бывший судья», для пожилой героини — «её узнал министр, которого она учила в школе»"),
    ("НОВОЕ 2026-11-23: Родители отдали ВСЁ любимчику — фирму, дом, подарок", "DE ★★★, ES ★★★, EN ★★★",
     "Nach meinem Abschluss gaben meine Eltern unsere Firma meiner Schwester (26k, 18x)\nMis Padres Intentaron Sacarnos de Nuestra Propia Casa a Mi Recién Nacido y a Mí (17k, 38x)\nMy Mom Gave My Cruise Cabin To My Brother's Girlfriend — So I Canceled Everything (74k, 55x)\nMeine Mutter schenkte meiner schwangeren Schwester meine Hochzeitsreise",
     "Конкретная вещь, оплаченная героем, передаётся любимчику → «тогда я отменил всё / перестал работать бесплатно»",
     "Усиливает кластеры «Любимчик» и «Перестал платить». Для канала A: мать-вдова отдаёт дом младшему сыну — а старшая дочь тихо выкупила ипотеку"),
    ("НОВОЕ 2026-11-23: Документ на семейном ужине (развод / лишение наследства)", "ES ★★★, DE ★★",
     "Mi familia me entregó papeles de desheredación durante la cena —y entonces, con calma, coloqué sobre la mesa… (15k, 35x)\nLa Familia de Mi Esposo Me Entregó los Papeles del Divorcio Apenas Llegué a Casa… Entonces Sonó el Timbre (16k, 36x)\nAuf der Hochzeit meiner Schwester übergab mir mein Vater einen Familienablehnungsbrief",
     "Публичное вручение бумаги → героиня спокойно кладёт на стол СВОЙ конверт. Ключ — «con calma / ich lächelte»",
     "«Свой конверт» = дарственная, выписка, ДНК-тест, завещание покойного мужа. Хорошо ложится на голос спокойной вдовы"),
    ("НОВОЕ 2026-11-23: Звонок из банка / тайные деньги", "EN ★★★, DE ★★",
     "I Deposited $77 Million Into The Bank And Told No One — 3 Days Later The Bank Called (15k, 241x)\nDie Bank rief an: „Ihr Vater ist hier… mit einer Frau, die genauso aussieht wie Ihre Mutter“ (17k)",
     "Звонок менеджера банка = крючок первой секунды; кто-то из семьи пытается снять деньги / подделать подпись",
     "«Банк позвонил: ваш сын пытается снять пенсию по доверенности»; «менеджер сказал 3 слова» в названии"),
    ("НОВОЕ 2026-11-23: Скрытое богатство партнёра (вышла за «бедного»)", "EN ★★★",
     "I Married a Poor Mechanic—Then His Daughter Asked, “Can We Take Her to Our Real House?” (224k, 3 535x к медиане канала — главный выброс недели)",
     "Перевёрнутое «скрытое богатство»: обман раскрывает ребёнок одной фразой",
     "Пожилая версия: «на 70-летие внук спросил: бабушка, а почему мы не живём в нашем настоящем доме?»; второй брак вдовы со скромным вдовцом"),
    ("НОВОЕ 2026-11-23: Проверка лояльности — «притворился бедным / слепым»", "ES ★★★ (Solo Historias, игровое видео)",
     "Jefa millonaria finge ser ciega para poner a prueba la confianza de sus empleados (585k, 51x)\nFinge ser pobre para poner a prueba a su amiga y esto pasó… (63k)\nJoven pone a prueba a sus empleadas y una de ellas hizo algo inesperado",
     "Миллионер(ша) переодевается и проверяет сотрудников/подругу/невестку; снято с актёрами, 40–48 мин",
     "Для канала A: «я притворилась, что потеряла все деньги, чтобы проверить детей» — давно ожидаемый угол из прошлого прогона, теперь подтверждён данными"),
    ("НОВОЕ 2026-11-23: Сиделка/медбрат + супруг крадут состояние больного", "ES ★★★",
     "Su esposa y su enfermero planeaban quedarse con su fortuna… pero él tenía una sorpresa (3.6M, 317x)\nAbandonó a su esposa CIEGA y en silla de ruedas al borde de un barranco… y ese fue su peor error (5.2M)",
     "Беспомощный (коляска, слепота, больница) оказывается в курсе заговора и готовит ловушку",
     "Героиня-вдова притворяется более слабой, чем есть, чтобы поймать сиделку и сына"),
    ("НОВОЕ 2026-11-23: Сезон — Silvester / Рождество / выбор ребёнка", "DE ★★, EN ★★",
     "DU RUINIERST SILVESTER! – Papa verbot mir die Party. Um 00:01 Uhr rief meine Stiefschwester zitternd an (18k, 12x)\nMeine Tochter wählte ihre Stiefmutter zu Weihnachten – dann sah sie mich in den Nachrichten! (14k, 10x)\nEl Año Que Dejé De Pagar La Navidad (из прошлого прогона, 94x)",
     "Праздник + точное время («um 00:01 Uhr») + звонок/новость",
     "Выпускать рождественские и новогодние истории до 20 декабря; «внуки выбрали другую бабушку на Рождество»"),
    ("НОВОЕ 2026-11-23 (формат, не тема): мини-драмы-фильмы и сборники для сна", "EN ★★★",
     "Sent to Care for a Tycoon in a Wheelchair—He Ended Up Spoiling Me Rotten (3.6M, 151x, HappyShortTvNO1, ~2.8 ч)\n3 HOURS Of Interesting AITA Stories To Fall Asleep To (275k, iReddit for Sleeping)",
     "Дублированные азиатские мини-драмы (перерождение, CEO, восемь братьев) 2–3 ч; Reddit-компиляции «чтобы уснуть» 3–4 ч",
     "Для канала A не копировать, но взять: 1) сборник «3 часа историй вдовы для сна» из уже готовых роликов; 2) просьбы «part 2» — делать серии\n"
     "Обновление 2026-11-30: мафия-романы (Drama Lovehouse): «[FULL] No Woman Could Touch the Godfather… Until His Plus-Size Nanny» 2.9M, 64x — постер с золотым названием; к нише вдовы не подходит"),
    ("НОВОЕ 2026-11-30: «Я плательщик — отменяю бронь» (поездка, отель, зал)", "ES ★★★, EN ★★",
     "Pagué el viaje de Navidad de toda mi familia… se fueron sin mí, y les cancelé el hotel entero (120k, 134x)\n«Ya Vamos—22 Personas, Prepara las Habitaciones», Dijo Mi Nuera. Miré Mi Villa y Sonreí (30k, 34x)\nMi Familia Le Dio Mi Lugar en la Recepción a un Amigo de Mi Hermano—Diez Minutos Después, el Salón… (15k, 12x)",
     "Героиню исключают из праздника, за который платила она → звонок менеджера «necesitamos su autorización» → «cancelen su reservación»",
     "Идеально для вдовы 65+: невестка везёт 22 гостя на «бесплатную» виллу свекрови; дети уехали на Рождество без бабушки на её деньги"),
    ("НОВОЕ 2026-11-30: Бабушка-телевизионная драма (виуда + невестка)", "ES ★★★ (TIEMPO CON LA ABUELA)",
     "Su nuera la mandó a dormir con los costales — y la viuda encontró el caballo que él escondía (5.4M, 35x)\nHumillaron a la abuela en la boda de su nieto — sin saber que ella había pagado toda la fiesta (2.2M, 14.5x)\nLa Abuela Llegó con 2 Nietos y Nada Más - El Millonario Viudo Le Abrió Su Portón (2.6M, 17x)",
     "Прямой конкурент канала A: вдова-бабушка, сельский/мексиканский антураж, ИИ-кадр без текста, «— y la viuda…» через тире",
     "Брать формулу «[унижение] — y la abuela [скрытый козырь]»; держать хронометраж 40–60 мин; добавить в ES-превью кадр без текста"),
    ("НОВОЕ 2026-11-30: Скрытый навык — «я знаю 8 языков»", "ES ★★★ (ChiNo Drama), DE ★★",
     "¡Mi esposo me despidió por su amante! Cancelé su contrato millonario y ¡lo dejé en la ruina! (3.8M, 54x)\nCreyó que ignoraba su alemán con su amante, pero sé 8 idiomas y lo humillé en el acto (951k, 13x)\nI Greeted a Deaf Visitor in Sign Language. I Had No Idea The CEO Was Watching (176k, 6x)",
     "Злодей говорит на «секретном» языке при героине → она всё понимает и отвечает на нём же",
     "Вдова-эмигрантка понимает язык невестки; бабушка знает язык жестов / шифр покойного мужа"),
    ("НОВОЕ 2026-11-30: Деньги для мамы не доходили", "EN ★★★",
     "Millionaire Sent His Mom $3,000 a Month—Came Home Unannounced, Found Her Begging for Rice on Credit (4.1M, 9x)",
     "Сын приезжает без предупреждения и видит мать в нищете → виноваты брат/невестка/сиделка",
     "Рассказ от лица матери: «сын думал, что я живу на его деньги, но их забирала невестка»"),
    ("НОВОЕ 2026-11-30: Снимаю своё имя с кредитов / блокирую карты", "EN ★★★, DE ★★★",
     "My Family Texted «We Need Distance From You». Then I… (181k, 6x) — превью: «Removing my name from every loan tomorrow»\nDirekt nach der Scheidung sperrte ich drei Karten. Meine Ex-Schwiegermutter ahnte nichts (51k)\n„DU BIST NUR EINE ARME!“ Mein Bruder lud mich aus – also strich ich seinen Luxus! (34k, 26x)\nMy parents told me to stop freeloading in the house I pay the mortgage on (90k, 22x)",
     "Развитие «Перестал платить»: финансовая отсечка одной кнопкой (поручительство, карты, ипотека) + «100 пропущенных звонков»",
     "Вдова — поручитель по кредиту сына; «я заблокировала карту, которой невестка платила 6 лет»"),
    ("НОВОЕ 2026-11-30: Брошена за границей / в чужом месте", "DE ★★",
     "Ich Wachte Im Hotel In Japan Auf – Mein Mann War Weg und Mein Pass Auch! (21k, 21x)",
     "Муж и его семья бросают героиню в отеле без паспорта → у неё «Notfallcode» / связи",
     "Пожилая версия: дети оставили мать на круизе / в санатории и уехали; «но они не знали, кто капитан корабля»"),
    ("НОВОЕ 2026-11-30: Обойдённый внук на Рождество / Новый год", "DE ★★★",
     "„NICHT FÜR IHN!“ Oma schenkte allen Enkeln etwas – nur meinem Sohn nicht. Um 6 Uhr PANIK! (9.9k, 7x)\nMein Vater warf Opa und mich an Weihnachten raus – Doch dann enthüllte Opa sein Milliardenvermögen! (11k, 11x)",
     "Сезон в разгаре: несправедливость к ребёнку на празднике → «am 1. Januar um 6 Uhr» последствия",
     "Канал A: бабушка встаёт на сторону обойдённого внука против собственной дочери"),
]

PRED = [
    ("НОВОЕ: «Если ты родился в 1945–1965…»", "EN ★★★, ES ★★",
     "If You Were Born 1945–1965, Edgar Cayce Believed You Carry a Special Spiritual Task (201x, 554k)\nWere You Born Between 1945 and 1965? Edgar Cayce Revealed Your Final Spiritual Mission (100x)\nWhat the Final Digit of Your Birth Year Reveals About Your Soul’s Past Life",
     "Провидец + поколение зрителя. Аудитория ниши 55+, адресное обращение к ней",
     "Другие провидцы и поколения: «Ванга о рождённых в 60-х», «что Нострадамус сказал о поколении бумеров»"),
    ("НОВОЕ: Зодиак/асцендент как «судьба» (DE)", "DE ★★★",
     "Nostradamus prophezeite es: DIESE 5 Sternzeichen erleben 2027 ihr Schicksalsjahr (195x, 283k)\nDein Aszendent zeigt, wer du sein musstest — alle 12 im Vergleich (115x)\nDein Element sagt mehr über dich als dein Sternzeichen (79x)",
     "Мягкая эзотерика + личное обращение «твой знак / твой асцендент»",
     "Серия по 12 знакам на 2027 год, ролики на 20–25 минут"),
    ("НОВОЕ: Прогнозы ясновидящей на месяц или неделю", "ES ★★★, DE ★★",
     "¡NOVIEMBRE 2026 SERÁ IMPACTANTE! GUERRAS y DESASTRES (50x)\nTODOS EN ALERTA: Las Predicciones Mundiales Más Fuertes de Septiembre 2026 (60x)\nNovember 2026: Die Endphase wird nun eingeläutet (339k)",
     "Регулярная рубрика с датой в названии, к ней возвращаются каждый месяц",
     "Формат-конвейер: «Предсказания на декабрь 2026», «на январь 2027» и дальше каждый месяц"),
    ("Симпсоны предсказали 2027", "EN ★★★, ES ★★★, DE ★★",
     "7 Predicciones de Los Simpson para 2027 que dan MIEDO (1.2M при 1k подп.!)\nThe Simpsons Predicted 2027… And It's Already Happening (3.6M, 25k)\nLas Predicciones de Los Simpson Para 2027 Te Van a Volar la Cabeza (4.3M, 67k)",
     "Подборка «N предсказаний на год» + «уже сбывается»",
     "Привязка к месяцу («ноябрьский блэкаут»), к стране (Испания/Германия), к ЧМ-2026, к ИИ. Пик спроса с ноября по январь, тема ограничена по времени"),
    ("Нострадамус / Ванга / Кейси на 2027", "EN ★★★, ES ★★★, DE ★★",
     "Nostradamus predijo estos 7 desastres para 2026 (887k, 3k)\nNOSTRADAMUS Predijo el Colapso de 3 Naciones Antes de que Termine 2026 (492k, 2k)\nEdgar Cayce's Vision About AMERICA After 2027",
     "Провидец + конкретный год + катастрофа/страна, и обязательно «что уже сбылось»",
     "Перевести с 2026 на 2027: «что сбылось в 2026 и что ждёт в 2027». Это готовый ход на ближайшие 2–3 месяца"),
    ("Предсказания про конкретную страну", "DE ★★★, ES ★★★",
     "Irlmaiers letzte Vision: Vor seinem Tod sah er DAS über Deutschland! (81k, 1k)\nMühlhiasls LETZTE PROPHEZEIUNG! Was soll im Winter 2026 geschehen?!\nLa Profecía de Baba Vanga Sobre México… ¿Claudia Sheinbaum?",
     "Местные провидцы: DE — Irlmaier, Mühlhiasl, Madame Burela, Padre Pio; ES — Parravicini, Hildemaro",
     "В DE много маленьких каналов с хитами на Irlmaier/Mühlhiasl, ниша местная и не перегретая. Для Испании: «профеции об Испании» (в выборке почти нет, нужно проверить отдельно)"),
    ("Зодиак + деньги/удача в 2027", "EN ★★★, ES ★★",
     "Chinese Zodiac 2027: 6 LUCKIEST Signs of the Fire Goat Year (1M, 13k)\nBaba Vanga predijo: tres signos del zodíaco recibirán 10 millones en 2026\n6 Luckiest Chinese Animal Zodiac Signs, That Will Be RICHEST in 2027",
     "Провидец × знак зодиака × деньги; год Огненной Козы начинается в феврале 2027",
     "«Если вы родились в эти годы…» (ES: «Si naciste en ESTOS años, 2027 viene por tu dinero»)"),
    ("Буква «М» на ладони", "EN ★★, ES ★★",
     "If You Have an “M” on Your Palm, Nostradamus Says Watch Out in 2026! (184k при ~0 подп.)\n¿Tienes una M en Tu Palma? Esto Es Lo que Nostradamus Descubrió (521k, 6k)",
     "Личная проверка зрителя («посмотри на свою ладонь») + провидец",
     "Другие телесные/личные «признаки»: родинка, дата рождения, первая буква имени"),
    ("Библейские пророчества / конец времён", "EN ★★★, ES ★★, DE ★★",
     "Ezekiel 38 Names the Nations That Will Attack Israel — Look at the Map Today\nThree Days of Darkness: The Signs the Saints Said Would Come First (388k, 2k)\nDie Prophezeiung von Padre Pio über Deutschland",
     "Пророчество + сегодняшние новости / карта",
     "Самая большая и конкурентная часть ниши. Лучше заходить через связку с новостями"),
    ("ИИ + пророчества", "EN ★★, ES ★★",
     "Elon Musk’s Grok AI Was Asked “Where Is America in Bible Prophecy?” (370k, 4k)\nExpertos Preguntaron a la IA Grok Dónde Aparece México en las Profecías Bíblicas",
     "Спросили ИИ о пророчестве, ответ «пугающий»",
     "Свежий гибридный угол: «ИИ проанализировал все предсказания Ванги — вот что совпало»"),
    ("Срочное предупреждение на месяц", "DE ★★, ES ★★",
     "Madame Burela: „Haltet bis Dezember 2026 durch!“ (126k, 1k)\nLA ÚNICA VEZ QUE VANGA LLORÓ: LO QUE VIO PARA OCTUBRE Y NOVIEMBRE\n¡URGENTE! …una clarividente advierte sobre NOVIEMBRE",
     "Привязка к ближайшему месяцу создаёт срочность",
     "Серия «что предсказано на декабрь / январь / февраль»: каждый месяц новый ролик"),
    ("Политика и лидеры (Трамп и др.)", "EN ★★, ES ★★",
     "Baba Vanga’s 2026 Trump Prophecy (1.4M, 8k)\nEdgar Cayce predijo el punto de inflexión de Trump en 2026 (1M, 14k)",
     "Провидец + действующий политик",
     "Добавить местных политиков: Sheinbaum, Milei, Sánchez, Merz"),
]

FORMULAS = [
    ("«Прямая речь» – кто сказал + поворот", "„Dürfen wir in Ihrer Scheune schlafen?“, fragte die Witwe – Seine Antwort veränderte ihr Leben", "Семейные, все языки"),
    ("[Унижение]… sin saber que / ohne zu ahnen / not knowing [скрытая сила]", "Su suegra la corrió en Nochebuena… sin saber que era la dueña de la fábrica", "Семейные, все языки"),
    ("От 1-го лица: «Мой сын сказал X. Я сделал Y…»", "Mi hijo dijo: «Es hora de que te mudes». Vendí la casa mientras trabajaba…", "Семейные: EN/ES, аудитория 50+"),
    ("Конкретная сумма или предмет", "Family Laughed at Her $1 Inheritance / Mansión de $3 / 88 coches", "Семейные"),
    ("Многоточие-обрыв в конце", "…Aber als ich vom Tisch aufstand …", "Семейные"),
    ("[Провидец] + [год] + [число] + страх", "6 Profecías ESCALOFRIANTES de Nostradamus para 2026 (El Mundo NO Está Listo)", "Предсказания"),
    ("«…и это уже сбывается / already happening»", "The Simpsons Predicted 2027… And It's Already Happening", "Предсказания"),
    ("Личная проверка зрителя", "If You Have an “M” on Your Palm… / Si naciste en ESTOS años…", "Предсказания"),
    ("Страна/регион + провидец", "Irlmaiers letzte Vision: … über Deutschland!", "Предсказания, DE/ES"),
    ("КАПС на 1–3 ключевых словах", "NOSTRADAMUS Predijo el Colapso de 3 Naciones", "Оба"),
]

THUMBS = [
    ("Семейные DE/ES/EN (каналы мести)", "«Стена текста»: вся завязка 8–12 строками, белый + жёлтый/оранжевый на тёмном или красном фоне, справа эмоциональное лицо (ИИ). Внизу плашка-клиффхэнгер: «Was sie dann vorhatte, wusste niemand», «LLEGARON A MI PUERTA…», «MOM GASPED». Цифры выделены цветом: 6.600 $ PRO MONAT, $486,000",
     "У слабых роликов тех же каналов такой же стиль, значит это обязательный минимум ниши, а не преимущество. Решает сюжет. Выигрывает текст, где есть конкретная сумма и реплика злодея в кавычках"),
    ("Семейные ES (большие каналы «película»)", "Кинематографичная ИИ-сцена БЕЗ текста: слабый с виду герой (старик в кресле-качалке, бабушка с лотком) + угроза (вооружённые бандиты) + стрелка на скрытую деталь. 6–7 млн просмотров",
     "Вся история читается в одном кадре: контраст «беззащитный против угрозы» обещает разворот «sin imaginar quién era»"),
    ("Семейные EN (Reddit)", "Скриншот поста в стиле соцсети: аватар, галочка, одна фраза-крючок («Don't eat anything she hands you»), счётчики 99+",
     "Работает для формата «реальная история из Reddit» и для крючка «тайное сообщение»"),
    ("Семейные EN (мини-драмы)", "Постер фильма: золотой шрифт с засечками, героиня в центре, богатая семья вокруг, фэнтези-свет",
     "Работает только для формата «мини-драма / фильм». Такой же постер без конкретного крючка («Forgotten Princess») не сработал"),
    ("Слабые семейные превью", "Стоп-кадр из фильма с логотипом «Lifetime», нейтральные лица без конфликта, сцена без текста и без угрозы",
     "Нет конфликта и нет вопроса, который хочется закрыть"),
    ("Семейные DE/ES 2026-11-23 (новые хиты)", "Та же «стена текста», но реплика злодея в кавычках — ПЕРВОЙ строкой крупно, внизу плашка-обрыв («Und der Richter verstummte.», «SONÓ EL TIMBRE.», «Ich hatte bereits…»). В DE много героинь в военной форме US; в ES — спокойная улыбающаяся героиня в деловом костюме вместо испуганной",
     "Спокойная улыбка героини + оскорбление в кавычках = обещание холодной мести. Для канала A: вдова улыбается, а не плачет"),
    ("Семейные EN 2026-11-23 (новые хиты)", "Скриншот-«карточка» Scalling Tales (аватар, галочка, 6 строк диалога) и «стена текста» с возрастом героини в первой строке («AT 38, I MARRIED…»). Мини-драмы — кадр из фильма без текста (CEO в инвалидном кресле, невеста у зеркала)",
     "Возраст и конкретная сумма в первой строке ($77 MILLION) работают как фильтр аудитории"),
    ("Семейные 2026-11-30 (новые хиты)", "ES-бабушки: ИИ-кадр без текста (бабушка на мешках, злая невестка в розовом, внуки у ворот под дождём). ES/DE-месть: «стена текста» + улыбающаяся героиня + нижняя плашка с итоговой фразой («SONREÍ. \"CANCELEN SU RESERVACIÓN\".», «STORNIERT. STORNIERT. STORNIERT.»). EN: плашка «THEN COPS CAME.» / «100 MISSED CALLS»",
     "Нижняя плашка = результат мести в 2–4 словах; работает лучше, чем обрыв «…». Для канала A в ES можно тестировать кадр без текста"),
    ("Предсказания (все языки)", "Крупное лицо провидца (Нострадамус, Ванга, Кейси) с драматичным светом + апокалиптический фон (огонь, горящий город, метеор) + 2–4 огромных слова с ГОДОМ или МЕСЯЦЕМ: «WHY 2027?», «END OF NOVEMBER WILL BE DEVASTATING», «2026 ES EL AÑO»",
     "У слабых роликов того же стиля нет даты или срочности («HIDE YOUR PALM», «HE SAW THIS 500 YEARS AGO», «THE COMING STORM»). Год или месяц на превью — главный рычаг"),
    ("Предсказания: личное обращение", "Огромные цифры поколения «1945 & 1965», «5 STERNZEICHEN 2027» с иконками знаков, вопрос «WER BIST DU WIRKLICH?»",
     "Зритель ищет себя на картинке"),
    ("Предсказания: шок-образ", "Трамп в гробу рядом с Нострадамусом (ES, 7.3M и 834k), Симпсоны в мультяшном кадре с узнаваемыми политиками",
     "Сильный шок, но есть риск: зрители жалуются на кликбейт, а YouTube может ограничить показ"),
    ("Предсказания DE: эзотерика-интервью", "Две говорящие головы + короткий вопрос («LOCKDOWN 2027?»)",
     "Работает для немецких каналов-интервью с медиумами"),
]

COMMENTS = [
    ("Семейные", "Аудитория 55–75 лет пишет свои истории о неблагодарных детях («Мне 62, из 4 детей поздравил только сын», «fui maltratada por mis hijos»)",
     "Темы «неблагодарные дети» и «одинокая старость» дают самое сильное личное вовлечение. В конце ролика спрашивайте: «А с вами такое было?»"),
    ("Семейные", "Массовые просьбы «Segunda parte», «Next part please» (ES/EN); каналы закрепляют «parte 2 ya viene»",
     "Стратегия сериала: клиффхэнгер → часть 2 через 3–5 дней. При этом хвалят и «полные истории, а не на половину» — первая часть должна всё равно давать развязку"),
    ("Семейные", "Усталость от штампов: «no yelling or slapping… or rich and poor storyline. Very unique» (390 лайков)",
     "Возможность: сюжеты без пощёчин и без «миллионера и бедной», где развязка строится на уме героя"),
    ("Семейные", "Спорный персонаж (Nathan) собрал тысячи лайков под комментариями «я бы бросила его»",
     "Морально спорный второстепенный герой = споры в комментариях = продвижение"),
    ("Семейные ES", "Сильная религиозность: «Dios nunca nos abandona», «Amén»",
     "В испанских историях вплетать веру и мотив «Dios jamás abandona». Это работает и в превью"),
    ("Семейные DE", "Обожают животных: под историей про слепого пса десятки комментариев «пёс — лучшее наследство»",
     "Добавлять в сюжеты животное как моральный ориентир («собака сразу почувствовала плохих людей»)"),
    ("Семейные EN 2026-11-23", "Сотни лайков у жалоб на ИИ-картинку: «images were all over the place» (461), «so many flaws and disconnected scenes» (474), «hair up then down»",
     "Визуальная консистентность персонажей (одно лицо, одна одежда в сцене) — уже фактор удержания. Меньше сцен, но согласованных"),
    ("Семейные ES 2026-11-23", "У игровых каналов (Solo Historias) зрители знают актёров по именам и ждут «злодейку Фернанду» (439 лайков)",
     "Постоянные персонажи из ролика в ролик (одна и та же злая невестка, соседка, адвокат) создают привязанность и сериальность"),
    ("Семейные DE 2026-11-23", "Хвалят спокойный, продуманный план героя: «Opa Alwin hat die Familie so genial reingelegt – ein Meisterplan» (53), «Die Enkelin hat alles in Ruhe gemacht» (67)",
     "Немцам заходит хладнокровная месть по плану, а не крик. Подходит рассказчице канала A"),
    ("Семейные EN 2026-11-30", "Под «Billionaire Pretended His Card Bounced» (13M) зрители пишут свои истории доброты незнакомцев (1 638 и 1 289 лайков)",
     "Сюжеты о маленькой доброте провоцируют личные истории в комментариях. В конце спрашивать: «Кто однажды помог вам?»"),
    ("Семейные ES 2026-11-30", "«No es un drama, es una enseñanza» (820); хвалят истории «completas, no a medias»; закреп со ссылкой на продолжение — 648 лайков",
     "Подавать ролик как урок жизни; если есть часть 2, закреплять ссылку на неё первым комментарием"),
    ("Предсказания DE/EN", "Люди пишут свой знак и надежды: «Ich bin Wassermann, hoffe auf Ruhe und Gesundheit»",
     "Ролики по знакам + в начале «напиши свой знак в комментариях». Это готовое вовлечение"),
    ("Предсказания все языки", "В топе скепсис-конспирология: «это не предсказания, а их планы» / «predictive programming» / «no es predicción, es plan ejecutado»",
     "Новый угол: «Симпсоны: предсказание или план?». Рамка «элиты знают заранее» совпадает с мнением аудитории"),
    ("Предсказания EN", "ИИ вызывает сильный страх и много комментариев (4 000 лайков у комментария под «10 Times AI Said…»)",
     "Связки «ИИ + пророчество», «Нострадамус предсказал ИИ?»"),
    ("Предсказания ES", "Закреп «какое пророчество поразило больше всего? Напиши номер 1–6» набрал 3 163 лайка",
     "Нумеровать пророчества в ролике и просить ответить цифрой"),
    ("Оба", "Жалобы: навязчивая музыка, движущийся фон, реклама поверх концовки, кликбейт-превью",
     "Тихий фон, без рекламы в последние 2 минуты, превью должно соответствовать содержанию"),
]

COLS = ['Тема / кластер', 'Где сильна (★ = сила)', 'Примеры хитов (просмотры, подписчики канала)', 'Что работает', 'Новые углы подачи']
summary = pd.read_excel(SRC, sheet_name='Ниши_сводка').drop(columns=['shorts_share'])
summary = summary[summary.niche.isin(KEEP)]

with pd.ExcelWriter(OUT, engine='openpyxl') as xw:
    pd.DataFrame(FAM, columns=COLS).to_excel(xw, sheet_name='Темы_семейные', index=False)
    if 'predictions' in KEEP:
        pd.DataFrame(PRED, columns=COLS).to_excel(xw, sheet_name='Темы_предсказания', index=False)
    pd.DataFrame([f for f in FORMULAS if 'predictions' in KEEP or not f[2].startswith('Предсказания')], columns=['Формула названия', 'Пример', 'Где применять']).to_excel(xw, sheet_name='Формулы_названий', index=False)
    pd.DataFrame([t for t in THUMBS if 'predictions' in KEEP or not t[0].startswith('Предсказания')], columns=['Где', 'Что на превью хитов', 'Вывод']).to_excel(xw, sheet_name='Превью', index=False)
    pd.DataFrame([c for c in COMMENTS if 'predictions' in KEEP or not c[0].startswith('Предсказания')], columns=['Ниша', 'Что пишут зрители', 'Что делать']).to_excel(xw, sheet_name='Комментарии_инсайты', index=False)
    cm = pd.read_csv(f'output/comments_{STAMP}.csv')
    cm = cm[cm.niche.isin(KEEP)]
    cm = cm[cm.is_request | (cm.likes >= 50)].sort_values(['niche', 'lang', 'likes'], ascending=[True, True, False])
    cm.drop(columns=['is_request']).to_excel(xw, sheet_name='Комментарии_топ', index=False)
    summary.to_excel(xw, sheet_name='Сравнение_ниш', index=False)
    hits.to_excel(xw, sheet_name='Хиты_малых_каналов', index=False)
    ch = pd.read_excel(SRC, sheet_name='Каналы')
    ch = ch[ch.niche.isin(KEEP)].sort_values(['niche', 'lang', 'outliers'], ascending=[True, True, False])
    ch.to_excel(xw, sheet_name='Конкуренты', index=False)
    d = pd.read_excel(SRC, sheet_name='Все_ролики')
    d = d[d.niche.isin(KEEP) & (d.outlier_x >= 3) & (d.age_days >= 7) & (d.age_days <= 400)]
    d = d.sort_values(['niche', 'lang', 'outlier_x'], ascending=[True, True, False])
    d = d[['niche', 'lang', 'title', 'outlier_x', 'views', 'channel_median', 'channel', 'duration_s',
           'published', 'url', 'thumbnail']].rename(columns={'outlier_x': 'во_сколько_раз_выше_медианы_канала'})
    d['duration_s'] = d['duration_s'] // 60
    d = d.rename(columns={'duration_s': 'длительность_мин'})
    d.to_excel(xw, sheet_name='Выбросы_конкурентов', index=False)
    for ws in xw.book.worksheets:
        for i, col in enumerate(ws.columns, 1):
            w = max(len(line) for c in col for line in str(c.value or '').split('\n'))
            ws.column_dimensions[get_column_letter(i)].width = min(w + 2, 60)
        for row in ws.iter_rows():
            for c in row:
                c.alignment = Alignment(wrap_text=True, vertical='top')
        for c in ws[1]:
            c.font = Font(bold=True)
        ws.freeze_panes = 'A2'

print(OUT, len(hits))
