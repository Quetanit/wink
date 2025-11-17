import streamlit as st
import pandas as pd
from docx import Document
import fitz
from io import BytesIO
import spacy
import openpyxl
import re

st.title("🎬 ИИ-сервис препродакшн планирования съемок")

uploaded_files = st.file_uploader(
    "Загрузите сценарии (PDF или DOCX)", 
    type=['pdf', 'docx', 'doc'], 
    accept_multiple_files=True
)

if not uploaded_files:
    st.stop()

if len(uploaded_files) > 100:
    st.error("Максимальное количество файлов - 100")
    st.stop()

st.success(f"Загружено файлов: {len(uploaded_files)}")

@st.cache_resource
def load_spacy_model():
    try:
        try:
            nlp = spacy.load("ru_core_news_md")
        except OSError:
            st.warning("Русская модель spaCy не найдена. Используем английскую модель.")
            nlp = spacy.load("en_core_web_sm")
        return nlp
    except Exception as e:
        st.error(f"Ошибка загрузки модели spaCy: {e}")
        st.stop()

nlp = load_spacy_model()

def extract_text_from_pdf(file):
    try:
        doc = fitz.open(stream=file.read(), filetype="pdf")
        text = ""
        for page in doc:
            text += page.get_text()
        return text
    except Exception as e:
        st.error(f"Ошибка при чтении PDF: {e}")
        return ""

def extract_text_from_docx(file_bytes):
    try:
        file_buffer = BytesIO(file_bytes)
        doc = Document(file_buffer)
        text = ""
        for paragraph in doc.paragraphs:
            text += paragraph.text + "\n"
        return text
    except Exception as e:
        st.error(f"Ошибка при чтении DOCX: {e}")
        return ""

def analyze_script_text(text, filename=""):
    lines = [line.strip() for line in text.splitlines() if line.strip()]
    scenes = []
    current_scene = None

    for line in lines:
        line_upper = line.upper()
        if (re.match(r'^СЦЕНА\s+\d+', line_upper) or 
            'INT.' in line_upper or 'EXT.' in line_upper or 
            'ИНТ.' in line_upper or 'НАТ.' in line_upper or
            'ИНТЕРЬЕР' in line_upper or 'НАРУЖКА' in line_upper or
            'INTERIOR' in line_upper or 'EXTERIOR' in line_upper):
            if current_scene is not None:
                scenes.append(current_scene)
            current_scene = {
                "header": line,
                "content": "",
                "full_text": line + " "
            }
        elif current_scene is not None:
            current_scene["content"] += line + " "
            current_scene["full_text"] += line + " "

    if current_scene is not None:
        scenes.append(current_scene)

    if len(scenes) == 0:
        scenes.append({"header": f"Сцена 1 - {filename}", "content": text[:1000], "full_text": text})

    data = []

    for i, scene in enumerate(scenes):
        header = scene["header"]
        content = scene["content"].lower()
        full_text = scene["full_text"].lower()

        scene_num = str(i + 1)

        header_upper = header.upper()
        if any(x in header_upper for x in ["INT.", "ИНТ.", "ИНТЕРЬЕР", "INTERIOR"]):
            int_ext = "Интерьер"
        elif any(x in header_upper for x in ["EXT.", "НАТ.", "НАРУЖКА", "EXTERIOR"]):
            int_ext = "Натура"
        else:
            int_ext = "Не указано"

        try:
            doc = nlp(scene["content"])
            characters = list(set([
                ent.text for ent in doc.ents
                if ent.label_ in ['PER', 'PERSON'] and len(ent.text) > 2
            ]))
        except Exception as e:
            characters = []
        
        characters_str = ", ".join(characters) if characters else ""

        seasons = {
            "зима": ["зима", "зимой", "снег", "мороз", "холод", "новый год", "рождество"],
            "весна": ["весна", "весной", "тает", "почки", "цветение", "апрель", "май"],
            "лето": ["лето", "летом", "жара", "пляж", "отпуск", "июнь", "июль", "август"],
            "осень": ["осень", "осенью", "листья", "дождь", "сентябрь", "октябрь", "ноябрь"]
        }
        
        season_detected = ""
        for season, keywords in seasons.items():
            if any(keyword in full_text for keyword in keywords):
                season_detected = season
                break

        extras_keywords = [
            "толпа", "гости", "прохожие", "жители", "публика", "зрители", "народ",
            "очередь", "митинг", "демонстрация", "фестиваль", "концерт", "ресторан",
            "бар", "клуб", "дискотека", "вечеринка", "собрание", "зал", "аудитория"
        ]
        extras = "есть" if any(kw in full_text for kw in extras_keywords) else ""

        grouping_keywords = [
            "солдаты", "полиция", "офицеры", "сотрудники", "команда", "бригада",
            "группа", "отряд", "хор", "оркестр", "танцоры", "актеры", "студенты",
            "школьники", "делегация"
        ]
        grouping = "есть" if any(kw in full_text for kw in grouping_keywords) else ""

        makeup_keywords = [
            "грим", "макияж", "раны", "кровь", "шрамы", "старени", "состарить",
            "борода", "усы", "татуировка", "румяна", "пудра", "визаж", "бледный",
            "загар", "синяки", "ожоги"
        ]
        makeup = "требуется" if any(kw in full_text for kw in makeup_keywords) else ""

        costume_keywords = [
            "костюм", "платье", "одежда", "наряд", "униформа", "форма", "пиджак",
            "брюки", "юбка", "рубашка", "футболка", "свитер", "пальто", "куртка",
            "шляпа", "кепка", "галстук", "бабочка", "украшения", "драгоценности"
        ]
        costume = "требуется" if any(kw in full_text for kw in costume_keywords) else ""

        props_keywords = [
            "телефон", "ноутбук", "пистолет", "нож", "ключ", "бутылка", "кофе",
            "сумка", "документ", "письмо", "книга", "очки", "часы", "кольцо",
            "портфель", "зонт", "очки", "зажигалка", "сигареты", "вино", "еда",
            "посылка", "коробка", "чемодан", "кошелек", "деньги", "карта"
        ]
        props = [p for p in props_keywords if p in full_text]

        transport_keywords = [
            "автомобиль", "машина", "мотоцикл", "велосипед", "вертолёт", "самолет",
            "поезд", "автобус", "такси", "трамвай", "метро", "корабль", "лодка",
            "яхта", "грузовик", "фургон", "скорая", "полиция", "пожарная"
        ]
        transport = [t for t in transport_keywords if t in full_text]

        decoration_keywords = [
            "комната", "офис", "квартира", "дом", "улица", "парк", "лес", "поле",
            "гора", "пляж", "река", "озеро", "мост", "площадь", "стадион", "театр",
            "кинотеатр", "больница", "школа", "университет", "ресторан", "кафе",
            "бар", "клуб", "магазин", "рынок", "вокзал", "аэропорт", "порт"
        ]
        decoration = [d for d in decoration_keywords if d in full_text]

        pyro_keywords = [
            "взрыв", "взрывы", "петарды", "фейерверк", "салют", "динамит", "тнт",
            "граната", "снаряд", "мина", "зажигательная", "огненный", "порох"
        ]
        pyro = "есть" if any(kw in full_text for kw in pyro_keywords) else ""

        stunts_keywords = [
            "прыжок", "падение", "драка", "борьба", "бег", "погоня", "стрельба",
            "авария", "трюк", "каскадер", "падение", "высот", "автомобиль",
            "мотоцикл", "акробатика", "кувырок", "удар", "нож", "битва", "схватка"
        ]
        stunts = [s for s in stunts_keywords if s in full_text]

        music_keywords = [
            "музыка", "песня", "саундтрек", "мелодия", "ритм", "бит", "оркестр",
            "хор", "пение", "вокал", "гитара", "пианино", "скрипка", "барабан",
            "диджей", "концерт", "дискотека", "радио", "плейлист"
        ]
        music = "есть" if any(kw in full_text for kw in music_keywords) else ""

        vfx_keywords = [
            "спецэффект", "cgi", "хромакей", "зеленый экран", "компьютерная графика",
            "визуальный эффект", "анимация", "3d", "взрыв", "огонь", "дым", "туман",
            "дождь", "снег", "молния", "гром", "пыль", "искры", "лазер", "голограмма"
        ]
        vfx = [e for e in vfx_keywords if e in full_text]

        equipment_keywords = [
            "дрон", "квадрокоптер", "кран", "операторский кран", "стабилизатор",
            "стедикам", "рельсы", "тележка", "вертолет", "подвес", "трос",
            "подводная съемка", "макросъемка", "таймлапс", "slow motion",
            "высокоскоростная", "свет", "прожектор", "софтбокс", "отражатель"
        ]
        equipment = [eq for eq in equipment_keywords if eq in full_text]

        synopsis = scene["content"][:150] + "..." if len(scene["content"]) > 150 else scene["content"]

        row = {
            "Файл": filename,
            "Серия": "1",
            "Сцена": scene_num,
            "Режим": "Съёмка",
            "Инт / нат": int_ext,
            "Объект / Подобъект / Синопсис": synopsis,
            "Время года / Примечание": season_detected,
            "Персонажи": characters_str,
            "Массовка": extras,
            "Групповка": grouping,
            "Грим": makeup,
            "Костюм": costume,
            "Реквизит": ", ".join(props) if props else "",
            "Игровой транспорт": ", ".join(transport) if transport else "",
            "Декорация": ", ".join(decoration) if decoration else "",
            "Пиротехника": pyro,
            "Каскадер / Трюк": ", ".join(stunts) if stunts else "",
            "Музыка": music,
            "Спецэффект": ", ".join(vfx) if vfx else "",
            "Спец. оборудование": ", ".join(equipment) if equipment else "",
        }
        data.append(row)

    return data

all_data = []

progress_bar = st.progress(0)
status_text = st.empty()

for i, uploaded_file in enumerate(uploaded_files):
    status_text.text(f"Обработка файла {i+1}/{len(uploaded_files)}: {uploaded_file.name}")

    if uploaded_file.type == "application/pdf":
        script_text = extract_text_from_pdf(uploaded_file)
    elif uploaded_file.type in ["application/vnd.openxmlformats-officedocument.wordprocessingml.document", 
                               "application/msword"]:
        file_bytes = uploaded_file.read()
        script_text = extract_text_from_docx(file_bytes)
    else:
        st.warning(f"Неподдерживаемый тип файла: {uploaded_file.name}")
        continue

    if not script_text.strip():
        st.warning(f"Не удалось извлечь текст из файла: {uploaded_file.name}")
        continue

    file_data = analyze_script_text(script_text, uploaded_file.name)
    all_data.extend(file_data)
    
    progress_bar.progress((i + 1) / len(uploaded_files))

status_text.text("Обработка завершена!")
st.success(f"Обработано сценариев: {len(all_data)}")

if not all_data:
    st.error("Не удалось обработать ни один файл")
    st.stop()

df_result = pd.DataFrame(all_data)

st.subheader("Извлечённые данные")
st.dataframe(df_result)

st.subheader("Статистика обработки")
col1, col2, col3 = st.columns(3)
with col1:
    st.metric("Всего файлов", len(uploaded_files))
with col2:
    st.metric("Обработано сценариев", len(all_data))
with col3:
    st.metric("Уникальных файлов", df_result['Файл'].nunique())

try:
    wb = openpyxl.Workbook()
    ws = wb.active

    headers = [
        "Файл", "Серия", "Сцена", "Режим", "Инт / нат", "Объект / Подобъект / Синопсис",
        "Время года / Примечание", "Персонажи", "Массовка", "Групповка", "Грим",
        "Костюм", "Реквизит", "Игровой транспорт", "Декорация", "Пиротехника",
        "Каскадер / Трюк", "Музыка", "Спецэффект", "Спец. оборудование"
    ]
    ws.append(headers)

    for _, row in df_result.iterrows():
        ws.append([
            row["Файл"], row["Серия"], row["Сцена"], row["Режим"], row["Инт / нат"],
            row["Объект / Подобъект / Синопсис"], row["Время года / Примечание"],
            row["Персонажи"], row["Массовка"], row["Групповка"], row["Грим"],
            row["Костюм"], row["Реквизит"], row["Игровой транспорт"], row["Декорация"],
            row["Пиротехника"], row["Каскадер / Трюк"], row["Музыка"], row["Спецэффект"],
            row["Спец. оборудование"]
        ])

    output_buffer = BytesIO()
    wb.save(output_buffer)
    output_buffer.seek(0)

    st.download_button(
        label=f"📥 Скачать препродакшн-таблицу ({len(all_data)} сценариев)",
        data=output_buffer,
        file_name="препродакшн_таблица_все_сценарии.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
    )

except Exception as e:
    st.error(f"Ошибка при создании Excel файла: {e}")