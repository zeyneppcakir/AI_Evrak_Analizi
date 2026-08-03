import hashlib
import json
import os
import re
from io import BytesIO
from pathlib import Path

import fitz
import streamlit as st
from docx import Document
from dotenv import load_dotenv
from google import genai
from google.genai import types # fiş görselini gemini nin anlayabileceği hale çevirir
from reportlab.lib.pagesizes import A4
from reportlab.lib.styles import getSampleStyleSheet
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.ttfonts import TTFont
from reportlab.platypus import Paragraph, SimpleDocTemplate, Spacer
from database import (
    create_tables,
    delete_document_analysis,
    delete_receipt_analysis,
    get_document_analyses,
    get_receipt_analyses,
    save_document_analysis,
    save_receipt_analysis
)

st.set_page_config(
    page_title="DocAI",
    page_icon="📄",
    layout="wide",
    initial_sidebar_state="collapsed"
)
create_tables()


st.markdown(
    """
    <style>
        .block-container {
            max-width: 1180px;
            padding-top: 2rem;
            padding-bottom: 4rem;
        }

        div[data-testid="stVerticalBlockBorderWrapper"] {
            border-radius: 18px;
        }

        div.stButton > button,
        div.stDownloadButton > button {
            border-radius: 10px;
            min-height: 2.75rem;
            font-weight: 600;
        }

        div[data-testid="stFileUploader"] {
            padding: 0.8rem;
            border-radius: 16px;
        }

        div[data-testid="stAlert"],
        div[data-testid="stExpander"] {
            border-radius: 12px;
        }
    </style>
    """,
    unsafe_allow_html=True
)

# --------------------------------------------------
# AYARLAR
# --------------------------------------------------

load_dotenv()

api_key = os.getenv("GEMINI_API_KEY")
model = "gemini-2.5-flash"


# --------------------------------------------------
# SESSION STATE
# --------------------------------------------------

if "chat_history" not in st.session_state:
    st.session_state.chat_history = []

if "analysis_result" not in st.session_state:
    st.session_state.analysis_result = ""

if "receipt_result" not in st.session_state:
    st.session_state.receipt_result = ""

if "current_file_hash" not in st.session_state:
    st.session_state.current_file_hash = None


# --------------------------------------------------
# YARDIMCI FONKSİYONLAR
# --------------------------------------------------

def extract_pdf_text(file_bytes):
    """
    PDF dosyasındaki metni çıkarır.

    Geriye:
    - PDF metni
    - Sayfa sayısı
    döndürür.
    """
    extracted_text = ""

    with fitz.open(
        stream=file_bytes,
        filetype="pdf"
    ) as pdf:
        for page_number, page in enumerate(pdf, start=1):
            page_text = page.get_text()

            extracted_text += (
                f"\n\n--- Sayfa {page_number} ---\n\n"
                f"{page_text}"
            )

        page_count = len(pdf)

    return extracted_text.strip(), page_count

def create_receipt_image_part(file_bytes, mime_type):
    """
    Yüklenen fiş görselini Gemini'ye gönderilebilecek
    görsel parçasına dönüştürür.
    """
    return types.Part.from_bytes(
        data=file_bytes,
        mime_type=mime_type
    )


def create_analysis_prompt(
    analysis_type,
    text,
    custom_prompt=""
):
    """
    Kullanıcının seçtiği analiz türüne göre
    Gemini'ye gönderilecek promptu oluşturur.
    """

    if analysis_type == "Genel Analiz":
        return f"""
Sen profesyonel bir belge analiz asistanısın.

Aşağıdaki belgeyi şu başlıklara göre analiz et:

1. Belgenin konusu ve amacı
2. Kısa özet
3. Önemli maddeler
4. Eksik veya belirsiz bilgiler
5. Dikkat edilmesi gereken noktalar
6. Genel değerlendirme

Belgede bulunmayan bilgileri uydurma.
Cevabını açık, düzenli ve Türkçe olarak yaz.

Belge metni:

{text}
"""

    if analysis_type == "Kısa Özet":
        return f"""
Aşağıdaki belgeyi dikkatlice incele.

Belgenin temel konusunu ve en önemli bilgilerini içeren,
açık ve kısa bir Türkçe özet hazırla.

Belgede bulunmayan bilgileri uydurma.

Belge metni:

{text}
"""

    if analysis_type == "Önemli Maddeler":
        return f"""
Aşağıdaki belgeyi incele.

Belgedeki önemli bilgileri, kişileri, tarihleri,
kararları ve dikkat edilmesi gereken noktaları
düzenli maddeler hâlinde listele.

Belgede bulunmayan bilgileri uydurma.
Cevabını Türkçe olarak yaz.

Belge metni:

{text}
"""

    if analysis_type == "Risk Analizi":
        return f"""
Aşağıdaki belgeyi dikkatlice incele.

Belgede bulunan:

- Riskleri
- Eksik bilgileri
- Belirsiz ifadeleri
- Tutarsızlıkları
- Dikkat edilmesi gereken noktaları

ayrı başlıklar altında açıkla.

Kesin olmayan konularda varsayım yapma.
Belgede bulunmayan bilgileri uydurma.
Cevabını Türkçe olarak yaz.

Belge metni:

{text}
"""

    return f"""
Sen profesyonel bir belge analiz asistanısın.

Kullanıcının aşağıdaki talimatını yalnızca belge metnine
dayanarak cevapla.

Belgede bulunmayan bir bilgi sorulursa,
bu bilginin belgede bulunmadığını açıkça belirt.
Tahmin yürütme ve bilgi uydurma.

Kullanıcının talimatı:

{custom_prompt}

Belge metni:

{text}

Cevabını açık, düzenli ve Türkçe olarak yaz.
"""


def markdown_to_plain_text(markdown_text):
    """
    Gemini cevabındaki temel Markdown işaretlerini
    indirilecek belgeler için temizler.
    """
    plain_text = re.sub(
        r"#{1,6}\s*",
        "",
        markdown_text
    )

    plain_text = plain_text.replace("**", "")
    plain_text = plain_text.replace("__", "")
    plain_text = plain_text.replace("`", "")

    return plain_text.strip()


def create_word_file(content, source_file_name):
    """
    Analiz sonucunu Word dosyasına dönüştürür.
    """
    document = Document()

    document.add_heading(
        "DocAI Belge Analizi",
        level=1
    )

    document.add_paragraph(
        f"Kaynak belge: {source_file_name}"
    )

    document.add_heading(
        "AI Analiz Sonucu",
        level=2
    )

    plain_text = markdown_to_plain_text(content)

    for paragraph in plain_text.split("\n"):
        if paragraph.strip():
            document.add_paragraph(paragraph)

    word_buffer = BytesIO()
    document.save(word_buffer)
    word_buffer.seek(0)

    return word_buffer.getvalue()


def register_pdf_font():
    """
    Türkçe karakterleri desteklemek için uygun yazı tipini bulur.
    Windows sistemlerde Arial kullanılmaya çalışılır.
    """

    possible_font_paths = [
        Path("C:/Windows/Fonts/arial.ttf"),
        Path("C:/Windows/Fonts/calibri.ttf"),
        Path(
            "/usr/share/fonts/truetype/dejavu/"
            "DejaVuSans.ttf"
        )
    ]

    for font_path in possible_font_paths:
        if font_path.exists():
            pdfmetrics.registerFont(
                TTFont(
                    "ApplicationFont",
                    str(font_path)
                )
            )

            return "ApplicationFont"

    return "Helvetica"


def create_pdf_file(content, source_file_name):
    """
    Analiz sonucunu PDF dosyasına dönüştürür.
    """
    pdf_buffer = BytesIO()

    document = SimpleDocTemplate(
        pdf_buffer,
        pagesize=A4,
        rightMargin=50,
        leftMargin=50,
        topMargin=50,
        bottomMargin=50
    )

    styles = getSampleStyleSheet()
    font_name = register_pdf_font()

    styles["Title"].fontName = font_name
    styles["Heading2"].fontName = font_name
    styles["BodyText"].fontName = font_name

    story = []

    story.append(
        Paragraph(
            "DocAI Belge Analizi",
            styles["Title"]
        )
    )

    story.append(Spacer(1, 16))

    story.append(
        Paragraph(
            f"Kaynak belge: {source_file_name}",
            styles["BodyText"]
        )
    )

    story.append(Spacer(1, 16))

    story.append(
        Paragraph(
            "AI Analiz Sonucu",
            styles["Heading2"]
        )
    )

    story.append(Spacer(1, 10))

    plain_text = markdown_to_plain_text(content)

    for paragraph in plain_text.split("\n"):
        if paragraph.strip():
            safe_paragraph = (
                paragraph
                .replace("&", "&amp;")
                .replace("<", "&lt;")
                .replace(">", "&gt;")
            )

            story.append(
                Paragraph(
                    safe_paragraph,
                    styles["BodyText"]
                )
            )

            story.append(Spacer(1, 7))

    document.build(story)

    pdf_buffer.seek(0)

    return pdf_buffer.getvalue()


def create_chat_txt(chat_history):
    """
    Sohbet geçmişini düz metne dönüştürür.
    """
    lines = []

    for message in chat_history:
        if message["role"] == "user":
            speaker = "Kullanıcı"
        else:
            speaker = "AI Asistan"

        lines.append(
            f"{speaker}:\n{message['content']}\n"
        )

    return "\n".join(lines)


# --------------------------------------------------
# MODERN GİRİŞ ALANI
# --------------------------------------------------

with st.container(border=True):
    title_column, info_column = st.columns(
        [2.3, 1],
        vertical_alignment="center"
    )

    with title_column:
        st.caption("✨ YAPAY ZEKÂ DESTEKLİ BELGE ANALİZİ")
        st.title("DocAI")
        st.markdown(
            """
            PDF belgelerini, fişleri ve faturaları analiz edin;
            önemli bilgileri öne çıkarın ve yüklediğiniz içerik
            hakkında doğal dilde sorular sorun.
            """
        )

    with info_column:
        st.metric(
            label="Desteklenen dosya türleri",
            value="4",
            delta="PDF • PNG • JPG • JPEG"
        )

st.write("")

feature_column_1,     feature_column_2,     feature_column_3,     feature_column_4 = st.columns(4)

with feature_column_1:
    with st.container(border=True):
        st.markdown("### 📄 PDF Analizi")
        st.caption(
            "Özet, önemli maddeler, riskler ve özel analizler."
        )

with feature_column_2:
    with st.container(border=True):
        st.markdown("### 🧾 Fiş / Fatura")
        st.caption(
            "İşletme, tarih, ürün, KDV ve toplam tutar çıkarımı."
        )

with feature_column_3:
    with st.container(border=True):
        st.markdown("### 💬 AI Sohbet")
        st.caption(
            "Belgeniz veya fişiniz hakkında anlık soru-cevap."
        )

with feature_column_4:
    with st.container(border=True):
        st.markdown("### 📥 Dışa Aktarma")
        st.caption(
            "Analizleri TXT, Word ve PDF olarak kaydedin."
        )


# --------------------------------------------------
# API KONTROLÜ
# --------------------------------------------------

if not api_key:
    st.error(
        "API anahtarı bulunamadı. "
        ".env dosyasını kontrol edin."
    )

    st.stop()


client = genai.Client(api_key=api_key)


# --------------------------------------------------
# GEMINI BAĞLANTI TESTİ
# --------------------------------------------------

with st.expander("⚙️ Bağlantı ve sistem durumu"):
    st.success("Gemini API anahtarı başarıyla okundu.")

    if st.button(
        "Gemini Bağlantısını Test Et",
        key="test_gemini_button"
    ):
        try:
            with st.spinner(
                "Gemini bağlantısı test ediliyor..."
            ):
                test_response = (
                    client.models.generate_content(
                        model=model,
                        contents=(
                            "Sadece şu cümleyi yaz: "
                            "Gemini bağlantısı başarılı."
                        )
                    )
                )

            st.success(test_response.text)

        except Exception as error:
            st.error(
                f"Gemini bağlantı hatası: {error}"
            )


# --------------------------------------------------
# DOSYA YÜKLEME
# --------------------------------------------------

st.divider()
st.subheader("Analiz alanı")
st.caption(
    "PDF belgesi veya fiş/fatura görseli yükleyerek başlayın."
)

uploaded_file = st.file_uploader(
    "Analiz etmek istediğiniz dosyayı yükleyin",
    type=["pdf", "png", "jpg", "jpeg"],
    help=(
        "Desteklenen dosya türleri: "
        "PDF, PNG, JPG ve JPEG."
    )
)


if uploaded_file is not None:
    file_bytes = uploaded_file.getvalue()

    file_hash = hashlib.sha256(
        file_bytes
    ).hexdigest()

    # Yeni bir belge yüklendiğinde eski sonuçları temizler.
    if (
        st.session_state.current_file_hash
        != file_hash
    ):
        st.session_state.current_file_hash = file_hash
        st.session_state.chat_history = []
        st.session_state.analysis_result = ""
        st.session_state.receipt_result = ""

    st.success("Dosya başarıyla yüklendi.")

    st.write(
        "Dosya adı:",
        uploaded_file.name
    )

    st.write(
        "Dosya türü:",
        uploaded_file.type
    )

    st.write(
        "Dosya boyutu:",
        uploaded_file.size,
        "byte"
    )

    # --------------------------------------------------
    # PDF İŞLEMLERİ
    # --------------------------------------------------

    if uploaded_file.type == "application/pdf":
        try:
            text, page_count = extract_pdf_text(
                file_bytes
            )

        except Exception as error:
            st.error(
                f"PDF okunurken hata oluştu: {error}"
            )

            st.stop()

        character_count = len(text)

        st.subheader("Belge Bilgileri")

        st.write(
            "Sayfa sayısı:",
            page_count
        )

        st.write(
            "Toplam karakter sayısı:",
            character_count
        )

        # Metin bulunamazsa PDF taranmış olabilir.
        if not text.strip():
            st.warning(
                "Bu PDF dosyasından metin çıkarılamadı. "
                "Belge taranmış bir görüntü olabilir. "
                "OCR desteğini sonraki aşamada ekleyeceğiz."
            )

            st.stop()

        st.subheader("Metin Önizlemesi")

        st.text_area(
            "PDF'den çıkarılan ilk 500 karakter",
            text[:500],
            height=250,
            disabled=True
        )

        # --------------------------------------------------
        # ANALİZ TÜRÜ
        # --------------------------------------------------

        analysis_type = st.selectbox(
            "Analiz türünü seçin",
            [
                "Genel Analiz",
                "Kısa Özet",
                "Önemli Maddeler",
                "Risk Analizi",
                "Kendi Promptumu Yaz"
            ]
        )

        custom_prompt = ""

        if analysis_type == "Kendi Promptumu Yaz":
            custom_prompt = st.text_area(
                "Belge hakkında ne sormak istiyorsunuz?",
                placeholder=(
                    "Örneğin: Bu belgedeki eksik "
                    "bilgileri listele."
                )
            )

        # --------------------------------------------------
        # AI ANALİZİ
        # --------------------------------------------------

        if st.button(
            "AI ile Analiz Et",
            key="analyze_document_button"
        ):
            if (
                analysis_type
                == "Kendi Promptumu Yaz"
                and not custom_prompt.strip()
            ):
                st.warning(
                    "Lütfen belge hakkında bir "
                    "soru veya talimat yazın."
                )

            else:
                prompt = create_analysis_prompt(
                    analysis_type=analysis_type,
                    text=text,
                    custom_prompt=custom_prompt
                )

                try:
                    with st.spinner(
                        "Belge analiz ediliyor, "
                        "lütfen bekleyiniz..."
                    ):
                        response = (
                            client.models.generate_content(
                                model=model,
                                contents=prompt
                            )
                        )

                    st.session_state.analysis_result = (
                        response.text
                    )

                except Exception as error:
                    st.error(
                        f"Belge analiz edilirken "
                        f"hata oluştu: {error}"
                    )

        # --------------------------------------------------
        # ANALİZ SONUCU VE İNDİRME
        # --------------------------------------------------

        if st.session_state.analysis_result:
            st.subheader("🤖 AI Analiz Sonucu")
            

            with st.container(border=True):
                st.markdown(
                    st.session_state.analysis_result
                )

            if st.button(
                "💾 Analizi Veritabanına Kaydet",
                key="save_document_analysis_button",
                use_container_width=True
            ):
                try:
                    saved_record_id = save_document_analysis(
                        file_name=uploaded_file.name,
                        file_type=uploaded_file.type,
                        analysis_type=analysis_type,
                        analysis_result=(
                            st.session_state.analysis_result
                        )
                    )

                    st.success(
                        "Belge analizi veritabanına "
                        f"kaydedildi. Kayıt numarası: "
                        f"{saved_record_id}"
                    )

                except Exception as error:
                    st.error(
                        "Analiz veritabanına "
                        f"kaydedilirken hata oluştu: {error}"
                    )

            plain_analysis = markdown_to_plain_text(
                st.session_state.analysis_result
            )

            txt_content = (
                "AI Destekli Evrak Analizi\n\n"
                f"Kaynak belge: {uploaded_file.name}\n\n"
                "AI Analiz Sonucu\n\n"
                f"{plain_analysis}"
            )

            try:
                word_file = create_word_file(
                    st.session_state.analysis_result,
                    uploaded_file.name
                )

                pdf_file = create_pdf_file(
                    st.session_state.analysis_result,
                    uploaded_file.name
                )

                download_column_1, \
                    download_column_2, \
                    download_column_3 = st.columns(3)

                with download_column_1:
                    st.download_button(
                        label="📄 TXT İndir",
                        data=txt_content.encode("utf-8"),
                        file_name=(
                            "ai_analiz_sonucu.txt"
                        ),
                        mime="text/plain",
                        use_container_width=True
                    )

                with download_column_2:
                    st.download_button(
                        label="📝 Word İndir",
                        data=word_file,
                        file_name=(
                            "ai_analiz_sonucu.docx"
                        ),
                        mime=(
                            "application/vnd.openxmlformats-"
                            "officedocument.wordprocessingml."
                            "document"
                        ),
                        use_container_width=True
                    )

                with download_column_3:
                    st.download_button(
                        label="📕 PDF İndir",
                        data=pdf_file,
                        file_name=(
                            "ai_analiz_sonucu.pdf"
                        ),
                        mime="application/pdf",
                        use_container_width=True
                    )

            except Exception as error:
                st.warning(
                    "İndirme dosyaları "
                    f"hazırlanamadı: {error}"
                )

        # --------------------------------------------------
        # BELGEYLE SOHBET
        # --------------------------------------------------

        st.divider()
        st.subheader("💬 Belge ile Sohbet")

        for message in st.session_state.chat_history:
            with st.chat_message(
                message["role"]
            ):
                st.markdown(
                    message["content"]
                )

        user_question = st.chat_input(
            "Belge hakkında yeni bir soru sorun..."
        )

        if user_question:
            st.session_state.chat_history.append(
                {
                    "role": "user",
                    "content": user_question
                }
            )

            with st.chat_message("user"):
                st.markdown(user_question)

            chat_prompt = f"""
Sen profesyonel bir belge analiz asistanısın.

Yalnızca aşağıdaki belge metnine dayanarak
kullanıcının sorusunu cevapla.

Belgede bulunmayan bir bilgi sorulursa,
bu bilginin belgede yer almadığını açıkça belirt.

Tahmin yürütme ve bilgi uydurma.

Belge metni:

{text}

Kullanıcının sorusu:

{user_question}

Cevabını açık, kısa ve Türkçe olarak yaz.
"""

            try:
                with st.chat_message("assistant"):
                    with st.spinner(
                        "Cevap hazırlanıyor..."
                    ):
                        chat_response = (
                            client.models.generate_content(
                                model=model,
                                contents=chat_prompt
                            )
                        )

                    assistant_answer = (
                        chat_response.text
                    )

                    st.markdown(assistant_answer)

                st.session_state.chat_history.append(
                    {
                        "role": "assistant",
                        "content": assistant_answer
                    }
                )

            except Exception as error:
                st.error(
                    "Soru cevaplanırken "
                    f"hata oluştu: {error}"
                )

        # --------------------------------------------------
        # SOHBET GEÇMİŞİ İŞLEMLERİ
        # --------------------------------------------------

        if st.session_state.chat_history:
            st.subheader("Sohbet Geçmişi İşlemleri")

            chat_txt = create_chat_txt(
                st.session_state.chat_history
            )

            chat_json = json.dumps(
                st.session_state.chat_history,
                ensure_ascii=False,
                indent=4
            )

            chat_column_1, \
                chat_column_2, \
                chat_column_3 = st.columns(3)

            with chat_column_1:
                st.download_button(
                    label="💬 Sohbeti TXT İndir",
                    data=chat_txt.encode("utf-8"),
                    file_name="sohbet_gecmisi.txt",
                    mime="text/plain",
                    use_container_width=True
                )

            with chat_column_2:
                st.download_button(
                    label="📦 Sohbeti JSON İndir",
                    data=chat_json.encode("utf-8"),
                    file_name="sohbet_gecmisi.json",
                    mime="application/json",
                    use_container_width=True
                )

            with chat_column_3:
                if st.button(
                    "🗑️ Sohbeti Temizle",
                    use_container_width=True
                ):
                    st.session_state.chat_history = []
                    st.rerun()

    elif uploaded_file.type.startswith("image/"):
        # --------------------------------------------------
        # FİŞ / FATURA GÖRSEL ANALİZİ
        # --------------------------------------------------

        st.subheader("🧾 Fiş / Fatura Analizi")

        st.image(
            file_bytes,
            caption="Yüklenen fiş veya fatura",
            use_container_width=True
        )

        image_part = create_receipt_image_part(
            file_bytes,
            uploaded_file.type
        )

        receipt_prompt = """
Sen profesyonel bir fiş ve fatura analiz asistanısın.

Gönderilen görseli dikkatlice incele ve yalnızca görselde
açıkça görülen bilgilere dayanarak aşağıdaki alanları çıkar:

1. İşletme adı
2. İşletme adresi
3. Tarih
4. Saat
5. Fiş veya fatura numarası
6. Satın alınan ürünler
7. Ürünlerin adetleri
8. Ürünlerin birim fiyatları
9. Ara toplam
10. KDV bilgisi
11. Toplam tutar
12. Ödeme yöntemi
13. Harcama kategorisi

Bir bilgi görselde açıkça bulunmuyorsa
"Belgede bulunamadı" yaz.

Rakamları ve para tutarlarını dikkatli oku.
Tahmin yürütme ve bilgi uydurma.
Cevabını düzenli başlıklar ve maddeler hâlinde Türkçe yaz.
"""

        if st.button(
            "Fişi Analiz Et",
            key="analyze_receipt_button"
        ):
            try:
                with st.spinner(
                    "Fiş veya fatura analiz ediliyor..."
                ):
                    receipt_response = (
                        client.models.generate_content(
                            model=model,
                            contents=[
                                receipt_prompt,
                                image_part
                            ]
                        )
                    )

                st.session_state.receipt_result = (
                    receipt_response.text
                )

            except Exception as error:
                st.error(
                    "Fiş analiz edilirken hata oluştu: "
                    f"{error}"
                )

        if st.session_state.receipt_result:
            st.subheader("🤖 Fiş Analiz Sonucu")

            with st.container(border=True):
                st.markdown(
                    st.session_state.receipt_result
                )

            if st.button(
                "💾 Fiş Analizini Veritabanına Kaydet",
                key="save_receipt_analysis_button",
                use_container_width=True
            ):
                try:
                    saved_record_id = save_receipt_analysis(
                        file_name=uploaded_file.name,
                        file_type=uploaded_file.type,
                        analysis_result=(
                            st.session_state.receipt_result
                        )
                    )

                    st.success(
                        "Fiş veya fatura analizi "
                        "veritabanına kaydedildi. "
                        f"Kayıt numarası: {saved_record_id}"
                    )

                except Exception as error:
                    st.error(
                        "Fiş analizi veritabanına "
                        f"kaydedilirken hata oluştu: {error}"
                    )

            plain_receipt_result = markdown_to_plain_text(
                st.session_state.receipt_result
            )

            receipt_txt_content = (
                "DocAI Fiş / Fatura Analizi\n\n"
                f"Kaynak belge: {uploaded_file.name}\n\n"
                "Analiz Sonucu\n\n"
                f"{plain_receipt_result}"
            )

            try:
                receipt_word_file = create_word_file(
                    st.session_state.receipt_result,
                    uploaded_file.name
                )

                receipt_pdf_file = create_pdf_file(
                    st.session_state.receipt_result,
                    uploaded_file.name
                )

                receipt_download_column_1, \
                    receipt_download_column_2, \
                    receipt_download_column_3 = st.columns(3)

                with receipt_download_column_1:
                    st.download_button(
                        label="📄 TXT İndir",
                        data=receipt_txt_content.encode("utf-8"),
                        file_name="fis_analiz_sonucu.txt",
                        mime="text/plain",
                        use_container_width=True
                    )

                with receipt_download_column_2:
                    st.download_button(
                        label="📝 Word İndir",
                        data=receipt_word_file,
                        file_name="fis_analiz_sonucu.docx",
                        mime=(
                            "application/vnd.openxmlformats-"
                            "officedocument.wordprocessingml."
                            "document"
                        ),
                        use_container_width=True
                    )

                with receipt_download_column_3:
                    st.download_button(
                        label="📕 PDF İndir",
                        data=receipt_pdf_file,
                        file_name="fis_analiz_sonucu.pdf",
                        mime="application/pdf",
                        use_container_width=True
                    )

            except Exception as error:
                st.warning(
                    "Fiş analizinin indirme dosyaları "
                    f"hazırlanamadı: {error}"
                )

        # --------------------------------------------------
        # FİŞ / FATURA İLE SOHBET
        # --------------------------------------------------

        st.divider()
        st.subheader("💬 Fiş / Fatura ile Sohbet")

        for message in st.session_state.chat_history:
            with st.chat_message(
                message["role"]
            ):
                st.markdown(
                    message["content"]
                )

        receipt_question = st.chat_input(
            "Fiş veya fatura hakkında bir soru sorun..."
        )

        if receipt_question:
            st.session_state.chat_history.append(
                {
                    "role": "user",
                    "content": receipt_question
                }
            )

            with st.chat_message("user"):
                st.markdown(receipt_question)

            receipt_chat_prompt = f"""
Sen profesyonel bir fiş ve fatura analiz asistanısın.

Yalnızca gönderilen fiş veya fatura görselinde açıkça
görülen bilgilere dayanarak kullanıcının sorusunu cevapla.

Görselde bulunmayan bir bilgi sorulursa, bu bilginin
fiş veya faturada bulunmadığını açıkça belirt.

Rakamları, ürün adlarını, tarihleri ve para tutarlarını
dikkatli incele. Tahmin yürütme ve bilgi uydurma.

Kullanıcının sorusu:

{receipt_question}

Cevabını açık, kısa ve Türkçe olarak yaz.
"""

            try:
                with st.chat_message("assistant"):
                    with st.spinner(
                        "Cevap hazırlanıyor..."
                    ):
                        receipt_chat_response = (
                            client.models.generate_content(
                                model=model,
                                contents=[
                                    receipt_chat_prompt,
                                    image_part
                                ]
                            )
                        )

                    receipt_assistant_answer = (
                        receipt_chat_response.text
                    )

                    st.markdown(receipt_assistant_answer)

                st.session_state.chat_history.append(
                    {
                        "role": "assistant",
                        "content": receipt_assistant_answer
                    }
                )

            except Exception as error:
                st.error(
                    "Fiş hakkındaki soru cevaplanırken "
                    f"hata oluştu: {error}"
                )

        # --------------------------------------------------
        # FİŞ SOHBET GEÇMİŞİ İŞLEMLERİ
        # --------------------------------------------------

        if st.session_state.chat_history:
            st.subheader("Sohbet Geçmişi İşlemleri")

            receipt_chat_txt = create_chat_txt(
                st.session_state.chat_history
            )

            receipt_chat_json = json.dumps(
                st.session_state.chat_history,
                ensure_ascii=False,
                indent=4
            )

            receipt_chat_column_1, \
                receipt_chat_column_2, \
                receipt_chat_column_3 = st.columns(3)

            with receipt_chat_column_1:
                st.download_button(
                    label="💬 Sohbeti TXT İndir",
                    data=receipt_chat_txt.encode("utf-8"),
                    file_name="fis_sohbet_gecmisi.txt",
                    mime="text/plain",
                    use_container_width=True
                )

            with receipt_chat_column_2:
                st.download_button(
                    label="📦 Sohbeti JSON İndir",
                    data=receipt_chat_json.encode("utf-8"),
                    file_name="fis_sohbet_gecmisi.json",
                    mime="application/json",
                    use_container_width=True
                )

            with receipt_chat_column_3:
                if st.button(
                    "🗑️ Sohbeti Temizle",
                    key="clear_receipt_chat_button",
                    use_container_width=True
                ):
                    st.session_state.chat_history = []
                    st.rerun()

    else:
        st.warning(
            "Desteklenmeyen bir dosya türü yüklendi."
        )

# --------------------------------------------------
# GEÇMİŞ ANALİZLER
# --------------------------------------------------

st.divider()
st.subheader("📜 Geçmiş Analizler")
st.caption(
    "Daha önce veritabanına kaydedilen belge, fiş ve "
    "fatura analizlerini görüntüleyin."
)

if st.button(
    "🔄 Geçmişi Yenile",
    key="refresh_analysis_history_button"
):
    st.rerun()

try:
    document_history = get_document_analyses()
    receipt_history = get_receipt_analyses()

except Exception as error:
    st.error(
        "Geçmiş analizler veritabanından okunurken "
        f"hata oluştu: {error}"
    )

else:
    document_tab, receipt_tab = st.tabs(
        [
            f"📄 Belge Analizleri ({len(document_history)})",
            f"🧾 Fiş / Fatura Analizleri ({len(receipt_history)})"
        ]
    )

    with document_tab:
        document_search = st.text_input(
            "Belge analizlerinde ara",
            placeholder="Dosya adı veya analiz türü yazın...",
            key="document_history_search"
        )

        filtered_document_history = document_history

        if document_search.strip():
            search_value = document_search.strip().casefold()

            filtered_document_history = [
                record
                for record in document_history
                if (
                    search_value in record["file_name"].casefold()
                    or search_value in record["analysis_type"].casefold()
                )
            ]

        if not document_history:
            st.info(
                "Henüz kaydedilmiş bir belge analizi bulunmuyor."
            )

        elif not filtered_document_history:
            st.info(
                "Arama kriterine uygun belge analizi bulunamadı."
            )

        else:
            for record in filtered_document_history:
                expander_title = (
                    f"#{record['id']} • {record['file_name']} • "
                    f"{record['analysis_type']}"
                )

                with st.expander(expander_title):
                    info_column_1, info_column_2 = st.columns(2)

                    with info_column_1:
                        st.write(
                            "**Dosya türü:**",
                            record["file_type"]
                        )

                        st.write(
                            "**Analiz türü:**",
                            record["analysis_type"]
                        )

                    with info_column_2:
                        st.write(
                            "**Kayıt numarası:**",
                            record["id"]
                        )

                        st.write(
                            "**Kayıt tarihi:**",
                            record["created_at"]
                        )

                    st.markdown("#### Analiz sonucu")
                    st.markdown(record["analysis_result"])

                    st.divider()

                    confirm_document_delete = st.checkbox(
                        "Bu kaydı silmek istediğimi onaylıyorum.",
                        key=f"confirm_document_delete_{record['id']}"
                    )

                    if st.button(
                        "🗑️ Bu belge analizini sil",
                        key=f"delete_document_analysis_{record['id']}",
                        type="secondary",
                        disabled=not confirm_document_delete,
                        use_container_width=True
                    ):
                        try:
                            deleted = delete_document_analysis(
                                record["id"]
                            )

                            if deleted:
                                st.success(
                                    "Belge analizi veritabanından silindi."
                                )
                                st.rerun()

                            else:
                                st.warning(
                                    "Silinecek belge analizi bulunamadı."
                                )

                        except Exception as error:
                            st.error(
                                "Belge analizi silinirken "
                                f"hata oluştu: {error}"
                            )

    with receipt_tab:
        receipt_search = st.text_input(
            "Fiş ve fatura analizlerinde ara",
            placeholder="Dosya adı yazın...",
            key="receipt_history_search"
        )

        filtered_receipt_history = receipt_history

        if receipt_search.strip():
            search_value = receipt_search.strip().casefold()

            filtered_receipt_history = [
                record
                for record in receipt_history
                if search_value in record["file_name"].casefold()
            ]

        if not receipt_history:
            st.info(
                "Henüz kaydedilmiş bir fiş veya "
                "fatura analizi bulunmuyor."
            )

        elif not filtered_receipt_history:
            st.info(
                "Arama kriterine uygun fiş veya fatura "
                "analizi bulunamadı."
            )

        else:
            for record in filtered_receipt_history:
                expander_title = (
                    f"#{record['id']} • {record['file_name']}"
                )

                with st.expander(expander_title):
                    info_column_1, info_column_2 = st.columns(2)

                    with info_column_1:
                        st.write(
                            "**Dosya türü:**",
                            record["file_type"]
                        )

                    with info_column_2:
                        st.write(
                            "**Kayıt numarası:**",
                            record["id"]
                        )

                        st.write(
                            "**Kayıt tarihi:**",
                            record["created_at"]
                        )

                    st.markdown("#### Analiz sonucu")
                    st.markdown(record["analysis_result"])

                    st.divider()

                    confirm_receipt_delete = st.checkbox(
                        "Bu kaydı silmek istediğimi onaylıyorum.",
                        key=f"confirm_receipt_delete_{record['id']}"
                    )

                    if st.button(
                        "🗑️ Bu fiş/fatura analizini sil",
                        key=f"delete_receipt_analysis_{record['id']}",
                        type="secondary",
                        disabled=not confirm_receipt_delete,
                        use_container_width=True
                    ):
                        try:
                            deleted = delete_receipt_analysis(
                                record["id"]
                            )

                            if deleted:
                                st.success(
                                    "Fiş veya fatura analizi "
                                    "veritabanından silindi."
                                )
                                st.rerun()

                            else:
                                st.warning(
                                    "Silinecek fiş veya fatura "
                                    "analizi bulunamadı."
                                )

                        except Exception as error:
                            st.error(
                                "Fiş veya fatura analizi silinirken "
                                f"hata oluştu: {error}"
                            )