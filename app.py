import streamlit as st
import fitz

st.title("AI Destekli Evrak Analizi")
st.write("Hoş geldiniz")

uploaded_file = st.file_uploader(
    "Analiz etmek istediğiniz evrakı yükleyin",
    type=["pdf", "png", "jpg", "jpeg"]
)

if uploaded_file is not None:
    st.success("Dosya başarıyla yüklendi.")
    st.write("Dosya adı:", uploaded_file.name)
    st.write("Dosya türü:", uploaded_file.type)
    st.write("Dosya boyutu:", uploaded_file.size, "byte")

    if uploaded_file.type == "application/pdf":
     with fitz.open(
        stream=uploaded_file.read(),
        filetype="pdf"
    ) as pdf:
        text = ""

        for page in pdf:
            text += page.get_text()

        page_count = len(pdf)

    character_count = len(text)

    st.subheader("Belge Bilgileri")
    st.write("Sayfa sayısı:", page_count)
    st.write("Toplam karakter sayısı:", character_count)

    st.subheader("Metin Önizlemesi")
    st.text_area(
        "PDF'den çıkarılan ilk 500 karakter",
        text[:500],
        height=250
    )