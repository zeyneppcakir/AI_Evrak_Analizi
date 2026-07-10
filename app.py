import streamlit as st
import fitz

st.title("AI Destekli Evrak Analizi")
st.write("Hoşgeldiniz")
uploaded_file = st.file_uploader("Analiz etmek istediğiniz evrakı yükleyin",
 type=["pdf", "png","jpg", "jpeg"])

if uploaded_file is  not None:
 st.success("Dosya başarıyle yüklendi.")
 st.write("Dosya adı:", uploaded_file.name)
 st.write("Dosya türü:", uploaded_file.type)
 st.write("Dosya boyutu:", uploaded_file.size, "byte")
 if uploaded_file.type == "application/pdf":
  with fitz.open(stream= uploaded_file.read(), filetype="pdf")as pdf:
    text =""

    for page in pdf:
      text += page.get_text()
  st.subheader("PDF den çıkarılan metin")
  st.text_area("Metin", text, height=300)