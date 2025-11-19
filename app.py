import streamlit as st
from utils import generate_slide_content, create_presentation
import os

st.set_page_config(page_title="AI PPT Generator", page_icon="📊")

st.title("AI PowerPoint Generator 📊")
st.markdown("Generate a PowerPoint presentation from a simple description using AI.")

# Sidebar for API Key
with st.sidebar:
    st.header("Configuration")
    
    # Check if API key is in secrets
    if "GEMINI_API_KEY" in st.secrets:
        api_key = st.secrets["GEMINI_API_KEY"]
        st.success("API Key loaded from secrets")
    else:
        api_key = st.text_input("Enter Gemini API Key", type="password", help="Get your API key from Google AI Studio")
        st.markdown("[Get your API Key here](https://aistudio.google.com/app/apikey)")
    
# Main input area
title = st.text_input("Presentation Title", placeholder="e.g., The Future of AI")
description = st.text_area("Presentation Description", placeholder="e.g., A comprehensive overview of Artificial Intelligence, its history, current state, and future potential.")

if st.button("Generate Presentation"):
    if not api_key:
        st.error("Please enter your Gemini API Key in the sidebar or configure it in secrets.")
    elif not title or not description:
        st.error("Please provide both a title and a description.")
    else:
        with st.spinner("Generating content... This may take a moment."):
            try:
                # Generate content
                data = generate_slide_content(title, description, api_key)
                
                # Create PPT
                with st.spinner("Creating PowerPoint file..."):
                    file_name = create_presentation(data)
                
                # Read file for download
                with open(file_name, "rb") as f:
                    file_data = f.read()
                
                st.success("Presentation ready! Click below to download.")
                st.download_button(
                    label="Download Presentation 📥",
                    data=file_data,
                    file_name=file_name,
                    mime="application/vnd.openxmlformats-officedocument.presentationml.presentation"
                )
                
            except Exception as e:
                st.error(f"An error occurred: {str(e)}")
