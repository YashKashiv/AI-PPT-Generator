import os
import json
import re
import requests
import tempfile
import streamlit as st

from dotenv import load_dotenv
from groq import Groq

from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE


load_dotenv()

GROQ_API_KEY = os.getenv("GROQ_API_KEY")
PEXELS_API_KEY = os.getenv("PEXELS_API_KEY")

client = Groq(api_key=GROQ_API_KEY)


def get_image(query, page=1):

    if not PEXELS_API_KEY:
        return None

    url = "https://api.pexels.com/v1/search"

    headers = {
        "Authorization": PEXELS_API_KEY
    }

    params = {
        "query": query,
        "per_page": 1,
        "page": page
    }

    try:

        r = requests.get(url, headers=headers, params=params)
        data = r.json()

        if data.get("photos"):
            return data["photos"][0]["src"]["large"]

    except:
        pass

    return None


def generate_slides(topic, description, num_slides):

    prompt = f"""
Create {num_slides} slides for a presentation about: {topic}
{description}

Return ONLY a JSON array. Each slide needs:
- A title
- A paragraph (overview/introduction)
- 3-4 bullet points

Format:
[{{"title":"Introduction to {topic}","paragraph":"This is an introductory paragraph that provides context and overview of the topic in 2-3 sentences.","points":["First key point","Second key point","Third key point"]}},{{"title":"Key Benefits","paragraph":"Overview paragraph about benefits.","points":["Benefit point 1","Benefit point 2","Benefit point 3"]}}]

Rules:
- Use descriptive titles, not "Slide 1" or "Slide 2"
- Paragraph should be 2-3 sentences
- Points should be concise (1-2 sentences each)
- Return only the JSON array, no other text
"""

    response = client.chat.completions.create(
        model="llama-3.1-8b-instant",
        messages=[
            {"role": "user", "content": prompt}
        ],
        temperature=0.5
    )

    text = response.choices[0].message.content.strip()

    try:
        json_match = re.search(r"\[.*\]", text, re.DOTALL)
        if json_match:
            slides = json.loads(json_match.group())
        else:
            slides = json.loads(text)
    except Exception as e:
        st.error(f"Parse error: {e}")
        st.code(text)
        slides = []

    for slide in slides:
        slide["image"] = get_image(slide.get("title", ""), slides.index(slide) + 1)

    return slides


def add_gradient_background(slide):

    bg = slide.shapes.add_shape(
        MSO_SHAPE.RECTANGLE,
        0,
        0,
        Inches(13.3),
        Inches(7.5)
    )

    fill = bg.fill
    fill.gradient()
    fill.gradient_angle = 45
    fill.gradient_stops[0].color.rgb = RGBColor(240, 248, 255)
    fill.gradient_stops[1].color.rgb = RGBColor(230, 240, 250)

    bg.line.fill.background()

    slide.shapes._spTree.remove(bg._element)
    slide.shapes._spTree.insert(2, bg._element)


def add_title(slide, text):

    box = slide.shapes.add_textbox(
        Inches(0.7),
        Inches(0.5),
        Inches(8),
        Inches(1)
    )

    tf = box.text_frame
    tf.text = text

    run = tf.paragraphs[0].runs[0]

    run.font.size = Pt(40)
    run.font.bold = True
    run.font.color.rgb = RGBColor(30, 60, 120)


def add_content(slide, paragraph, points):

    box = slide.shapes.add_textbox(
        Inches(0.8),
        Inches(1.8),
        Inches(6.5),
        Inches(5)
    )

    tf = box.text_frame
    tf.clear()
    tf.word_wrap = True

    tf.text = paragraph
    para = tf.paragraphs[0]
    para.font.size = Pt(16)
    para.font.color.rgb = RGBColor(50, 50, 50)
    para.space_after = Pt(16)

    for point in points:
        p = tf.add_paragraph()
        p.text = "• " + point
        p.font.size = Pt(15)
        p.font.color.rgb = RGBColor(50, 50, 50)
        p.level = 0
        p.space_before = Pt(8)


def add_image(slide, url):

    if not url:
        return

    try:
        img = requests.get(url).content

        with tempfile.NamedTemporaryFile(delete=False, suffix=".jpg") as tmp:
            tmp.write(img)
            path = tmp.name

        slide.shapes.add_picture(
            path,
            Inches(7.8),
            Inches(2.5),
            width=Inches(4.5),
            height=Inches(3.5)
        )
    except:
        pass


def add_logos(slide):

    try:
        slide.shapes.add_picture(
            "assets/smartbridge_logo1.png",
            Inches(11.5),
            Inches(0.3),
            height=Inches(0.6)
        )
    except:
        pass

    try:
        slide.shapes.add_picture(
            "assets/smartbridge_logo2.png",
            Inches(0.5),
            Inches(6.7),
            height=Inches(0.5)
        )
    except:
        pass



def create_ppt(slides):

    prs = Presentation()

    for slide in slides:

        s = prs.slides.add_slide(prs.slide_layouts[6])

        add_gradient_background(s)

        add_logos(s)

        add_title(s, slide["title"])

        add_content(s, slide.get("paragraph", ""), slide.get("points", []))

        add_image(s, slide.get("image"))

    file_name = "AI_Modern_Presentation.pptx"

    prs.save(file_name)

    return file_name


st.set_page_config(page_title="AI PPT Generator")

st.title("AI Presentation Generator")

st.write("Generate beautiful AI PowerPoint slides with images.")

topic = st.text_input("Presentation Topic")

description = st.text_area("Description (optional)")

num_slides = st.slider("Number of Slides", 3, 12, 6)

generate = st.button("Generate Presentation")


if generate:
    

    if not topic:
        st.warning("Please enter a topic")
        st.stop()

    with st.spinner("Generating presentation..."):

        slides = generate_slides(topic, description, num_slides)

        if not slides:

            st.error("AI failed to generate slides")

        else:

            ppt = create_ppt(slides)

            st.success("Presentation created!")

            with open(ppt, "rb") as f:

                st.download_button(
                    "Download PPT",
                    f,
                    file_name="AI_Presentation.pptx"
                )

            st.subheader("Slides Preview")

            for slide in slides:

                st.markdown(f"### {slide['title']}")

                for p in slide["points"]:
                    st.write("-", p)