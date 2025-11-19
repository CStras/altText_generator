from docx import Document
from pptx import Presentation
from pptx.oxml.xmlchemy import OxmlElement
from openai import OpenAI
import base64


client = OpenAI(api_key="")

# ------------------------------
#  ChatGPT Vision Caption Function
# ------------------------------

def generate_alt_text(image_bytes):
    """Send an image to ChatGPT Vision and return a caption."""
    image_base64 = base64.b64encode(image_bytes).decode("utf-8")
    image_url = f"data:image/png;base64,{image_base64}"
    response = client.chat.completions.create(
        model="gpt-4o-mini",   # or gpt-4o, gpt-5.1, etc.
        messages=[
            {
                "role": "user",
                "content": [
                    {"type": "text", "text": "Please generate descriptive alt text for this image."},
                    {"type": "image_url", "image_url": {"url": image_url}},
                ],
            }
        ],
        max_tokens=100,
    )
    return response.choices[0].message.content.strip()


# ------------------------------
#  PPTX ALT-TEXT HANDLING
# ------------------------------

def ensure_cNvPr(shape):
    """
    Return or create the <p:cNvPr> node for a PPTX shape.
    """
    el = shape.element

    nvPr = el.find(".//p:cNvPr", el.nsmap)
    if nvPr is not None:
        return nvPr

    # Create entire non-visual property structure if missing
    nvPicPr = el.find(".//p:nvPicPr", el.nsmap)
    if nvPicPr is None:
        nvPicPr = OxmlElement("p:nvPicPr")
        el.insert(0, nvPicPr)

    cNvPr = OxmlElement("p:cNvPr")
    cNvPr.set("id", "1")
    cNvPr.set("name", "Generated")
    nvPicPr.insert(0, cNvPr)

    return cNvPr


def set_alt_text_pptx(shape, text):
    """Assign alt text to PPTX image shape, creating XML nodes if needed."""
    cNvPr = ensure_cNvPr(shape)

    # Alt text lives in "descr" and sometimes "title"
    cNvPr.set("descr", text)
    # cNvPr.set("title", text) 


def process_pptx(input_path, output_path):
    prs = Presentation(input_path)

    for slide in prs.slides:
        for shape in slide.shapes:
            if shape.shape_type == 13:  # picture
                image = shape.image
                image_bytes = image.blob

                # Generate alt text via ChatGPT
                alt = generate_alt_text(image_bytes)

                # Assign alt text (with missing-node creation)
                set_alt_text_pptx(shape, alt)

                print(f"[PPTX] Added alt text: {alt}")

    prs.save(output_path)
    print(f"Saved updated PPTX to {output_path}")


# ------------------------------
# DOCX ALT-TEXT HANDLING
# ------------------------------

def ensure_docPr(shape):
    """
    Return or create <wp:docPr> for a DOCX inline shape.
    """
    inline = shape._inline

    docPr = inline.docPr
    if docPr is not None:
        return docPr

    # Build wp:docPr node if missing
    docPr = OxmlElement("wp:docPr")
    docPr.set("id", "1")
    docPr.set("name", "GeneratedPicture")

    inline.insert(0, docPr)
    return docPr


def set_alt_text_docx(shape, text):
    """Assign alt text to DOCX image shape, creating XML nodes if needed."""
    docPr = ensure_docPr(shape)

    docPr.set("descr", text)
    docPr.set("title", text)


def process_docx(input_path, output_path):
    document = Document(input_path)

    for shape in document.inline_shapes:
        embed = shape._inline.graphic.graphicData.pic.blipFill.blip.embed
        img_part = document.part.related_parts[embed]

        img_data = img_part.blob

        alt = generate_alt_text(img_data)

        set_alt_text_docx(shape, alt)

        print(f"[DOCX] Added alt text: {alt}")

    document.save(output_path)
    print(f"Saved updated DOCX to {output_path}")


# ------------------------------
# Main Example
# ------------------------------

if __name__ == "__main__":
    # Process PPTX
    process_pptx("Presentation.pptx", "output4.pptx")

    # Process DOCX
    # process_docx("input.docx", "output.docx")
