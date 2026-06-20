import requests
import base64
from jinja2 import Template

ONENOTE_PAGE_TEMPLATE = """
<!DOCTYPE html>
<html>
<head>
  <title>{{ title }}</title>
  <meta name="created" content="{{ created_time }}" />
</head>
<body>
  {% for slide in slides %}
    <div style="margin-bottom: 40px; border-bottom: 1px solid #ccc; padding-bottom: 20px;">
      <h2>{{ slide.title }}</h2>
      
      {% for element in slide.elements %}
        {% if element.type == 'text' %}
          {% for p in element.paragraphs %}
            {% if p.level > 0 %}
              <ul style="margin-left: {{ p.level * 20 }}px;">
                <li>{{ p.text }}</li>
              </ul>
            {% else %}
              <p>{{ p.text }}</p>
            {% endif %}
          {% endfor %}
        {% elif element.type == 'table' %}
          <table border="1" style="border-collapse: collapse; width: 100%;">
            {% for row in element.data %}
              <tr>
                {% for cell in row %}
                  <td style="padding: 8px;">{{ cell }}</td>
                {% endfor %}
              </tr>
            {% endfor %}
          </table>
        {% endif %}
      {% endfor %}

      {% for img in slide.images %}
        <p><img src="name:{{ img.name }}" alt="Slide visual block" /></p>
      {% endfor %}

      {% if slide.notes %}
        <div style="background-color: #f9f9f9; border-left: 4px solid #5c2d91; padding: 10px; margin-top: 10px;">
          <strong>Speaker Notes:</strong>
          <p>{{ slide.notes }}</p>
        </div>
      {% endif %}
      
      <p style="font-size: 8pt; color: #888;">Slide {{ slide.slide_number }}</p>
    </div>
  {% endfor %}
</body>
</html>
"""

def send_to_onenote(access_token: str, title: str, slides: list, created_time: str = "2026-06-20T21:00:00"):
    """
    Creates a new OneNote page containing HTML contents and embedded images
    using Microsoft Graph API's multipart/form-data upload.
    """
    url = "https://graph.microsoft.com/v1.0/me/onenote/pages"
    headers = {
        "Authorization": f"Bearer {access_token}"
    }

    # Compile the Jinja2 HTML Page template
    template = Template(ONENOTE_PAGE_TEMPLATE)
    html_content = template.render(
        title=title,
        created_time=created_time,
        slides=slides
    )

    # Build multipart request payload
    files = {
        "Presentation": ("presentation", html_content, "text/html")
    }

    # Add images references in slides
    for slide in slides:
        for img in slide.get("images", []):
            img_name = img["name"]
            base64_data = img.get("base64_data")
            if base64_data:
                # Decode the base64 data back to bytes
                img_bytes = base64.b64decode(base64_data)
                files[img_name] = (img_name, img_bytes, img["content_type"])

    response = requests.post(url, headers=headers, files=files)
    
    if response.status_code == 201:
        return response.json()
    else:
        raise Exception(f"Graph API Error: {response.status_code} - {response.text}")
