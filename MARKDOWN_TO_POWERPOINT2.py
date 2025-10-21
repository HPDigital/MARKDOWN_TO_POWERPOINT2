"""
MARKDOWN_TO_POWERPOINT2
"""

#!/usr/bin/env python
# coding: utf-8

# In[1]:


from pptx import Presentation
from pptx.util import Inches
import re

# Load the markdown file
file_path = r"C:\Users\HP\Downloads\Presentacion.md"
with open(file_path, 'r', encoding='utf-8') as file:
    content = file.readlines()

# Create a PowerPoint presentation
prs = Presentation()

# Function to add a slide with title and content
def add_slide(prs, title, content):
    slide_layout = prs.slide_layouts[1]  # Use the layout with a title and content
    slide = prs.slides.add_slide(slide_layout)
    title_placeholder = slide.shapes.title
    content_placeholder = slide.placeholders[1]

    title_placeholder.text = title
    content_placeholder.text = content

# Variables to hold the slide content
current_title = ""
current_content = []

# Regex to match numbers
number_regex = re.compile(r'^\d+')

for line in content:
    if number_regex.match(line.strip()):
        if current_title or current_content:
            add_slide(prs, current_title, "\n".join(current_content))
            current_content = []
        current_title = line.strip()
    else:
        current_content.append(line.strip())

# Add the last slide if there is any content left
if current_title or current_content:
    add_slide(prs, current_title, "\n".join(current_content))

# Save the presentation
# output_path = file_path
# prs.save(output_path)

# output_path
# Update the output path to replace .md with .pptx in the original file path
output_path = file_path.replace('.md', '.pptx')

# Save the presentation with the updated output path
prs.save(output_path)

output_path


# In[ ]:






if __name__ == "__main__":
    pass
