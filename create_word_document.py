from docx import Document
from docx.shared import Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH

# Create a new Document
doc = Document()

# Add title
title = doc.add_heading('Grade 3 - English Exam', 0)
title.alignment = WD_ALIGN_PARAGRAPH.CENTER

# Add header info
header = doc.add_paragraph()
header.add_run('Q.1').bold = True
header.add_run('                                                Grade 3                                                Total 60')

# Q.1 - Creative Writing
doc.add_paragraph('Write creative writing on any one of the following: (a) My best friend (b) My favourite teacher (16 marks)', style='List Number')

# Q.2 - Choose the correct answer
q2 = doc.add_paragraph()
q2.add_run('Q.2 Choose the correct answer: (5 marks)').bold = True

questions_q2 = [
    "1. Which of the following is a proper noun?\n   (a) animal  (b) Bulldog  (c) bird  (d) none of them",
    "2. Which of the following is a common noun?\n   (a) London  (b) America  (c) Dubai  (d) city",
    "3. Proper noun for girl is:\n   (a) mother  (b) sister  (c) Maira  (d) she",
    "4. Italy is a\n   (a) Common noun  (b) proper noun  (c) none of them  (d) all of them",
    "5. Wednesday is a\n   (a) Common noun  (b) proper noun  (c) none of them  (all of them)"
]

for q in questions_q2:
    doc.add_paragraph(q)

# Additional sentences from Image 2
doc.add_paragraph()
sent_header = doc.add_paragraph()
sent_header.add_run('Sentences:').bold = True

sentences = [
    "2. Shahid is going to the store.",
    "3. My mom is helping me and my sister.",
    "4. My friends invited us to their party.",
    "5. My friend gave Fatima a gift.",
    "6. Sana is talking to our coach.",
    "7. The dog is following Fiza.",
    "8. Haider gave her a gift on her birthday."
]

for s in sentences:
    doc.add_paragraph(s)

# Q.7 - Match the synonyms
doc.add_paragraph()
q7a = doc.add_paragraph()
q7a.add_run('Q.7 Match the synonyms: (7 marks)').bold = True

synonyms = [
    "hard                                    intelligent",
    "clever                                  begin",
    "listen                                  simple",
    "big                                     tough",
    "start                                   beautiful",
    "pretty                                  large",
    "easy                                    hear"
]

for syn in synonyms:
    doc.add_paragraph(syn)

# Q.7 - Choose suitable pronouns
doc.add_paragraph()
q7b = doc.add_paragraph()
q7b.add_run('Q.7 Choose the suitable pronoun of underline words. (8 marks)').bold = True

doc.add_paragraph("1. Asma is very good at playing the piano.")

# Q.3 - Fill in the blanks
doc.add_paragraph()
q3 = doc.add_paragraph()
q3.add_run('Q.3 Fill in the blanks with appropriate answer (5 marks)').bold = True

blanks = [
    "1. Hibernation means __________",
    "2. Animals hibernate in __________ season.",
    "3. Movement of ant is called __________",
    "4. Sheep's baby is called __________",
    "5. Apple has __________ parts."
]

for b in blanks:
    doc.add_paragraph(b)

# Q.4 - Use words in sentences
doc.add_paragraph()
q4 = doc.add_paragraph()
q4.add_run('Q.4 Use these words into your sentences. (10 marks)').bold = True

doc.add_paragraph("1. Tissue  2. Where  3. Pulling  4. Goose")
doc.add_paragraph("5. King.")

# Q.5 - Answer these questions
doc.add_paragraph()
q5 = doc.add_paragraph()
q5.add_run('Q.5 Answer these Question (10 marks)').bold = True

q5_questions = [
    "1. What is a baby bear called?",
    "2. Who does work in a fire station?",
    "3. Who keeps us healthy?",
    "4. When do apples finish growing?",
    "5. Movement of tiger is called?"
]

for q in q5_questions:
    doc.add_paragraph(q)

# Q.6 - Picture description
doc.add_paragraph()
q6 = doc.add_paragraph()
q6.add_run('Q.6 Picture description (Random)').bold = True

# Save the document
doc.save('/workspace/Grade3_English_Exam_Questions.docx')
print("Word document created successfully: Grade3_English_Exam_Questions.docx")
