import os
from pptx import Presentation
from pptx.util import Inches, Pt
from fpdf import FPDF

# --- PPTX GENERATION ---
prs = Presentation()

def add_slide(title_text, body_text):
    slide_layout = prs.slide_layouts[1] # Title and Content
    slide = prs.slides.add_slide(slide_layout)
    title = slide.shapes.title
    body = slide.placeholders[1]
    
    title.text = title_text
    tf = body.text_frame
    tf.text = body_text

# Slide 1: Title
slide_layout = prs.slide_layouts[0] # Title Slide
slide = prs.slides.add_slide(slide_layout)
title = slide.shapes.title
subtitle = slide.placeholders[1]
title.text = "Aerial Object Classification & Detection"
subtitle.text = "Distinguishing between Birds and Drones using Deep Learning & YOLO\nPresenter: Nikhil Kumar"

# Add content slides
add_slide("The Challenge", 
"• Problem: Drones and birds often look identical from a distance in open airspace.\n"
"• Why It Matters: Critical for airspace safety, wildlife protection, and security surveillance.\n"
"• Goal: Build an automated pipeline to accurately classify these objects, and detect their precise location in real-world images.")

add_slide("Understanding the Dataset",
"• Initial Check: Sourced varied real-world images of birds and drones.\n"
"• Composition: 1,414 Bird Images, 1,248 Drone Images.\n"
"• Diversity: Handled varying backgrounds (clear skies, clouds, trees), lighting, and distances.\n"
"• Advantage: Naturally balanced classes prevented major biasing during model training.")

add_slide("Getting the Data Ready",
"• Preprocessing: Resized all images to fixed tensor dimensions (224x224).\n"
"• Uniform scaling avoids shape mismatches.\n"
"• Augmentation: Random flipping, slight rotations, zooming, and brightness adjustments.\n"
"• Why? Forces the model to understand shape rather than perfectly centered images.")

add_slide("Approach 1 - The Custom CNN",
"• Building From Scratch: Stacked three convolutional layers.\n"
"• Methodology: Started small (32 filters) for edges, expanded to 128 for complex shapes.\n"
"• Used Batch Normalization, ReLU, and Max Pooling for stability.\n"
"• Outcome: Achieved an 87.44% testing accuracy. Solid baseline, but struggled slightly on distant objects.")

add_slide("Approach 2 - ResNet50 Transfer Learning",
"• Upgrading the Power: Adopted the ResNet50 baseline using pre-trained ImageNet weights.\n"
"• Methodology: Stripped off the final layer and added a simple two-class classifier.\n"
"• Outcome: Massive jump in performance to 99.07% accuracy! (F1-Score: ~0.99).\n"
"• The deep layers caught subtle differences the CNN missed.")

add_slide("Approach 3 - Real-Time YOLOv8",
"• Shifting Focus: Classification is great, but we also need to know exact location.\n"
"• Methodology: Annotated custom dataset with bounding boxes. Trained YOLO to predict coordinates.\n"
"• Outcome: mAP50 (Mean Average Precision): 0.807.\n"
"• Successfully draws tight bounding boxes around objects in real-world tests.")

add_slide("Model Showdown",
"• Custom CNN: 87.44% Acc | 0.87 Precision | 0.87 Recall -> Best for lightweight baseline.\n"
"• ResNet50: 99.07% Acc | 0.99 Precision | 0.99 Recall -> Best for maximum classification accuracy.\n"
"• YOLO: 0.807 mAP50 | 0.833 Precision | 0.768 Recall -> Best for real-time tracking and bounding boxes.")

add_slide("Streamlit Dashboard Deployment",
"• Bringing it to Life: Hosted the models on a Streamlit web app.\n"
"• Features: Users can upload aerial images.\n"
"• Generates probability scores from CNN and ResNet simultaneously.\n"
"• Uses YOLO to draw bounding boxes and label outputs right on the uploaded image.")

add_slide("Conclusion",
"• Key Takeaway 1: Transfer learning (ResNet) is incredibly efficient compared to from-scratch CNNs.\n"
"• Key Takeaway 2: Real-world surveillance requires both classification and location. YOLO delivers localization.\n"
"• Future Steps: Testing on live video streams and expanding dataset to include other objects.")

prs.save("Labmentix_Presentation_NikhilKumar.pptx")


# --- PDF GENERATION ---
class PDF(FPDF):
    def header(self):
        self.set_font('Helvetica', 'B', 15)
        self.cell(0, 10, 'Aerial Object Classification & Detection: Bird vs. Drone', 0, 1, 'C')
        self.set_font('Helvetica', 'I', 10)
        self.cell(0, 10, 'Prepared For: Labmentix Submission | Team Member: Nikhil Kumar', 0, 1, 'C')
        self.ln(5)

    def footer(self):
        self.set_y(-15)
        self.set_font('Helvetica', 'I', 8)
        self.cell(0, 10, f'Page {self.page_no()}/{{nb}}', 0, 0, 'C')

    def chapter_title(self, title):
        self.set_font('Helvetica', 'B', 12)
        self.set_text_color(0, 51, 102)
        self.cell(0, 10, title, 0, 1, 'L')
        self.set_text_color(0, 0, 0)
        self.ln(2)

    def chapter_body(self, text):
        self.set_font('Helvetica', '', 11)
        # Replacing unicode em-dashes
        text = text.replace("—", "-")
        # Using multi_cell for automatic word wrapping
        self.multi_cell(0, 6, text)
        self.ln()

pdf = PDF()
pdf.alias_nb_pages()
pdf.add_page()
pdf.set_auto_page_break(auto=True, margin=15)

# Add content
pdf.chapter_title('1. Introduction and Problem Statement')
pdf.chapter_body(
    "Identifying small objects in the sky-like drones and birds-is getting increasingly "
    "important for airspace safety, wildlife protection, and security surveillance. The main "
    "challenge is that drones and birds often look identical from a distance, sharing similar "
    "shapes and flight patterns.\n\n"
    "For this project, I set out to build a computer vision pipeline capable of telling them apart. "
    "The goal was twofold: first, classify an aerial image into either a 'Bird' or 'Drone' category, "
    "and second, actually draw bounding boxes around the objects in real-world scenes. To do this, I experimented "
    "with three different approaches: a custom Convolutional Neural Network (CNN) built from scratch, a transfer "
    "learning model using ResNet50, and a real-time object detection model using YOLO. We wrapped the final successful "
    "models into a Streamlit web interface so anyone can test it interactively."
)

pdf.chapter_title('2. Dataset Overview')
pdf.chapter_body(
    "I started by inspecting the dataset, which consists of real-world images of birds and drones. It was crucial "
    "to see what I was working with. The pictures have a lot of variance-different lighting, completely different backgrounds "
    "(clear skies vs. cloudy or tree-lined), and huge differences in scaling depending on how far away the object is.\n\n"
    "Interestingly, the dataset was pretty well-balanced right out of the box. I counted 1,414 bird images and 1,248 drone images. "
    "This balance saved me from having to implement severe oversampling techniques, meaning the model wouldn't naturally bias "
    "itself toward one class."
)

pdf.chapter_title('3. Data Preprocessing and Augmentation')
pdf.chapter_body(
    "Deep learning models are only as good as the data you feed them, so I had to clean things up. For the validation and test sets, "
    "I resized everything to a fixed tensor dimension so the neural networks wouldn't crash due to shape mismatches.\n\n"
    "For the training set, I applied several data augmentation techniques. I added random flipping, zooming, slight rotations, and "
    "minor brightness tweaks. This artificially expands the dataset and prevents the model from just memorizing the training data. "
    "If the model only sees perfectly centered, upright drones, it won't know what to do with a tilted one. Augmentation helps fix that."
)

pdf.chapter_title('4. Model Architectures & Training Processing')
pdf.chapter_body(
    "Custom CNN:\n"
    "I wanted to build a baseline model first. My custom CNN architecture was relatively straightforward but effective. I stacked three "
    "convolutional layers, gradually increasing the filters from 32 to 128. I started small to catch simple edges and expanded later layers "
    "to catch complex shapes like wings or propellers. I threw in batch normalization, ReLU activation, and max-pooling layers to keep "
    "the learning stable and reduce computational load. Finally, I used adaptive average pooling and some fully connected layers with dropout "
    "to combat overfitting. After training, it gave me an initial testing accuracy of roughly 87.44%. It handled the basics well but struggled "
    "with trickier, distant objects.\n\n"
    "ResNet50 (Transfer Learning):\n"
    "Next, I moved on to transfer learning to see if I could boost performance. I loaded up ResNet50, keeping its pre-trained ImageNet weights, "
    "but I stripped off the final fully-connected layer and replaced it with a simple two-class output (Bird vs. Drone). After hyperparameter tuning-"
    "adjusting the learning rate, batch sizes, and running several epochs-the model learned rapidly. The results were fantastic. Because ResNet is so "
    "deep, it picked up on subtle features my custom CNN missed. It reached a staggering 99.07% accuracy.\n\n"
    "YOLOv8 Object Detection:\n"
    "Classification is great, but practical surveillance requires knowing where the object is. For that, I trained a YOLO model on a custom dataset "
    "annotated with bounding boxes. I fed it the images and tweaked parameters like epoch counts and input sizing. YOLO learned to simultaneously "
    "classify the object and predict its exact pixel coordinates. It outputted automated graphs tracking loss and mean Average Precision (mAP) over "
    "the training loop."
)

pdf.chapter_title('5. Performance Comparison')
pdf.chapter_body(
    "Once all models were trained, I lined up their testing metrics:\n\n"
    "- Custom CNN: Achieved around 87.44% accuracy with precision and recall floating around 0.87. It's a solid, lightweight baseline but lacks spatial depth.\n"
    "- ResNet50: The heavy hitter. It maxed out at 99.07% accuracy, with an F1 score of roughly 0.99. The transfer learning practically eliminated misclassifications.\n"
    "- YOLOv8: Scored a precision of 0.833 and a recall of 0.768, landing at an mAP50 of 0.807. While its pure classification accuracy is lower than ResNet50, "
    "it does something ResNet can't: it locates the objects in real-time, making it invaluable for live video feeds."
)

pdf.chapter_title('6. Streamlit Dashboard Deployment & Conclusion')
pdf.chapter_body(
    "To make the project usable, I tied the final weights into a Python backend. I wrote a Streamlit app where users can just drag and drop a sky image. "
    "The dashboard processes the image through both the CNN and ResNet models to generate probability class scores. Beneath that, it runs the YOLO "
    "weights to render a visual output, literally drawing the bounding box and label right on the user's uploaded picture.\n\n"
    "Conclusion:\n"
    "This project successfully demonstrated how deep learning solves real-world aerial tracking problems. While starting from scratch with a custom "
    "CNN yields decent results, utilizing pre-trained networks like ResNet50 provides near-perfect classification stability. However, for active "
    "security or tracking applications, YOLO remains the most practical tool despite a slight drop in accuracy, simply because real-time localization "
    "is non-negotiable."
)

pdf.output('Labmentix_Project_Report_NikhilKumar.pdf')
print("Successfully generated files: Labmentix_Presentation_NikhilKumar.pptx, Labmentix_Project_Report_NikhilKumar.pdf")
