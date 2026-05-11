from pptx import Presentation
from pptx.util import Inches

# Create a presentation object
prs = Presentation()

# Define slides content
slides_content = [
    ("Chess AI using Minimax and Alpha-Beta Pruning", "Your Name\nDate"),
    ("Introduction", "Overview of chess and AI."),
    ("Game Tree Representation", "How chess positions can be represented as a tree."),
    ("Minimax Algorithm", "Overview of the Minimax algorithm and its principles."),
    ("Minimax Example", "Simple example of Minimax in a game tree."),
    ("Alpha-Beta Pruning", "Introduction to Alpha-Beta Pruning and its benefits."),
    ("Alpha-Beta Example", "Comparison of tree evaluation with and without pruning."),
    ("Heuristics in Chess", "Definition and importance of heuristics in AI."),
    ("Heuristics Used in Our Chess Game", "Specific heuristics implemented in our chess project."),
    ("Combining Heuristics with Minimax", "Integration of heuristics into the Minimax algorithm."),
    ("Performance Comparison", "Comparison of performance with and without heuristics."),
    ("Challenges and Limitations", "Challenges faced during the implementation."),
    ("Future Improvements", "Potential improvements and future work."),
    ("Conclusion", "Summary of key points."),
    ("Q&A", "Invite questions from the audience.")
]

# Create slides
for title, content in slides_content:
    slide = prs.slides.add_slide(prs.slide_layouts[1])  # Title and Content layout
    title_placeholder = slide.shapes.title
    content_placeholder = slide.placeholders[1]
    
    title_placeholder.text = title
    content_placeholder.text = content

# Save the presentation
prs.save("Chess_AI_Presentation.pptx")