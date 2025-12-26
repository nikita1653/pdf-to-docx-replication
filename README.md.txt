PDF to DOCX Replication using Python

This project recreates a structured legal PDF document into a Microsoft Word (.docx) file using Python, ensuring that the layout, table structure, spacing, headings, and content closely match the original PDF.

Objective
The objective of this assignment is to manually replicate the provided PDF document into an MS Word document using Python, without relying on automatic PDF-to-DOC conversion tools. The focus is on accurately reproducing the document structure, table layout and merged cells, headings and text hierarchy, spacing and alignment, and overall readability.

Technologies Used
Python 3.x and python-docx.

Approach
The PDF layout was manually analysed to understand its structure, sections, headings, and table formatting. The document was identified as consisting of centered headers followed by a single main table with multiple merged rows and columns. The structure was recreated using the python-docx library by adding centered headings with appropriate spacing, creating a table with merged cells to match the PDF layout, applying bold formatting only where required, and maintaining consistent spacing between rows. A fixed table layout and column width control were used to achieve better visual similarity with the original PDF, and all placeholders were preserved exactly as they appear in the source document.

How to Run
Install the required dependency using pip install -r requirements.txt, then run the script using python app.py.

Output
Running the script generates a file named Form_A_Mediation_Application.docx, which closely matches the structure, formatting, and content of the original PDF.

Notes
Exact pixel-perfect matching between a PDF and a Word document is not feasible due to differences in rendering engines. However, the document structure, hierarchy, wording, and formatting are faithfully recreated. The solution prioritizes clarity, maintainability, and correctness over brittle layout hacks.

Author
Nikita Patkar