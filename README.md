# Automate Boring Office Tasks with ChatGPT and Python
Tired of spending hours on tedious office tasks? In this video, I'll show you how to use ChatGPT and Python to automate some of those boring tasks. We'll be looking at automating Outlook, creating PowerPoint presentations, generating charts from Excel data, and manipulating PDFs.
First up, we'll go over how to use ChatGPT and Python to automate tasks in Outlook like sending emails to a list of recipients pulled from an Excel file. Then we'll move on to using ChatGPT and Python to create slides and add text and images to them for PowerPoint presentations.
Next, we'll look at how to use ChatGPT and Python to create interactive charts based on data from an Excel file. And lastly, we'll cover how to use ChatGPT and Python to automate PDF tasks like merging multiple documents.
As a bonus, we'll also take a look at how to use ChatGPT to write emails for you so you don't have to.
Overall, this video will give you a good idea of how you can use ChatGPT and Python to automate some of those repetitive tasks that take up so much of your time.

## Updated November 2026
`04_Merge_PDF/merge_pdf.py` now uses **pypdf** instead of PyPDF2. PyPDF2 is no longer maintained and its `PdfMerger` class does not exist in pypdf, the library that replaced it. The script now creates a `PdfWriter`, appends the cover and the draft, writes the merged file and closes the writer. Install it with `pip install pypdf`. Tested with pypdf 7.2 on Python 3.12. The video still shows the PyPDF2 version.

## Live website with all the ChatGPT prompts
https://automate-office-chatgpt.streamlit.app/

## Video Tutorial
[![YouTube Video](https://img.youtube.com/vi/mCk4Rabkmjc/0.jpg)](https://youtu.be/mCk4Rabkmjc)

## Learn Excel Automation with Python
If this repo helped you, my [Excel Automation Course](https://pythonandvba.com/excel-automation-course/) teaches the full workflow from zero: Python for Excel users, xlwings, pandas and real projects.

Also check out my other [tools and templates](https://pythonandvba.com/solutions).

## Connect with Me
- **YouTube:** [CodingIsFun](https://youtube.com/c/CodingIsFun)
- **Website:** [PythonAndVBA](https://pythonandvba.com)
- **LinkedIn:** [Sven Bosau](https://www.linkedin.com/in/sven-bosau/)
- **Contact:** [Get in Touch](https://pythonandvba.com/contact)
## Support
If you find this project helpful, consider buying me a coffee. 

[![ko-fi](https://ko-fi.com/img/githubbutton_sm.svg)](https://pythonandvba.com/coffee-donation)
