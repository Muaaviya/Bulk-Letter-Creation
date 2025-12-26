
# Bulk Letter Creator

## Problem Statement:
To create a script that helps generate bulk formal(ideally) letters for administrations use. These are the letters that are given to others participent, contestent or to show appreciation. All of the have the same generic message, except the NAME of recipient.

## Working:
The script take two inputs, one is the generic letter in `.pdf` or `.docx` format and other is a text document with Names of recipients. 

The generic letter will either have a placeholder text to which the script will replace the names with(e.g. `{name}`) or append the names after certain keywork (e.g. `Dear`).

Then the script will generate a `.pdf` file that will contain the letters for each name.


## Tech Stack

**Client:** Flask

**Server:** Python Script

## Preview
<img width="1900" height="882" alt="image" src="https://github.com/user-attachments/assets/6ef241f2-d072-4964-bdde-057e0946b1be" />
<img width="1901" height="880" alt="image" src="https://github.com/user-attachments/assets/406c21f5-15d9-4ee8-aa0a-6671c9d533c8" />



## Run Locally

Make sure the file structure follows the same structure as repo.

Clone the project

```bash
  git clone https://link-to-project
```

Go to the project directory

```bash
  cd my-project
```

Install dependencies

```bash
  pip install flask docx fpdf tempfile argparse PyPDF2
```

Start the server

```bash
  python app.py
```

**Thank You.**
