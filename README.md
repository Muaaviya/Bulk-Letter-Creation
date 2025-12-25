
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
<img width="1169" height="849" alt="image" src="https://github.com/user-attachments/assets/6660b30c-f366-4da5-abaa-8651d7e6a729" />
<img width="1234" height="852" alt="image" src="https://github.com/user-attachments/assets/345469e0-83e7-43cc-9174-062bd684d6f6" />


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
