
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
  pip install -r requirements.txt
```

Start the server

```bash
  python app.py
```

## Configuration

| Variable | Purpose | Default |
|----------|---------|---------|
| `SECRET_KEY` | Flask session signing key for flash messages | random per process |
| `FLASK_DEBUG` | Set to `1` to enable Flask debug mode under `python app.py` | off |

Generate a secret key:

```bash
python -c "import secrets; print(secrets.token_hex(32))"
```

See `.env.example` for the variable names. Set the variables in your shell (they are not auto-loaded from `.env`).

## Testing

```bash
python -m unittest test_app.py
```

GitHub Actions runs the same suite on pushes to `development`/`main` and on pull requests (`.github/workflows/tests.yml`).

## Deploying to Vercel

Set `SECRET_KEY` explicitly in the Vercel project so flash sessions survive across instances/restarts:

```bash
vercel env add SECRET_KEY production
vercel --prod
```

`app.py` exposes the Flask `app` object as a module-level WSGI callable and `vercel.json` routes all requests to it, so no separate WSGI entrypoint is needed. Keep `FLASK_DEBUG` unset/`0` in production.

**Thank You.**
