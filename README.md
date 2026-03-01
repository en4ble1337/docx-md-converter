# docx2md

**Convert Word documents to Markdown. Locally. No cloud. No signup. No nonsense.**

A lightweight Python script that takes your `.docx` files and turns them into clean `.md` Markdown files. Everything runs on your machine. Your documents never leave your computer.

## What It Does

- Converts headings, bold, italic, and text formatting
- Handles numbered lists, bullet lists, and nested lists
- Converts tables to Markdown table syntax
- Extracts hyperlinks and preserves them as Markdown links
- Pulls out embedded images (optional)
- Handles block quotes
- Zero internet connection required

## What You Need

You only need two things:

1. **Python 3.8 or newer** (most computers already have this)
2. **One Python package** called `python-docx`

That's it. No frameworks, no servers, no Docker, no databases.

---

## Installation (Step by Step)

### 🐧 Linux / macOS

**Step 1: Check if Python is installed**

Open your Terminal and type:

```bash
python3 --version
```

You should see something like `Python 3.10.12`. If you see an error, install Python first:

```bash
# Ubuntu / Debian
sudo apt update && sudo apt install python3 python3-pip

# macOS (using Homebrew)
brew install python3
```

**Step 2: Download this project**

Pick ONE of these options:

**Option A: Clone with Git (recommended)**
```bash
git clone https://github.com/en4ble1337/docx-md-converter.git
cd docx-md-converter
```

**Option B: Download manually**
1. Click the green **"Code"** button on the GitHub page
2. Click **"Download ZIP"**
3. Unzip the folder
4. Open Terminal and navigate into the folder:
```bash
cd ~/Downloads/docx-md-converter-main
```

**Step 3: Install the dependency**

```bash
pip3 install -r requirements.txt
```

> **Note:** If you see a permissions error, try adding `--user` at the end:
> ```bash
> pip3 install -r requirements.txt --user
> ```

**Step 4: Verify it works**

```bash
python3 docx2md.py --help
```

You should see the help menu with usage instructions. You're ready to go!

---

### 🪟 Windows

**Step 1: Check if Python is installed**

Open **Command Prompt** (press `Win + R`, type `cmd`, press Enter) and type:

```cmd
python --version
```

If you see a version number like `Python 3.11.5`, skip to Step 2.

If you get an error or it opens the Microsoft Store, you need to install Python:

1. Go to [python.org/downloads](https://www.python.org/downloads/)
2. Click the big yellow **"Download Python"** button
3. Run the installer
4. **IMPORTANT:** Check the box that says **"Add Python to PATH"** at the bottom of the installer. This is the most common mistake people make. If you skip this, none of the commands below will work.
5. Click **"Install Now"**
6. Close and reopen Command Prompt

Verify it worked:
```cmd
python --version
```

**Step 2: Download this project**

**Option A: Clone with Git**

If you have Git installed:
```cmd
git clone https://github.com/en4ble1337/docx-md-converter.git
cd docx-md-converter
```

**Option B: Download manually**
1. Click the green **"Code"** button on the GitHub page
2. Click **"Download ZIP"**
3. Right click the ZIP file and select **"Extract All"**
4. Open Command Prompt and navigate to the folder:
```cmd
cd %USERPROFILE%\Downloads\docx-md-converter-main
```

**Step 3: Install the dependency**

```cmd
pip install -r requirements.txt
```

> **Note:** If `pip` is not recognized, try:
> ```cmd
> python -m pip install -r requirements.txt
> ```

**Step 4: Verify it works**

```cmd
python docx2md.py --help
```

You should see the help menu. You're all set!

---

## How to Use It

### Basic Conversion

Convert a Word document to Markdown (creates the `.md` file in the same folder):

```bash
# Linux / macOS
python3 docx2md.py myfile.docx

# Windows
python docx2md.py myfile.docx
```

This creates `myfile.md` right next to your original file.

### Choose Where to Save

```bash
python3 docx2md.py myfile.docx -o ~/Documents/converted.md
```

### Extract Embedded Images

If your Word doc has pictures inside it, you can pull those out too:

```bash
python3 docx2md.py myfile.docx --extract-images
```

This creates an `images/` folder next to your output file with all the extracted pictures.

### Combine Options

```bash
python3 docx2md.py report.docx -o ~/notes/report.md --extract-images
```

---

## Quick Reference

| What you want | Command |
|---|---|
| Convert a file | `python3 docx2md.py file.docx` |
| Save somewhere specific | `python3 docx2md.py file.docx -o output.md` |
| Also extract images | `python3 docx2md.py file.docx --extract-images` |
| See all options | `python3 docx2md.py --help` |

> **Windows users:** Replace `python3` with `python` in every command above.

---

## What Gets Converted

| Word Element | Markdown Output |
|---|---|
| Heading 1, 2, 3... | `# Heading`, `## Heading`, `### Heading` |
| **Bold text** | `**Bold text**` |
| *Italic text* | `*Italic text*` |
| Bulleted list | `- Item` |
| Numbered list | `1. Item` |
| Hyperlinks | `[text](url)` |
| Tables | Markdown table syntax |
| Block quotes | `> Quoted text` |
| Embedded images | Extracted to `images/` folder |

---

## Troubleshooting

### "python3 is not recognized" (Windows)

You probably didn't check "Add Python to PATH" during installation. The fastest fix:

1. Uninstall Python from Settings > Apps
2. Reinstall from [python.org](https://www.python.org/downloads/)
3. This time, **check "Add Python to PATH"** before clicking Install

### "No module named docx"

The dependency isn't installed. Run:

```bash
pip3 install python-docx
```

**Common gotcha:** The package name is `python-docx` (with a hyphen), NOT `docx`. There is a different, older package called `docx` that will not work. If you installed the wrong one:

```bash
pip3 uninstall docx
pip3 install python-docx
```

### "Permission denied" on Linux/macOS

Try adding `--user` to pip:

```bash
pip3 install python-docx --user
```

Or use a virtual environment:

```bash
python3 -m venv venv
source venv/bin/activate
pip install -r requirements.txt
python docx2md.py myfile.docx
```

### My table looks weird in Markdown

Markdown tables don't support merged cells or complex layouts. If your Word table has cells that span multiple rows or columns, the converter will do its best but the result may need a quick manual cleanup. Think of it like pouring a fancy shaped cake into a rectangular pan: the contents are all there, but the shape simplifies.

### Some formatting is missing

The converter handles the most common formatting. Very niche Word features like SmartArt, embedded charts, text boxes, and custom XML parts are not supported. These are rare in most documents but worth knowing about.

---

## Project Structure

```
docx-md-converter/
├── docx2md.py          # The converter script (this is all you need)
├── requirements.txt     # Python dependency list
├── .gitignore           # Git ignore rules
├── LICENSE              # MIT License
└── README.md            # This file
```

---

## How It Works (For the Curious)

A `.docx` file is actually a ZIP archive in disguise. Inside it, you'll find a bunch of XML files that describe every paragraph, heading, table, and formatting detail in the document.

This script uses the `python-docx` library to unpack that ZIP and walk through every element. For each element, it figures out what kind of thing it is (heading? list item? bold text?) and writes out the Markdown equivalent.

Think of it like a translator sitting between two languages. Word speaks XML, Markdown speaks plain text with some symbols. The script just listens to one and writes in the other.

---

## Contributing

Found a bug? Have an idea? Open an issue or submit a pull request. Contributions are welcome.

---

## License

MIT License. Use it however you want. See [LICENSE](LICENSE) for details.
