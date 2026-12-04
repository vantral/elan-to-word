# Elan-to-Word converter

Convert an ELAN `.eaf` file directly to Word. Name the annotation tiers
`transcription`, `gloss`, `translation` and `comment`, as in [example.eaf](example.eaf).
The converter reads time-aligned annotations and follows links from dependent tiers.
Annotations with no unambiguous transcription match are exported as separate segments.

## Run from the command line

```sh
python -m pip install -r requirements.txt
python converter.py example.eaf
```

Enter the document metadata when prompted. Run `python converter.py` and press Enter
at the file prompt to open `1.eaf` in the current directory. Use `-o output.docx`
to choose the output path.

## Run the web app

```sh
python -m flask_version.app
```

Open [localhost:5000](http://127.0.0.1:5000/), choose the EAF file, fill in the
document metadata and download the result. The **Get glosses** page accepts the Word
document and an optional JSON dictionary mapping abbreviations to definitions.

## Existing text exports

Both entry points still accept UTF-8 tab-delimited `.txt` exports such as
[example.txt](example.txt). In ELAN's export settings, select the two extra time
options together or leave both unchecked, as shown in [the settings screenshot](settings_example.png).
