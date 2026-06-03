# QBG KrutiDev/Legacy Hindi to Clean Unicode Hindi Converter

Black & gold UI with science-safe fixes for `Z = 38` and `s/p/d/f-block` notation.

## Render settings

Build Command:
```bash
python -m pip install --upgrade pip && python -m pip install -r requirements.txt
```

Start Command:
```bash
python -m gunicorn app:app --bind 0.0.0.0:$PORT --timeout 120
```

Use Auto-detect mode first. Use Force only when Hindi does not convert.
