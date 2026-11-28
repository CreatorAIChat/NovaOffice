# Language packs

NOVA OFFICE looks for `*.lng` files in:

- `<application>\lang\`
- `%APPDATA%\NovaOffice\lang\`

A `.lng` file is UTF-8 text:

```ini
code=es-ES
name=Spanish
native=Español
开始=Empezar
保存=Guardar
关于=Acerca de
```

Rules:

- `code`, `name`, `native` are required; `name` is the English name, `native` is the name shown in the language menu.
- Every other line is `Chinese UI string=translation`. The Chinese string is the key used by the app; missing keys fall back to English first, then Chinese, instead of showing blanks.
- Do not translate document content, file names or user input.
- Built-in: `zh-CN`, `en-US`, `zh-TW`, `ru-RU`, `ja-JP`, `ko-KR`, `de-DE`, `fr-FR`, `ar-SA`, `pt-BR`.
- Language selection is saved to `%APPDATA%\NovaOffice\language.txt`.
