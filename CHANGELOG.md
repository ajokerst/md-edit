# Changelog

## 1.0.0 - 2026-12-23 - First public version

Fixes in this version:

- A file that is not valid UTF-8 is no longer overwritten with replacement characters. You are warned when it opens and Save refuses to write over it.
- A change made a moment before New, Open or switching view is now noticed, so you are asked before it is discarded.
- Pressing Escape on a "restore unsaved work?" question no longer deletes the recovery copy.
- Markdown view now shows the file's own text until you edit it in Edit view.
- A link in a document can no longer start a program or script on your computer.
- Links and pictures that point to a network share are blocked.
- A Mermaid example shown inside another code block no longer shifts the diagram pictures in Word export.
- Word export no longer leaves temporary diagram images behind.
- The interface, HTML export and print use neutral greys with readable contrast.
