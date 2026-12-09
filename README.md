# Naming the Harm: A privacy threat vocabulary for cypherpunks

A talk by Daniel Calderón and Máté Soós on applying the
[LINDDUN](https://linddun.org/) privacy threat modeling framework to crypto.

## Slides

- **[Devcon 8, Mumbai 2026](devcon-mumbai-2026-naming-the-harm.pdf)**
- **[Cypherpunk Summit, Berlin 2026](cypherpunk-summit-berlin-2026-naming-the-harm.pdf)**

## Source

The slides are written in LaTeX Beamer. `linddun-talk.tex` is the Devcon version;
the Cypherpunk Summit version is at commit `692b1a0`.

```sh
for svg in img/*.svg; do rsvg-convert -f pdf -o "${svg%.svg}.pdf" "$svg"; done
latexmk -pdf linddun-talk.tex
```
