# Paper presentation

- `presentation.pdf`: compiled Beamer deck, a cover slide credited to Aarush Ram Anandh plus five numbered content slides across nine PDF pages. Slide 4 has four successive views (architecture, planning task, learned planner, interpolation).
- `presentation.tex`: editable slide source.
- `../complete_math.tex` and `../complete_math.pdf`: lecturer notes with speaking cues, background, mathematical derivations, numerical examples, limitations, likely questions and source audit.
- `assets/paper-page-4.pdf`: the original paper's fourth page, included with a crop to preserve Figure 3 as vector artwork.

The five-slide structure and 18-minute speaking schedule follow `../slideplan.txt`. Reserve two minutes for questions. The notes distinguish reported facts, explanatory mathematical reconstructions, and proposed extensions. The paper does not fully specify an implementable architecture, so missing details are marked rather than attributed to the authors.

Build from this directory with a TeX Live installation providing Beamer, PGF/TikZ, Latin Modern and standard mathematics packages:

```sh
make all
```

Or build individually:

```sh
make slides
make notes
```

Each target runs `pdflatex` twice. `make clean` removes auxiliary files while retaining PDFs and sources. To compile the notes manually, run `pdflatex complete_math.tex` from the parent `AI_presentation` directory so the figure path resolves.

Validation: both documents compiled with `pdflatex -halt-on-error`, with no overfull boxes in the final build. The content slide views were rendered and inspected; reported results were checked against the supplied paper's Figure 4 and Table I. No navigation experiment or independent replication is claimed.
