.PHONY: all slides notes clean
all: slides notes
slides:
	pdflatex -interaction=nonstopmode -halt-on-error presentation.tex
	pdflatex -interaction=nonstopmode -halt-on-error presentation.tex
notes:
	cd .. && pdflatex -interaction=nonstopmode -halt-on-error complete_math.tex
	cd .. && pdflatex -interaction=nonstopmode -halt-on-error complete_math.tex
clean:
	rm -f presentation.aux presentation.log presentation.nav presentation.out presentation.snm presentation.toc
	rm -f ../complete_math.aux ../complete_math.log ../complete_math.out ../complete_math.toc
