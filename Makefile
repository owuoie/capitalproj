.PHONY: reports clean

reports:
	python generate_reports.py

clean:
	rm -rf reports/ __pycache__/
