install:
	npm install
	pip install -r requirements.txt

generate:
	python3 cyklojansky.py

dev:
	npm run dev