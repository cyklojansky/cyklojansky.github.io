import sys
import os
import pathlib
import shutil
import subprocess


def compile_tailwind():
    try:
        # Assuming that your Tailwind CSS file is `./src/tailwind.css`
        # and you want to output to `./build/tailwind.css`.
        command = "npx tailwindcss -i css/style.css -o build/style.css --minify"
        process = subprocess.Popen(command, shell=True, stdout=subprocess.PIPE)
        process.wait()
        print("Command executed successfully. Exit code:", process.returncode)
    except subprocess.CalledProcessError as e:
        print("An error occurred while executing the command. Error: ", e)


PAGES = {}


def read(path):
    return pathlib.Path(path).read_text(encoding="utf-8")


def with_partials(html):
    html = html.replace("<!--footer-->", read("src/partials/footer.html"))
    return html.replace("<!--consent-->", read("src/partials/consent.html"))


def build_pages():
    pathlib.Path("build/index.html").write_text(with_partials(read("src/index.html")), encoding="utf-8")
    for slug, (title, description) in PAGES.items():
        html = read("src/partials/legal.html")
        html = html.replace("{{content}}", read(f"src/pages/{slug}.html"))
        html = html.replace("{{title}}", title).replace("{{description}}", description).replace("{{slug}}", slug)
        out = pathlib.Path("build") / slug
        out.mkdir()
        (out / "index.html").write_text(with_partials(html), encoding="utf-8")


def main():

    # delete dir "build"
    shutil.rmtree("build", ignore_errors=True)

    # make dir "build"
    pathlib.Path("build").mkdir(parents=True, exist_ok=True)

    # copy files
    build_pages()
    shutil.copy("src/script.js", "build/script.js")
    shutil.copy("src/analytics.js", "build/analytics.js")
    shutil.copy("src/icons.svg", "build/icons.svg")
    shutil.copy("src/favicon.ico", "build/favicon.ico")

    # compile tailwind css
    compile_tailwind()

    # copy other files
    shutil.copytree("src/logos", "build/logos")
    shutil.copytree("src/assets", "build/assets")
    shutil.copytree("src/fonts", "build/fonts")
    shutil.copytree("src/download", "build/download")

    shutil.copy("src/products/seznam-náhradního-spotřebního-materiálu.zip", "build/download/seznam-náhradního-spotřebního-materiálu.zip")

    shutil.copytree("src/products/product-images", "build/product-images")

    shutil.copy("src/google2cc92aae4d3f90a0.html", "build/google2cc92aae4d3f90a0.html")
    shutil.copy("src/sitemap.xml", "build/sitemap.xml")
    shutil.copy("src/robots.txt", "build/robots.txt")

    shutil.copy("CNAME", "build/CNAME")



if __name__ == "__main__":
    main()
