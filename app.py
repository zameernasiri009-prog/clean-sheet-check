import os
from flask import Flask

app = Flask(__name__)

@app.route("/")
def home():
    return "<h1>Working</h1><p>Render and browser are fine.</p>"

if __name__ == "__main__":
    port = int(os.environ.get("PORT", 10000))
    app.run(host="0.0.0.0", port=port)
