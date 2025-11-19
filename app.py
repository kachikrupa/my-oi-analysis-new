from flask import Flask, render_template, jsonify
import json
import os

app = Flask(__name__)

# FIXED → Flask now reads the same folder run_live.py writes to
PROCESSED_DIR = r"C:\Users\91809\Daily Live data\processed"

@app.route("/")
def index():
    return render_template("index.html")

@app.route("/stocks")
def stocks():
    path = os.path.join(PROCESSED_DIR, "all_stocks.json")
    if os.path.exists(path):
        with open(path, "r", encoding="utf-8") as f:
            return jsonify(json.load(f))
    return jsonify({"all_stocks": []})

@app.route("/summary/<stock>")
def summary(stock):
    path = os.path.join(PROCESSED_DIR, f"{stock.upper()}.json")
    if os.path.exists(path):
        with open(path, "r", encoding="utf-8") as f:
            return jsonify(json.load(f))
    return jsonify({"historical": [], "live": []})

if __name__ == "__main__":
    print("Server: http://127.0.0.1:5000")
    app.run(debug=True, use_reloader=False)
