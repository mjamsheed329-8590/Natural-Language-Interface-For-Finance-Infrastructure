from flask import Flask, jsonify, render_template, request

from project import get_finance_snapshot, process_chat_message

app = Flask(__name__)


@app.route("/")
def home():
    snapshot = get_finance_snapshot()
    transactions = list(reversed(snapshot["transactions"][-5:]))
    return render_template("index.html", snapshot=snapshot, transactions=transactions)


@app.route("/api/chat", methods=["POST"])
def chat():
    payload = request.get_json(silent=True) or {}
    message = payload.get("message", "")
    result = process_chat_message(message)
    return jsonify(result)


if __name__ == "__main__":
    app.run(debug=True)
