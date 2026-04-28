import csv
from pathlib import Path

TRANSACTIONS_FILE = Path("transactions.csv")
CSV_HEADERS = ["type", "amount", "description"]
OPENING_BALANCE = 25000.0


def show_help():
    print("\nAvailable commands:")
    print("- help")
    print("- hello")
    print("- balance / check balance")
    print("- opening balance")
    print("- summary / overview")
    print("- transactions / history")
    print("- last transaction")
    print("- show status / status")
    print("- deposit")
    print("- withdraw")
    print("- exit\n")


def ensure_transactions_file():
    if not TRANSACTIONS_FILE.exists() or TRANSACTIONS_FILE.stat().st_size == 0:
        with TRANSACTIONS_FILE.open("w", newline="", encoding="utf-8") as file:
            writer = csv.DictWriter(file, fieldnames=CSV_HEADERS)
            writer.writeheader()
        return

    with TRANSACTIONS_FILE.open("r", encoding="utf-8", newline="") as file:
        first_line = file.readline().strip().lower()

    if first_line != ",".join(CSV_HEADERS):
        with TRANSACTIONS_FILE.open("r", encoding="utf-8", newline="") as file:
            legacy_rows = list(csv.reader(file))

        with TRANSACTIONS_FILE.open("w", newline="", encoding="utf-8") as file:
            writer = csv.DictWriter(file, fieldnames=CSV_HEADERS)
            writer.writeheader()
            for row in legacy_rows:
                if len(row) == 3:
                    writer.writerow(
                        {
                            "type": row[0].strip().lower(),
                            "amount": row[1].strip(),
                            "description": row[2].strip(),
                        }
                    )


def load_transactions():
    ensure_transactions_file()
    transactions = []

    with TRANSACTIONS_FILE.open("r", encoding="utf-8", newline="") as file:
        reader = csv.DictReader(file)
        for row in reader:
            try:
                amount = float(row["amount"])
            except (TypeError, ValueError):
                continue

            transactions.append(
                {
                    "type": row["type"].strip().lower(),
                    "amount": amount,
                    "description": row["description"].strip(),
                }
            )

    return transactions


def save_transaction(transaction_type, amount, description):
    ensure_transactions_file()
    with TRANSACTIONS_FILE.open("a", newline="", encoding="utf-8") as file:
        writer = csv.DictWriter(file, fieldnames=CSV_HEADERS)
        writer.writerow(
            {
                "type": transaction_type,
                "amount": f"{amount:.2f}",
                "description": description,
            }
        )


def calculate_balance(transactions):
    balance = OPENING_BALANCE
    for transaction in transactions:
        if transaction["type"] == "credit":
            balance += transaction["amount"]
        elif transaction["type"] == "debit":
            balance -= transaction["amount"]
    return balance


def matches_command(user_input, keywords):
    return any(keyword in user_input for keyword in keywords)


def format_currency(amount):
    return f"Rs. {amount:.2f}"


def get_finance_snapshot():
    transactions = load_transactions()
    balance = calculate_balance(transactions)
    credits = sum(item["amount"] for item in transactions if item["type"] == "credit")
    debits = sum(item["amount"] for item in transactions if item["type"] == "debit")
    return {
        "balance": balance,
        "opening_balance": OPENING_BALANCE,
        "status": "ACTIVE",
        "transactions": transactions,
        "total_credits": credits,
        "total_debits": debits,
    }


def process_chat_message(message):
    user_input = message.strip().lower()

    if not user_input:
        return {
            "reply": "Please enter a command. Type 'help' to see options.",
            "snapshot": get_finance_snapshot(),
        }

    snapshot = get_finance_snapshot()
    balance = snapshot["balance"]
    transactions = snapshot["transactions"]

    if matches_command(user_input, ["help"]):
        reply = (
            "Available commands: help, hello, balance, opening balance, summary, "
            "transactions, last transaction, show status, deposit 500, withdraw 300, exit"
        )
    elif matches_command(user_input, ["hello", "hi", "hey"]):
        reply = (
            "Hello. I can help with balance, status, summary, transaction history, "
            "deposits, and withdrawals."
        )
    elif matches_command(user_input, ["balance"]):
        if "opening" in user_input or "initial" in user_input or "starting" in user_input:
            reply = f"Your opening balance is {format_currency(snapshot['opening_balance'])}."
        else:
            reply = f"Your current balance is {format_currency(balance)}."
    elif matches_command(user_input, ["summary", "overview"]):
        reply = (
            f"Account summary:\n"
            f"Status: {snapshot['status']}\n"
            f"Opening balance: {format_currency(snapshot['opening_balance'])}\n"
            f"Current balance: {format_currency(snapshot['balance'])}\n"
            f"Total credits: {format_currency(snapshot['total_credits'])}\n"
            f"Total debits: {format_currency(snapshot['total_debits'])}\n"
            f"Transactions recorded: {len(snapshot['transactions'])}"
        )
    elif matches_command(user_input, ["last transaction", "recent transaction"]):
        if transactions:
            latest = transactions[-1]
            reply = (
                f"Last transaction: {format_currency(latest['amount'])} "
                f"{latest['type']} ({latest['description']})."
            )
        else:
            reply = "No transactions found."
    elif matches_command(user_input, ["transaction", "history"]):
        if transactions:
            recent = transactions[-5:]
            lines = [
                f"{format_currency(item['amount'])} {item['type']} ({item['description']})"
                for item in recent
            ]
            reply = "Recent transactions:\n" + "\n".join(lines)
        else:
            reply = "No transactions found."
    elif matches_command(user_input, ["status"]):
        reply = f"Your account status is {snapshot['status']}."
    elif matches_command(user_input, ["deposit"]):
        amount = extract_amount(user_input)
        if amount is None:
            reply = "Please enter a valid deposit command like 'deposit 500'."
        elif amount <= 0:
            reply = "Amount must be positive."
        else:
            save_transaction("credit", amount, "Deposit")
            snapshot = get_finance_snapshot()
            reply = (
                f"{format_currency(amount)} deposited successfully.\n"
                f"Updated balance: {format_currency(snapshot['balance'])}."
            )
    elif matches_command(user_input, ["withdraw"]):
        amount = extract_amount(user_input)
        if amount is None:
            reply = "Please enter a valid withdraw command like 'withdraw 300'."
        elif amount <= 0:
            reply = "Amount must be positive."
        elif amount > balance:
            reply = "Insufficient balance."
        else:
            save_transaction("debit", amount, "Withdrawal")
            snapshot = get_finance_snapshot()
            reply = (
                f"{format_currency(amount)} withdrawn successfully.\n"
                f"Remaining balance: {format_currency(snapshot['balance'])}."
            )
    elif matches_command(user_input, ["exit", "quit"]):
        reply = "Thank you for using Finance Chatbot."
    else:
        reply = "Sorry, I did not understand that. Type 'help' to see available commands."

    return {"reply": reply, "snapshot": snapshot}


def extract_amount(user_input):
    parts = user_input.replace(",", " ").split()
    for part in parts:
        try:
            return float(part)
        except ValueError:
            continue
    return None


def chatbot():
    transactions = load_transactions()
    balance = calculate_balance(transactions)

    print("Welcome to Smart Finance Chatbot")
    print("Type 'help' to begin.\n")

    while True:
        user_input = input(">> ").strip().lower()

        if not user_input:
            print("Please enter a command. Type 'help' to see options.")
        elif matches_command(user_input, ["help"]):
            show_help()
        elif matches_command(user_input, ["balance"]):
            print(f"Your current balance is {format_currency(balance)}")
        elif matches_command(user_input, ["transaction", "history"]):
            if transactions:
                print("Recent transactions:")
                for transaction in transactions[-5:]:
                    print(
                        f"{format_currency(transaction['amount'])} "
                        f"{transaction['type']} ({transaction['description']})"
                    )
            else:
                print("No transactions found.")
        elif matches_command(user_input, ["status"]):
            print("Your account status is ACTIVE.")
        elif matches_command(user_input, ["deposit"]):
            try:
                amount = float(input("Enter amount to deposit: Rs. ").strip())
            except ValueError:
                print("Invalid amount.")
                continue

            if amount <= 0:
                print("Amount must be positive.")
                continue

            balance += amount
            transaction = {
                "type": "credit",
                "amount": amount,
                "description": "Deposit",
            }
            transactions.append(transaction)
            save_transaction("credit", amount, "Deposit")
            print(f"{format_currency(amount)} deposited successfully.")
            print(f"Updated balance: {format_currency(balance)}")
        elif matches_command(user_input, ["withdraw"]):
            try:
                amount = float(input("Enter amount to withdraw: Rs. ").strip())
            except ValueError:
                print("Invalid amount.")
                continue

            if amount <= 0:
                print("Amount must be positive.")
            elif amount > balance:
                print("Insufficient balance.")
            else:
                balance -= amount
                transaction = {
                    "type": "debit",
                    "amount": amount,
                    "description": "Withdrawal",
                }
                transactions.append(transaction)
                save_transaction("debit", amount, "Withdrawal")
                print(f"{format_currency(amount)} withdrawn successfully.")
                print(f"Remaining balance: {format_currency(balance)}")
        elif matches_command(user_input, ["exit", "quit"]):
            print("Thank you for using Finance Chatbot.")
            break
        else:
            print("Sorry, I did not understand that.")
            print("Type 'help' to see available commands.")


if __name__ == "__main__":
    chatbot()
