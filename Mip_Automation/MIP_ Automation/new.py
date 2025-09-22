from flask import Flask, request, jsonify

app = Flask(__name__)

# The file where the passcode will be written.
PASSCODE_FILE = "passcode.txt"

@app.route('/submit_passcode', methods=['POST'])
def submit_passcode():
    data = request.get_json()
    if not data or "code" not in data:
        return jsonify({"error": "No passcode provided"}), 400

    passcode = data["code"]
    # Validate that it's a 6-digit number.
    if not (isinstance(passcode, str) and passcode.isdigit() and len(passcode) == 6):
        return jsonify({"error": "Invalid passcode. It must be a 6-digit number."}), 400

    try:
        with open(PASSCODE_FILE, "w") as f:
            f.write(passcode)
        return jsonify({"message": "Passcode saved successfully."}), 200
    except Exception as e:
        return jsonify({"error": str(e)}), 500

if __name__ == '__main__':
    # Run on a port (e.g. 5001) that is accessible externally (or via a tunnel like ngrok)
    app.run(debug=True, port=5001)
