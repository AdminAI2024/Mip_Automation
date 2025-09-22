from flask import Flask, request
import os

app = Flask(__name__)

@app.route('/mfa-code', methods=['POST'])
def receive_mfa_code():
    data = request.get_json()
    code = data.get("code", "")

    # Save to file for automation to pick up
    with open("mfa_code.txt", "w") as f:
        f.write(code)
    
    return {"status": "MFA code received"}, 200

if __name__ == '__main__':
    app.run(host='0.0.0.0', port=5050)
