from flask import Flask, request

app = Flask(__name__)

@app.route("/callback")
def callback():
    code = request.args.get("code")
    realm_id = request.args.get("realmId")
    state = request.args.get("state")
    return f"""
    <h2>Authorization received!</h2>
    <p>code = {code}</p>
    <p>realmId = {realm_id}</p>
    <p>state = {state}</p>
    """

if __name__ == "__main__":
    app.run(port=8080, debug=True)
