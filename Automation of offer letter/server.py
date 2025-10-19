"""
Flask Wrapper for Offer Letter Automation
-----------------------------------------
This wraps your existing app.py logic into a web API endpoint so it can be triggered by Zapier.
"""

from flask import Flask, request, jsonify
import traceback
import app as offer_app  # import your existing offer letter automation script

app = Flask(__name__)

@app.route('/')
def home():
    return jsonify({
        "status": "running",
        "message": "Alpha OBS LLP Offer Letter Automation API is live 🚀"
    })


@app.route('/generate', methods=['POST'])
def generate_offer():
    """
    Trigger offer letter generation and upload via POST request.
    Expected JSON body: (optional, since your app reads Google Sheets)
    {
        "run_latest": true
    }
    """
    try:
        # Step 1: Authenticate with Google APIs
        sheets_service = offer_app.get_sheets_service()
        drive_service = offer_app.get_drive_service()

        if sheets_service is None:
            return jsonify({"status": "error", "message": "Google Sheets auth failed"}), 500

        # Step 2: Read sheet and get latest row
        df = offer_app.read_form_responses(sheets_service)
        latest_data = offer_app.get_latest_response(df)

        if not latest_data:
            return jsonify({"status": "error", "message": "No data found in sheet"}), 400

        # Step 3: Generate and upload offer letter
        offer_app.generate_offer_letter(latest_data, drive_service)

        return jsonify({
            "status": "success",
            "message": "Offer letter generated and uploaded successfully",
            "candidate": latest_data.get("Candidate Email", "Unknown"),
        })

    except Exception as e:
        print("❌ Error:", str(e))
        print(traceback.format_exc())
        return jsonify({
            "status": "error",
            "message": str(e),
            "traceback": traceback.format_exc()
        }), 500


if __name__ == '__main__':
    # Use 0.0.0.0 to allow Render/Cloud to expose it publicly
    app.run(host='0.0.0.0', port=10000)
