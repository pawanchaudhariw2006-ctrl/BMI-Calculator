from flask import Flask, render_template, request
import os
from openpyxl import load_workbook, Workbook
from datetime import datetime

app = Flask(__name__)

# File name for your Excel lead database tracker
EXCEL_FILE = "leads.xlsx"

# Multi-lingual localization configuration lookup tables (supports EN, HI, MR)
LANG_DICT = {
    "en": {
        "title": "Ideal Weight Calculator",
        "lbl_name": "Name", "lbl_phone": "Mobile Number", "lbl_gender": "Gender",
        "lbl_height_ft": "Height (Feet.Inches)", "lbl_height_cm": "Height (CM)", "lbl_weight": "Weight (Kg)",
        "btn_calc": "Calculate", "lbl_yweight": "Your Weight", "lbl_iweight": "Ideal Weight",
        "lbl_category": "Category", "lbl_risks": "Potential Health Risks", "btn_wa": "WhatsApp for Details",
        "male": "Male", "female": "Female", "cm_msg": "Converts to CM automatically",
        "btn_back": "Check Another Profile"
    },
    "hi": {
        "title": "आदर्श वजन कैलकुलेटर",
        "lbl_name": "नाम (Name)", "lbl_phone": "मोबाइल नंबर", "lbl_gender": "लिंग",
        "lbl_height_ft": "Height (Feet.Inches)", "lbl_height_cm": "Height (CM)", "lbl_weight": "वजन (Kg)",
        "btn_calc": "Calculate", "lbl_yweight": "आपका वजन", "lbl_iweight": "आदर्श वजन",
        "lbl_category": "श्रेणी (Category)", "lbl_risks": "जोखिम (Risks)", "btn_wa": "अधिक जानकारी के लिए व्हाट्सएप करे",
        "male": "पुरुष", "female": "महिला", "cm_msg": "अपने आप CM में बदलेगा",
        "btn_back": "दूसरा प्रोफ़ाइल जांचें"
    },
    "mr": {
        "title": "आदर्श वजन कॅल्क्युलेटर",
        "lbl_name": "नाव (Name)", "lbl_phone": "मोबाईल नंबर", "lbl_gender": "लिंग",
        "lbl_height_ft": "उंची (Feet.Inches)", "lbl_height_cm": "उंची (CM)", "lbl_weight": "वजन (Kg)",
        "btn_calc": "मोजा (Calculate)", "lbl_yweight": "तुमचे वजन", "lbl_iweight": "आदर्श वजन",
        "lbl_category": "श्रेणी (Category)", "lbl_risks": "संभावित धोके (Risks)", "btn_wa": "अधिक माहितीसाठी व्हाट्सएप करा",
        "male": "पुरुष", "female": "महिला", "cm_msg": "आपोआप CM मध्ये बदलेल",
        "btn_back": "दुसरे प्रोफाईल तपासा"
    }
}

def log_to_excel(name, phone, gender, height_cm, weight, bmi, category):
    """
    Automated Excel Ledger Logging Module. 
    Appends historical records to the spreadsheet database sequentially.
    """
    headers = ["Timestamp", "Client Name", "Mobile Number", "Gender", "Height (CM)", "Weight (KG)", "BMI Score", "Classification Status"]
    
    # Initialize file matrix setup if missing inside project context
    if not os.path.exists(EXCEL_FILE):
        wb = Workbook()
        ws = wb.active
        ws.title = "Captured Leads"
        ws.append(headers)
        wb.save(EXCEL_FILE)
        
    wb = load_workbook(EXCEL_FILE)
    ws = wb.active
    
    timestamp = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    row_data = [timestamp, name, phone, gender, height_cm, weight, bmi, category]
    
    ws.append(row_data)
    wb.save(EXCEL_FILE)

def get_metrics_by_lang(bmi, lang):
    """
    Evaluates conditional logic structures based on World Health Organization target ranges
    and returns translated text payloads matching UI state criteria.
    """
    if bmi < 18.5:
        cats = {"en": "Underweight", "hi": "कम वजन (Underweight)", "mr": "कमी वजन (Underweight)"}
        risks = {"en": "Weakness, Low Immunity, Fatigue", "hi": "कमजोरी, थकान", "mr": "कमकुवतपणा, थकवा"}
    elif 18.5 <= bmi < 24.9:
        cats = {"en": "Normal Weight", "hi": "सामान्य (Normal)", "mr": "सामान्य (Normal)"}
        risks = {"en": "You are healthy! Maintain it.", "hi": "आप स्वस्थ हैं!", "mr": "तुम्ही निरोगी आहात!"}
    elif 24.9 <= bmi < 29.9:
        cats = {"en": "Overweight", "hi": "अधिक वजन (Overweight)", "mr": "जादा वजन (Overweight)"}
        risks = {"en": "Fatigue, Laziness, Risk of Blood Pressure", "hi": "सुस्ती,充혈, ब्लड प्रेशर की शुरुआत", "mr": "आळस, रक्तदाबाची सुरुवात"}
    else:
        cats = {"en": "Obesity", "hi": "मोटापा (Obesity)", "mr": "लठ्ठपणा (Obesity)"}
        risks = {"en": "Heart Disease, Diabetes, High BP, Joint Pain", "hi": "हृदय रोग, डायबिटीज, हाई बीपी, जोड़ों का दर्द", "mr": "हृदयविकार, मधुमेह, उच्च रक्तदाब, सांधेदुखी"}
        
    return cats.get(lang, cats["en"]), risks.get(lang, risks["en"])

@app.route("/", methods=["GET", "POST"])
def index():
    calculated = False
    results = {}
    
    # Check if a specific language is forced via GET request parameters
    selected_lang = request.args.get("lang", request.form.get("lang", "hi"))
    ui = LANG_DICT[selected_lang]
    
    inputs = {"name": "", "phone": "", "gender": ui["female"], "height_ft": "", "height_cm": "", "weight": ""}

    if request.method == "POST" and request.form.get("action") == "calculate":
        # Extract live user form parameters dynamically
        name = request.form.get("name", "")
        phone = request.form.get("phone", "").strip()
        gender = request.form.get("gender", "")
        height_cm = request.form.get("height_cm", "0")
        weight = request.form.get("weight", "0")

        # Remember inputs to re-populate the form context boxes seamlessly
        inputs = {
            "name": name, "phone": phone, "gender": gender,
            "height_ft": request.form.get("height_ft", ""), 
            "height_cm": height_cm, "weight": weight
        }

        w_val = float(weight) if weight else 0
        c_val = float(height_cm) if height_cm else 0

        if name and w_val > 0 and c_val > 0:
            # 1. Standard BMI Mathematical Calculation
            height_meters = c_val / 100
            bmi = round(w_val / (height_meters ** 2), 1)
            
            # 2. Perfect Middle-ground Ideal Weight formula targeting 21.5 BMI index marks
            ideal_weight = round((height_meters ** 2) * 21.5)
            
            # 3. Pull matching conditional data categories and risk matrices
            category, risks = get_metrics_by_lang(bmi, selected_lang)
            
            # 4. Save information record to Excel ledger spreadsheet file
            log_to_excel(name, phone, gender, c_val, w_val, bmi, category)
            
            # Dynamic Salutation Logic based on Gender selected
            salutation = "Sir"
            if gender in ["Female", "महिला", "स्त्री", "महिला (Female)"]:
                salutation = "Madam"
            
            # 5. Formulate dynamic text string with clean spacing before and after the signature block
            msg_template = (
                f"Namaste {salutation}! Stats:%0A%0A"
                f"👤 *Name:* {name}%0A"
                f"📱 *Mobile Number:* {phone}%0A"
                f"🧬 *Gender:* {gender}%0A"
                f"📏 *Height:* {height_cm} cm%0A"
                f"⚖️ *Your Weight:* {w_val} kg%0A"
                f"📊 *BMI:* {bmi}%0A"
                f"🚨 *Category:* {category}%0A%0A"
                f"⚠️ *Potential Health Risks:* {risks}%0A%0A"
                f"-------------------------%0A%0A"
                f"Thank you,%0A"
                f"Coach Yogita Chaudhari%0A"
                f"Call on this no. 927050042%0A"
                f"Whatsapp No. 9422039177"
            )
            
            # Add dynamic clean validation formatting routing to target client phone directly
            target_phone = phone if phone.startswith("91") else f"91{phone}"
            whatsapp_url = f"https://api.whatsapp.com/send?phone={target_phone}&text={msg_template}"

            results = {
                "weight": w_val, "ideal_weight": ideal_weight, "bmi": bmi,
                "category": category, "risks": risks, "whatsapp_url": whatsapp_url
            }
            calculated = True

    return render_template("index.html", calculated=calculated, results=results, ui=ui, lang=selected_lang, inputs=inputs)

if __name__ == "__main__":
    app.run(debug=True)