from flask import Flask, render_template, request, redirect, url_for, session

app = Flask(__name__)
app.secret_key = "secret123"


# ================== LOGIN PAGE ==================
@app.route("/")
def home():
    session.clear()
    return render_template("login.html")


# ================== LOGIN ==================
@app.route("/login", methods=["POST"])
def login():

    email = request.form.get("email")
    password = request.form.get("password")

    if email == "john@gmail.com" and password == "123@#$45":
        session['exam_submitted'] = False
        return redirect(url_for("instructions"))

    return "Invalid Login"


# ================== INSTRUCTIONS ==================
@app.route("/instructions")
def instructions():
    if session.get("exam_submitted"):
        return redirect("/result")
    if "exam_submitted" not in session:
        return redirect(url_for("home"))
    return render_template("instructions.html")


# ================== EXAM ==================
@app.route("/exam")
def exam():

    if session.get("exam_submitted"):
        return redirect("/result")

    return render_template("exam.html")


# ================== SUBMIT ==================
@app.route("/submit_exam")
def submit_exam():

    session['exam_submitted'] = True
    return redirect("/result")


# ================== RESULT ==================
@app.route("/result")
def result():
    return "Exam submitted successfully!"


# ================== RESET ==================
@app.route("/reset")
def reset():
    session.clear()
    return redirect("/")


# ================== NO CACHE ==================
@app.after_request
def add_header(response):
    response.headers["Cache-Control"] = "no-store, no-cache, must-revalidate, max-age=0"
    response.headers["Pragma"] = "no-cache"
    response.headers["Expires"] = "0"
    return response


if __name__ == "__main__":
    app.run(debug=True)