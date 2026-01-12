from flask import Flask, render_template, request, redirect, send_file, session, url_for
import csv, os, bcrypt, pandas as pd

app = Flask(__name__)
app.secret_key = "super_secret_key_123"

DATA_FILE = "expense.csv"
USER_FILE = "users.csv"
FIELDS = ["編號","項目日期","收支","金額","項目事由","備註"]

# -------------------- 使用者功能 --------------------
def init_users_file():
    if not os.path.exists(USER_FILE):
        with open(USER_FILE,"w",newline="",encoding="utf-8-sig") as f:
            writer = csv.writer(f)
            writer.writerow(["username","password","is_admin"])
            # 預設管理員 admin / 密碼 1234
            hashed = bcrypt.hashpw("1234".encode(), bcrypt.gensalt()).decode()
            writer.writerow(["admin", hashed, "1"])

def load_users():
    users = {}
    if os.path.exists(USER_FILE):
        with open(USER_FILE,newline="",encoding="utf-8-sig") as f:
            reader = csv.DictReader(f)
            for r in reader:
                users[r["username"]] = {
                    "password": r["password"],          # 字串
                    "is_admin": r["is_admin"]=="1"
                }
    return users

def save_all_users(users_dict):
    with open(USER_FILE,"w",newline="",encoding="utf-8-sig") as f:
        writer = csv.DictWriter(f,fieldnames=["username","password","is_admin"])
        writer.writeheader()
        for u,p in users_dict.items():
            writer.writerow({"username":u,"password":p["password"],"is_admin":int(p["is_admin"])})

# -------------------- 經費功能 --------------------
def init_data_file():
    if not os.path.exists(DATA_FILE):
        with open(DATA_FILE,"w",newline="",encoding="utf-8-sig") as f:
            writer = csv.writer(f)
            writer.writerow(FIELDS)

def load_data():
    data=[]
    if os.path.exists(DATA_FILE):
        with open(DATA_FILE,newline="",encoding="utf-8-sig") as f:
            reader = csv.DictReader(f)
            data = list(reader)
    return data

def save_all_data(data):
    with open(DATA_FILE,"w",newline="",encoding="utf-8-sig") as f:
        writer = csv.DictWriter(f,fieldnames=FIELDS)
        writer.writeheader()
        writer.writerows(data)

def get_next_id():
    data = load_data()
    if not data:
        return 1
    return max(int(r["編號"]) for r in data)+1

def login_required():
    return "username" in session

def admin_required():
    return session.get("is_admin",False)

# -------------------- 路由 --------------------
@app.route("/")
def index():
    data = load_data()
    income = expense = 0
    for r in data:
        amt = float(r["金額"])
        if r["收支"]=="收入":
            income+=amt
        else:
            expense+=amt
    return render_template("index.html",
        data=data,
        income=income,
        expense=expense,
        balance=income-expense,
        can_edit=login_required()
    )

@app.route("/login",methods=["GET","POST"])
def login():
    users = load_users()
    if request.method=="POST":
        username = request.form.get("username")
        password_input = request.form.get("password").encode()  # bytes
        if username in users:
            stored_hash = users[username]["password"].encode()   # bytes
            if bcrypt.checkpw(password_input, stored_hash):
                session["username"] = username
                session["is_admin"] = users[username]["is_admin"]
                return redirect(url_for("index"))
        return render_template("login.html",error="帳號或密碼錯誤")
    return render_template("login.html")

@app.route("/logout")
def logout():
    session.clear()
    return redirect(url_for("index"))

# ---------- 經費管理 ----------
@app.route("/add",methods=["POST"])
def add():
    if not login_required(): return redirect(url_for("login"))
    data = load_data()
    record = {
        "編號":get_next_id(),
        "項目日期":request.form["date"],
        "收支":request.form["type"],
        "金額":request.form["amount"],
        "項目事由":request.form["reason"],
        "備註":request.form["note"]
    }
    data.append(record)
    save_all_data(data)
    return redirect(url_for("index"))

@app.route("/edit/<int:rid>",methods=["POST"])
def edit(rid):
    if not login_required(): return redirect(url_for("login"))
    data = load_data()
    for r in data:
        if int(r["編號"])==rid:
            r["項目日期"]=request.form["date"]
            r["收支"]=request.form["type"]
            r["金額"]=request.form["amount"]
            r["項目事由"]=request.form["reason"]
            r["備註"]=request.form["note"]
            break
    save_all_data(data)
    return redirect(url_for("index"))

@app.route("/delete/<int:rid>")
def delete(rid):
    if not login_required(): return redirect(url_for("login"))
    data = load_data()
    data = [r for r in data if int(r["編號"])!=rid]
    save_all_data(data)
    return redirect(url_for("index"))

# ---------- Excel ----------
@app.route("/import",methods=["POST"])
def import_excel():
    if "username" not in session:
        return redirect(url_for("login"))

    file = request.files.get("excel")
    if not file:
        return "沒有選擇檔案"

    try:
        df = pd.read_excel(file)
        df.columns = [c.strip() for c in df.columns]

        required = ["項目日期", "收支", "金額", "項目事由", "備註"]
        for col in required:
            if col not in df.columns:
                return f"缺少欄位：{col}"

        # 清理資料
        df = df.dropna(how="all")
        df["金額"] = (
            df["金額"]
            .astype(str)
            .str.replace(",", "")
            .astype(float)
        )
        DATA_FILE = "expense.csv"   # ← 一定要和首頁讀的檔案一樣

        exist = os.path.exists(DATA_FILE)

        with open(DATA_FILE, "a", newline="", encoding="utf-8-sig") as f:
            writer = csv.DictWriter(
                f,
                fieldnames=["編號", "項目日期", "收支", "金額", "項目事由", "備註"]
            )

            if not exist:
                writer.writeheader()

            start_id = sum(1 for _ in open(DATA_FILE, encoding="utf-8-sig")) if exist else 1

            for i, row in df.iterrows():
                writer.writerow({
                    "編號": start_id + i,
                    "項目日期": row["項目日期"],
                    "收支": row["收支"],
                    "金額": row["金額"],
                    "項目事由": row["項目事由"],
                    "備註": row["備註"]
                })
            # 🔥 關鍵：寫完後一定導回首頁重新讀檔
        return redirect(url_for("index"))

    except Exception as e:
        return f"匯入失敗：{str(e)}"

@app.route("/export")
def export_excel():
    data = load_data()
    df = pd.DataFrame(data)
    out="expense_export.xlsx"
    df.to_excel(out,index=False)
    return send_file(out,as_attachment=True)

# ---------- 使用者管理 ----------
@app.route("/users")
def user_manage():
    if not login_required() or not admin_required(): return redirect(url_for("login"))
    users = load_users()
    return render_template("user_manage.html", users=users)

@app.route("/users/add",methods=["POST"])
def user_add():
    if not login_required() or not admin_required(): return redirect(url_for("login"))
    username = request.form["username"]
    password = request.form["password"]
    is_admin = request.form.get("is_admin")=="on"
    users = load_users()
    if username in users:
        return "帳號已存在"
    hashed = bcrypt.hashpw(password.encode(), bcrypt.gensalt()).decode()  # ✅ 正確
    users[username] = {"password":hashed,"is_admin":is_admin}
    save_all_users(users)
    return redirect(url_for("user_manage"))

@app.route("/users/delete/<username>")
def user_delete(username):
    if not login_required() or not admin_required(): return redirect(url_for("login"))
    users = load_users()
    if username in users:
        users.pop(username)
        save_all_users(users)
    return redirect(url_for("user_manage"))

# ---------- 主程式 ----------
if __name__=="__main__":
    init_data_file()
    init_users_file()
    app.run(debug=True)
