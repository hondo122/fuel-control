import os,time,json,hmac,hashlib,io,threading
from urllib.parse import parse_qsl
from datetime import datetime
from zoneinfo import ZoneInfo
from decimal import Decimal
import psycopg,requests
from psycopg.rows import dict_row
from flask import Flask,request,jsonify,send_file
from openpyxl import Workbook
app=Flask(__name__)
tz=ZoneInfo(os.getenv("TZ_REPORT","Europe/Moscow"))
def db(): return psycopg.connect(os.environ["DATABASE_URL"],row_factory=dict_row)
def admin(): return int(os.environ["ADMIN_ID"])
def setup():
 with db() as c:
  c.execute("CREATE TABLE IF NOT EXISTS tanks(id serial PRIMARY KEY,name text NOT NULL,fuel text NOT NULL,cap bigint NOT NULL,amount bigint NOT NULL)")
  c.execute("CREATE TABLE IF NOT EXISTS users(id bigint PRIMARY KEY)")
  c.execute("CREATE TABLE IF NOT EXISTS ops(id bigserial PRIMARY KEY,tank integer REFERENCES tanks(id),delta bigint NOT NULL,person text NOT NULL,stamp timestamptz DEFAULT now(),comment text NOT NULL)")
  c.execute("CREATE TABLE IF NOT EXISTS reports(day date PRIMARY KEY)")
  c.execute("ALTER TABLE tanks ADD COLUMN IF NOT EXISTS station text NOT NULL DEFAULT 'simferopol'")
  c.execute("CREATE TABLE IF NOT EXISTS station_users(uid bigint,station text,PRIMARY KEY(uid,station))")
  c.execute("CREATE TABLE IF NOT EXISTS station_prices(station text PRIMARY KEY, price numeric(12,2) NOT NULL)")
STATIONS={"simferopol":"Симферополь","belogorsk":"Белогорск"}
def station():
 s=request.args.get("station","simferopol")
 if s not in STATIONS: raise ValueError("Неизвестная АЗС")
 return s
def access(uid):
 if uid==admin(): return list(STATIONS)
 with db() as c: return [r["station"] for r in c.execute("SELECT station FROM station_users WHERE uid=%s",(uid,)) if r["station"] in STATIONS]
def auth():
 p=dict(parse_qsl(request.headers.get("X-Telegram-Init",""),keep_blank_values=True))
 sig=p.pop("hash","")
 key=hmac.digest(b"WebAppData",os.environ["BOT_TOKEN"].strip().encode(),"sha256")
 expected=hmac.new(key,"\n".join(k+"="+v for k,v in sorted(p.items())).encode(),hashlib.sha256).hexdigest()
 if not sig: raise PermissionError("Telegram не передал данные авторизации. Запустите приложение через кнопку меню бота.")
 if not hmac.compare_digest(sig,expected):
  legacy={k:v for k,v in p.items() if k!="signature"}
  alternative=hmac.new(key,"\n".join(k+"="+v for k,v in sorted(legacy.items())).encode(),hashlib.sha256).hexdigest()
  if not hmac.compare_digest(sig,alternative): raise PermissionError("Подпись Telegram не совпадает. Проверьте BOT_TOKEN на сервере.")
 if not -60<=time.time()-int(p.get("auth_date","0"))<=86400: raise PermissionError("Срок авторизации Telegram истёк. Закройте приложение и запустите через меню бота.")
 u=json.loads(p["user"]); uid=int(u["id"])
 if not access(uid): raise PermissionError("Нет доступа. Ваш Telegram ID: "+str(uid))
 return uid," ".join(filter(None,[u.get("first_name"),u.get("last_name")])) or str(uid)
@app.errorhandler(PermissionError)
def denied(e): return jsonify(detail=str(e)),403
@app.errorhandler(ValueError)
def bad(e): return jsonify(detail=str(e)),400
@app.errorhandler(Exception)
def fail(e):
 app.logger.error("Request failed: %s",type(e).__name__)
 return jsonify(detail="Ошибка сервера. Проверьте настройки Railway."),500
def qty(v):
 try:
  n=Decimal(str(v))*1000
  if not n.is_finite() or n!=n.to_integral_value() or not 0<=n<=10**12: raise ValueError()
  return int(n)
 except Exception: raise ValueError("Некорректное количество")
def report(c,day,s):
 rows=c.execute("""SELECT t.id,t.name,t.fuel,t.amount-COALESCE(SUM(o.delta) FILTER (WHERE (o.stamp AT TIME ZONE %s)::date >= %s),0) AS start,
 COALESCE(SUM(o.delta) FILTER (WHERE (o.stamp AT TIME ZONE %s)::date=%s AND o.delta>0),0) AS inc,
 -COALESCE(SUM(o.delta) FILTER (WHERE (o.stamp AT TIME ZONE %s)::date=%s AND o.delta<0),0) AS out,
 t.amount-COALESCE(SUM(o.delta) FILTER (WHERE (o.stamp AT TIME ZONE %s)::date>%s),0) AS end FROM tanks t LEFT JOIN ops o ON o.tank=t.id WHERE t.station=%s GROUP BY t.id ORDER BY t.id""",(str(tz),day)*4+(s,)).fetchall()
 for r in rows:
  for k in ("start","inc","out","end"): r[k]=int(r[k])
 return rows
@app.get("/")
def home(): return send_file("index.html")
@app.get("/api/state")
def state():
 uid,_=auth()
 allowed=access(uid); s=station()
 if s not in allowed: s=allowed[0]
 with db() as c:
  tanks=c.execute("SELECT * FROM tanks WHERE station=%s ORDER BY id",(s,)).fetchall()
  ops=c.execute("SELECT o.*,t.name FROM ops o JOIN tanks t ON t.id=o.tank WHERE t.station=%s ORDER BY o.id DESC LIMIT 200",(s,)).fetchall()
  for o in ops: o["stamp"]=o["stamp"].astimezone(tz).isoformat()
  price=c.execute("SELECT price FROM station_prices WHERE station=%s",(s,)).fetchone()
  return jsonify(price=float(price["price"]) if price else 140,tanks=tanks,ops=ops,report=report(c,datetime.now(tz).date(),s),admin=uid==admin(),station=s,stations={k:STATIONS[k] for k in allowed})
@app.post("/api/price")
def set_price():
 uid,_=auth()
 if uid!=admin(): raise PermissionError("Только администратор")
 try:
  p=Decimal(str(request.json["price"]))
  if not p.is_finite() or not 0<p<=100000 or p!=p.quantize(Decimal("0.01")): raise ValueError()
 except Exception: raise ValueError("Введите корректную цену")
 with db() as c: c.execute("INSERT INTO station_prices(station,price) VALUES (%s,%s) ON CONFLICT(station) DO UPDATE SET price=EXCLUDED.price",(station(),p))
 return jsonify(ok=True)
@app.post("/api/tanks")
def tanks():
 uid,_=auth()
 if uid!=admin(): raise PermissionError("Только администратор")
 j=request.json; cap=qty(j["cap"]); amount=qty(j["amount"]); name=str(j["name"]).strip(); fuel=str(j["fuel"]).strip()
 if not name or not fuel or not cap or amount>cap: raise ValueError("Проверьте параметры ёмкости")
 with db() as c: c.execute("INSERT INTO tanks(name,fuel,cap,amount,station) VALUES (%s,%s,%s,%s,%s)",(name,fuel,cap,amount,station()))
 return jsonify(ok=True)
@app.post("/api/users")
def users():
 uid,_=auth()
 if uid!=admin(): raise PermissionError("Только администратор")
 j=request.json; target=int(j["id"])
 with db() as c:
  if j.get("remove"): c.execute("DELETE FROM station_users WHERE uid=%s AND station=%s",(target,station()))
  else: c.execute("INSERT INTO station_users VALUES (%s,%s) ON CONFLICT DO NOTHING",(target,station()))
 return jsonify(ok=True)
@app.post("/api/ops")
def ops():
 uid,person=auth(); s=station()
 if s not in access(uid): raise PermissionError("Нет доступа к АЗС")
 j=request.json; n=qty(j["qty"]); kind=int(j["kind"])
 if not n or kind not in (-1,1): raise ValueError("Проверьте количество")
 delta=n*kind
 with db() as c:
  t=c.execute("SELECT * FROM tanks WHERE id=%s AND station=%s FOR UPDATE",(int(j["tank"]),s)).fetchone()
  if not t or not 0<=t["amount"]+delta<=t["cap"]: raise ValueError("Недостаточно топлива или свободного места")
  c.execute("UPDATE tanks SET amount=amount+%s WHERE id=%s",(delta,t["id"]))
  c.execute("INSERT INTO ops(tank,delta,person,comment) VALUES (%s,%s,%s,%s)",(t["id"],delta,person,str(j.get("comment",""))[:2000]))
 return jsonify(ok=True)
@app.post("/api/ops/correct")
def correct_op():
 uid,person=auth(); s=station()
 if uid!=admin(): raise PermissionError("Только администратор")
 j=request.json; oid=int(j["id"])
 with db() as c:
  t=c.execute("SELECT t.* FROM tanks t JOIN ops o ON o.tank=t.id WHERE o.id=%s AND t.station=%s FOR UPDATE OF t",(oid,s)).fetchone()
  if not t: raise ValueError("Операция не найдена")
  o=c.execute("SELECT * FROM ops WHERE id=%s FOR UPDATE",(oid,)).fetchone()
  if not o: raise ValueError("Операция уже удалена")
  if str(o["delta"])!=str(j.get("old_delta")) or o["comment"]!=j.get("old_comment"): raise ValueError("Операция изменилась. Обновите историю.")
  deleting=j.get("delete") is True
  n=0 if deleting else qty(j["qty"])
  if not deleting and not n: raise ValueError("Введите количество больше нуля")
  delta=n*(1 if o["delta"]>0 else -1)
  change=delta-o["delta"]
  if not 0<=t["amount"]+change<=t["cap"]: raise ValueError("После исправления остаток выйдет за пределы ёмкости")
  c.execute("UPDATE tanks SET amount=amount+%s WHERE id=%s",(change,t["id"]))
  if deleting: c.execute("DELETE FROM ops WHERE id=%s",(oid,))
  else: c.execute("UPDATE ops SET delta=%s,comment=%s WHERE id=%s",(delta,str(j.get("comment",""))[:2000],oid))
 return jsonify(ok=True)
@app.get("/api/excel")
def excel():
 uid,_=auth(); s=station()
 if s not in access(uid): raise PermissionError("Нет доступа к АЗС")
 start=request.args.get("start") or "0001-01-01"; end=request.args.get("end") or "9999-12-31"
 if end=="9999": end="9999-12-31"
 start=datetime.fromisoformat(start).date(); end=datetime.fromisoformat(end).date()
 if start>end: raise ValueError("Начальная дата позже конечной")
 w=Workbook(); sheet=w.active; sheet.title="Операции"; sheet.append(["Дата","Ёмкость","Топливо","Изменение, л","Сотрудник","Комментарий"])
 with db() as c:
  for o in c.execute("SELECT o.*,t.name,t.fuel FROM ops o JOIN tanks t ON t.id=o.tank WHERE (o.stamp AT TIME ZONE %s)::date BETWEEN %s AND %s AND t.station=%s ORDER BY o.id",(str(tz),start,end,s)):
   sheet.append([o["stamp"].astimezone(tz).replace(tzinfo=None),o["name"],o["fuel"],o["delta"]/1000,o["person"],o["comment"]])
   for cell in sheet[sheet.max_row]:
    if isinstance(cell.value,str): cell.data_type="s"
 f=io.BytesIO(); w.save(f); f.seek(0)
 if request.args.get("delivery")=="telegram":
  filename=f"fuel_{s}_{start}_{end}.xlsx"
  try:
   response=requests.post("https://api.telegram.org/bot"+os.environ["BOT_TOKEN"].strip()+"/sendDocument",data={"chat_id":uid,"caption":f"Отчёт АЗС {STATIONS[s]}: {start:%d.%m.%Y} — {end:%d.%m.%Y}"},files={"document":(filename,f,"application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")},timeout=30)
   if not response.ok or not response.json().get("ok"): raise ValueError("Не удалось отправить отчёт. Откройте чат бота и нажмите /start.")
  except requests.RequestException: raise ValueError("Telegram недоступен. Повторите попытку.")
  return jsonify(ok=True)
 return send_file(f,download_name="fuel.xlsx",as_attachment=True,mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
def daily():
 while True:
  try:
   now=datetime.now(tz)
   if now.hour>=21:
    with db() as c:
     day=now.date()
     if c.execute("INSERT INTO reports VALUES (%s) ON CONFLICT DO NOTHING RETURNING day",(day,)).fetchone():
      msg="Отчёт "+str(day)+"\n"+"\n".join(STATIONS[s]+"\n"+"\n".join(f"{r['name']}: приход {r['inc']/1000} л, расход {r['out']/1000} л, остаток {r['end']/1000} л" for r in report(c,day,s)) for s in STATIONS)
      requests.post("https://api.telegram.org/bot"+os.environ["BOT_TOKEN"]+"/sendMessage",json={"chat_id":admin(),"text":msg[:4096]},timeout=15).raise_for_status()
  except Exception: app.logger.warning("Daily report failed")
  time.sleep(60)
if __name__=="__main__":
 setup()
 try:
  result=requests.get("https://api.telegram.org/bot"+os.environ["BOT_TOKEN"].strip()+"/getMe",timeout=10).json()
  app.logger.warning("Telegram token check: %s", "valid for @"+str(result["result"]["username"]) if result.get("ok") else "rejected, code "+str(result.get("error_code")))
 except Exception:
  app.logger.warning("Telegram token check: unavailable")
 threading.Thread(target=daily,daemon=True).start()
 app.run(host="0.0.0.0",port=int(os.getenv("PORT","8080")),threaded=True)
