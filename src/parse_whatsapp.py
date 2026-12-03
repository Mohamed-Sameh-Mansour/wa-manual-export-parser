from datetime import datetime
import glob
import os
import re
import openpyxl
from openpyxl.styles import Alignment, Font, PatternFill
import pandas as pd

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
OUTPUT_EXCEL = os.path.join(BASE_DIR, "whatsapp_test_output.xlsx")

# ================= إعدادات الحساب =================
# كل الصيغ التي قد يظهر بها اسمك أو اسم الشركة في ملفات التصدير
OUR_NAMES = {"M O H A M E D", "You", "أنت"}
OUR_PHONE = "+20 10 92040571"
# =================================================

OUR_NAMES_LOWER = {name.strip().lower() for name in OUR_NAMES}
INVISIBLE_CHARS = re.compile(r"[\u200e\u200f\u202a-\u202e\u2066-\u2069\ufeff]")
ARABIC_DIGITS = str.maketrans("٠١٢٣٤٥٦٧٨٩", "0123456789")

MSG_PATTERN = re.compile(
    r"^\[?(\d{1,2}/\d{1,2}/\d{2,4}[،,]?\s+\d{1,2}:\d{2}(?::\d{2})?(?:\s*(?:[APap][Mm]|[صم]))?)\]?\s*(?:-|\])\s*([^:]+):\s*(.*)$"
)
SYS_PATTERN = re.compile(
    r"^\[?\d{1,2}/\d{1,2}/\d{2,4}[،,]?\s+\d{1,2}:\d{2}(?::\d{2})?(?:\s*(?:[APap][Mm]|[صم]))?\]?\s*(?:-|\])\s*"
)

# نمط استخراج أرقام الهواتف المصرية والدولية من داخل نص الرسائل
PHONE_IN_TEXT_PATTERN = re.compile(
    r"(?<!\d)(?:(?:\+|00)?20[\s\-]?)?0?1[0125](?:[\s\-]?\d){8}(?!\d)|(?<!\d)\+\d{1,3}[\s\-]?\(?\d{1,4}\)?(?:[\s\-]?\d{2,5}){2,4}(?!\d)"
)

DATE_FORMATS = [
    "%d/%m/%Y, %I:%M %p",
    "%m/%d/%Y, %I:%M %p",
    "%d/%m/%y, %I:%M %p",
    "%m/%d/%y, %I:%M %p",
    "%d/%m/%Y, %H:%M",
    "%m/%d/%Y, %H:%M",
    "%d/%m/%y, %H:%M",
    "%m/%d/%y, %H:%M",
    "%d/%m/%Y, %I:%M:%S %p",
    "%d/%m/%Y %I:%M %p",
    "%d/%m/%Y %H:%M",
]


def normalize_text(s: str) -> str:
  return INVISIBLE_CHARS.sub("", s).translate(ARABIC_DIGITS)


def digits_only(s: str) -> str:
  return re.sub(r"\D", "", s)


def is_our_sender(sender_name: str) -> bool:
  return sender_name.strip().lower() in OUR_NAMES_LOWER


def looks_like_phone(value: str) -> bool:
  cleaned = value.strip()
  d = digits_only(cleaned)
  return bool(re.fullmatch(r"[\+\d\s\-\(\)]{7,22}", cleaned)) and len(d) >= 7


def extract_phones_from_text(text: str, exclude_digits: str = "") -> list:
  """استخراج كل أرقام الهواتف من النص مع استبعاد رقم الشركة"""
  found = []
  seen_tails = set()
  for match in PHONE_IN_TEXT_PATTERN.finditer(text):
    raw_num = match.group(0).strip()
    d = digits_only(raw_num)
    if len(d) < 8 or len(d) > 15:
      continue
    tail = d[-10:]  # مقارنة آخر 10 أرقام لتوحيد الصيغة المحلية والدولية
    if exclude_digits and tail == exclude_digits[-10:]:
      continue
    if tail not in seen_tails:
      seen_tails.add(tail)
      found.append(raw_num)
  return found


def parse_timestamp(ts_str: str):
  clean_ts = ts_str.replace("\xa0", " ").replace("،", ",").strip()
  clean_ts = re.sub(r"\s*م$", " PM", clean_ts)
  clean_ts = re.sub(r"\s*ص$", " AM", clean_ts)
  for fmt in DATE_FORMATS:
    try:
      return datetime.strptime(clean_ts, fmt)
    except ValueError:
      continue
  return None


def parse_single_chat(file_path: str):
  messages = []
  with open(file_path, "r", encoding="utf-8") as f:
    for raw_line in f:
      line = normalize_text(raw_line).rstrip("\r\n")
      match = MSG_PATTERN.match(line)
      if match:
        ts_raw, sender, text = match.groups()
        messages.append({
            "timestamp_raw": ts_raw,
            "dt": parse_timestamp(ts_raw),
            "sender": sender.strip(),
            "text": text,
        })
      elif SYS_PATTERN.match(line):
        continue
      elif messages:
        messages[-1]["text"] += "\n" + line

  if not messages:
    return [], None

  senders = list(dict.fromkeys(m["sender"] for m in messages))
  # استبعاد أسماءنا (M O H A M E D / You / أنت) للحصول على الطرف الآخر
  customer_candidates = [s for s in senders if not is_our_sender(s)]
  customer_header = customer_candidates[0] if customer_candidates else "Unknown"

  our_digits = digits_only(OUR_PHONE)

  # البحث عن أي أرقام هواتف مكتوبة داخل رسائل العميل أولاً، ثم باقي المحادثة
  customer_text_phones = []
  all_chat_phones = []
  for m in messages:
    extracted = extract_phones_from_text(m["text"], exclude_digits=our_digits)
    m["extracted_phones"] = ", ".join(extracted)
    for p in extracted:
      if p not in all_chat_phones:
        all_chat_phones.append(p)
      if not is_our_sender(m["sender"]) and p not in customer_text_phones:
        customer_text_phones.append(p)

  # تحديد رقم العميل النهائي ومصدره
  if looks_like_phone(customer_header):
    customer_phone = customer_header
    phone_source = "Chat Header"
  elif customer_text_phones:
    customer_phone = customer_text_phones[0]
    phone_source = "Extracted from Customer Text (Regex)"
  elif all_chat_phones:
    customer_phone = all_chat_phones[0]
    phone_source = "Extracted from Chat Text (Regex)"
  else:
    customer_phone = customer_header
    phone_source = "Saved Name Only (No Phone in Text)"

  total_msgs = len(messages)
  rows = []
  customer_all_texts = []

  for i, msg in enumerate(messages):
    is_us = is_our_sender(msg["sender"])
    role = "Us (Company)" if is_us else "Customer"
    from_num = OUR_PHONE if is_us else customer_phone
    to_num = customer_phone if is_us else OUR_PHONE

    sent_str = (
        msg["dt"].strftime("%Y-%m-%d %H:%M:%S")
        if msg["dt"]
        else msg["timestamp_raw"]
    )
    if not is_us:
      customer_all_texts.append(f"[{sent_str}] {msg['text']}")

    reply_time_str = ""
    reply_delay_mins = ""
    if is_us:
      for j in range(i + 1, total_msgs):
        if not is_our_sender(messages[j]["sender"]):
          reply_time_str = (
              messages[j]["dt"].strftime("%Y-%m-%d %H:%M:%S")
              if messages[j]["dt"]
              else messages[j]["timestamp_raw"]
          )
          if msg["dt"] and messages[j]["dt"]:
            diff = (messages[j]["dt"] - msg["dt"]).total_seconds() / 60.0
            reply_delay_mins = round(diff, 2)
          break

    rows.append({
        "Source File": os.path.basename(file_path),
        "Customer Phone Number": customer_phone,
        "Customer Display Name": customer_header,
        "From (المرسل)": from_num,
        "To (المرسل إليه)": to_num,
        "Sender Role": role,
        "Total Chat Messages": total_msgs,
        "Message Text": msg["text"],
        "Phones in Message": msg["extracted_phones"],
        "Message Sent Time": sent_str,
        "Customer Reply Time": reply_time_str,
        "Reply Delay (Minutes)": reply_delay_mins,
    })

  us_count = sum(1 for m in messages if is_our_sender(m["sender"]))
  cust_count = total_msgs - us_count
  valid_delays = [
      r["Reply Delay (Minutes)"]
      for r in rows
      if r["Reply Delay (Minutes)"] != ""
  ]
  avg_delay = (
      round(sum(valid_delays) / len(valid_delays), 2) if valid_delays else ""
  )

  summary = {
      "Source File": os.path.basename(file_path),
      "Customer Phone Number": customer_phone,
      "Customer Display Name": customer_header,
      "Phone Source": phone_source,
      "All Mentioned Phones": ", ".join(all_chat_phones),
      "Total Messages": total_msgs,
      "Company Messages": us_count,
      "Customer Messages": cust_count,
      "First Message Time": rows[0]["Message Sent Time"],
      "Last Message Time": rows[-1]["Message Sent Time"],
      "Avg Customer Reply Time (Min)": avg_delay,
      "All Customer Messages (Combined)": "\n".join(customer_all_texts),
  }
  return rows, summary


def main():
  txt_files = sorted(glob.glob(os.path.join(BASE_DIR, "*.txt")))
  if not txt_files:
    print("لم يتم العثور على أي ملفات .txt في المجلد!")
    return

  all_rows = []
  all_summaries = []

  for fpath in txt_files:
    rows, summary = parse_single_chat(fpath)
    if rows:
      all_rows.extend(rows)
      all_summaries.append(summary)

  df_details = pd.DataFrame(all_rows)
  df_summary = pd.DataFrame(all_summaries)

  with pd.ExcelWriter(OUTPUT_EXCEL, engine="openpyxl") as writer:
    df_details.to_excel(writer, sheet_name="Messages_Timeline", index=False)
    df_summary.to_excel(writer, sheet_name="Customer_Summary", index=False)

    header_fill = PatternFill(
        start_color="1F4E78", end_color="1F4E78", fill_type="solid"
    )
    header_font = Font(color="FFFFFF", bold=True)

    ws_det = writer.sheets["Messages_Timeline"]
    widths_det = {
        "A": 18,
        "B": 22,
        "C": 22,
        "D": 22,
        "E": 22,
        "F": 16,
        "G": 16,
        "H": 55,
        "I": 22,
        "J": 22,
        "K": 22,
        "L": 18,
    }
    for col, w in widths_det.items():
      ws_det.column_dimensions[col].width = w
    for cell in ws_det[1]:
      cell.fill = header_fill
      cell.font = header_font
    for row in ws_det.iter_rows(min_row=2):
      for idx in [1, 3, 4, 8]:
        row[idx].number_format = "@"
      row[7].alignment = Alignment(wrap_text=True, vertical="top")

    ws_sum = writer.sheets["Customer_Summary"]
    widths_sum = {
        "A": 18,
        "B": 22,
        "C": 22,
        "D": 30,
        "E": 24,
        "F": 15,
        "G": 16,
        "H": 16,
        "I": 22,
        "J": 22,
        "K": 20,
        "L": 65,
    }
    for col, w in widths_sum.items():
      ws_sum.column_dimensions[col].width = w
    for cell in ws_sum[1]:
      cell.fill = header_fill
      cell.font = header_font
    for row in ws_sum.iter_rows(min_row=2):
      for idx in [1, 4]:
        row[idx].number_format = "@"
      row[11].alignment = Alignment(wrap_text=True, vertical="top")

  print(f"تمت معالجة {len(all_summaries)} محادثة بنجاح في: {OUTPUT_EXCEL}")


if __name__ == "__main__":
  main()