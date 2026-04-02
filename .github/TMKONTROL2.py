import requests
import pandas as pd
from datetime import datetime
import os
import smtplib
from email.mime.text import MIMEText
from email.mime.multipart import MIMEMultipart

# Kullanıcı bilgileri
USERNAME = 'ENESADMD'
PASSWORD = '4pj7tq6F_0000'

# CAS: TGT al
def get_tgt(username, password):
    tgt_url = 'https://cas.epias.com.tr/cas/v1/tickets?format=text'
    response = requests.post(
        tgt_url,
        data={'username': username, 'password': password},
        headers={'Content-Type': 'application/x-www-form-urlencoded'}
    )
    if response.status_code == 201:
        return response.text.strip()
    else:
        raise Exception(f"TGT alınamadı: {response.status_code} - {response.text}")

# CAS: ST al
def get_st(tgt, service='https://epys.epias.com.tr'):
    st_url = f'https://cas.epias.com.tr/cas/v1/tickets/{tgt}'
    response = requests.post(
        st_url,
        data={'service': service},
        headers={'Content-Type': 'application/x-www-form-urlencoded'}
    )
    if response.status_code == 200:
        return response.text.strip()
    else:
        raise Exception(f"ST alınamadı: {response.status_code} - {response.text}")

# Okunmayan sayaç verilerini çek
def fetch_unread_meter_data(st, tgt, date_str):
    url = 'https://epys.epias.com.tr/pre-reconciliation/v1/meter-data/approved-meter-data/list'

    headers = {
        'TGT': tgt,
        'ST': st,
        'Accept': 'application/json',
        'Content-Type': 'application/json',
        'User-Agent': 'Mozilla/5.0',
        'emms-channel-type': 'ui',
        'mockedOrganizationId': '573',
    }

    json_data = {
        'period': date_str,
        'version': date_str,
        'isLastVersion': False,
        'region': 'TR1',
        'isRetrospective': False,
        'meterReadingType': 'HOURLY',
        'readStatus': 'false',
        'usageType': '1',
        'meterIds': [],
        'page': {
            'number': 1,
            'size': 10000
        }
    }

    response = requests.post(url, headers=headers, json=json_data)

    if response.status_code == 200:
        return response.json()
    else:
        raise Exception(f"Veri alınamadı: {response.status_code} - {response.text}")

# Excel'e kaydet
def save_to_excel(items, filename):
    try:
        df = pd.DataFrame(items)
        if df.empty:
            print(f"Veri boş, Excel dosyası oluşturulmadı: {filename}")
            return
        df.to_excel(filename, index=False)
        print(f"Excel olarak kaydedildi: {filename}")
    except Exception as e:
        print(f"Excel'e kaydederken hata: {e}")

# Mail gönderme fonksiyonu
def send_email(subject, body, to_email):
    smtp_server = "smtp.gmail.com"
    smtp_port = 587

    from_email = os.environ.get("EMAIL_USER")
    password = os.environ.get("EMAIL_APP_PASSWORD")

    if not from_email or not password:
        raise Exception("EMAIL_USER ve EMAIL_APP_PASSWORD GitHub Secrets olarak ayarlanmalı!")

    msg = MIMEMultipart()
    msg["From"] = from_email
    msg["To"] = to_email
    msg["Subject"] = subject
    msg.attach(MIMEText(body, "plain"))

    server = smtplib.SMTP(smtp_server, smtp_port)
    server.starttls()
    server.login(from_email, password)
    server.send_message(msg)
    server.quit()

    print(f"Mail gönderildi: {to_email}")

# Ana akış
if __name__ == '__main__':
    try:
        today = datetime.now().strftime("%Y-%m-%d")
        date_str = f"{today}T00:00:00+03:00"

        print(f"Otomatik tarih kullanılıyor: {today}")
        print("Giriş yapılıyor ve veri çekiliyor, lütfen bekleyin...")

        tgt = get_tgt(USERNAME, PASSWORD)
        st = get_st(tgt)

        unread_data = fetch_unread_meter_data(st, tgt, date_str)

        items = unread_data.get("body", {}).get("content", {}).get("items", [])

        save_to_excel(items, filename=f"sayac_okunmayan_{today}.xlsx")

        tm_count = len(items)
        print("Toplam GDZ TM sayısı:", tm_count)

        subject = f"ADM TM Sayısı - {today}"
        body = f"Toplam ADM TM sayısı: {tm_count}"
        send_email(subject, body, "talep.tahmin@aydemenerji.com.tr")

        print("\nİşlem tamamlandı.")

    except Exception as e:
        print(f"Hata oluştu: {e}")
        raise
