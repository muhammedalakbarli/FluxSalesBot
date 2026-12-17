# Google Sheets Quraşdırma Təlimatı

## Addım 1 — Google Cloud Console

1. https://console.cloud.google.com/ → Yeni layihə yarat
2. Sol menyu → **APIs & Services** → **Enable APIs**
3. Axtarın: **Google Sheets API** → Enable
4. Axtarın: **Google Drive API** → Enable

## Addım 2 — Service Account Yarat

1. **APIs & Services** → **Credentials** → **Create Credentials** → **Service Account**
2. Ad verin (məs: `sales-bot`) → **Create and Continue** → **Done**
3. Yaradılan service account-a klikləyin
4. **Keys** tabı → **Add Key** → **Create new key** → **JSON**
5. Yüklənən faylı `credentials.json` adıyla bot qovluğuna kopyalayın

## Addım 3 — Google Sheets Hazırla

1. https://sheets.google.com → Yeni cədvəl yarat
2. Cədvəlin adını "Sifarişlər" qoyun
3. URL-dən Spreadsheet ID-ni götürün:
   ```
   https://docs.google.com/spreadsheets/d/BURADAN_KOPIALA/edit
   ```
4. `.env` faylında `SPREADSHEET_ID=...` sətrinə yapışdırın

## Addım 4 — Paylaşma

1. `credentials.json` faylını açın
2. `"client_email"` dəyərini kopyalayın (məs: `sales-bot@project.iam.gserviceaccount.com`)
3. Google Sheets-də sağ üst "Paylaş" → bu email-i **Redaktor** kimi əlavə edin

## Addım 5 — Kitabxanaları Yüklə

```bash
pip install -r requirements.txt
```

## Addım 6 — Test Et

```bash
python bot.py
```

Telegram-da bota sifariş ver. Sheets-də "Sifarişlər" vərəqini yoxla!

---

## Sheets Sütunları (Avtomatik yaranır)

| # | Tarix | Saat | Ad Soyad | Telefon | Məhsul | Rəng | Ölçü | Ünvan | Status | Telegram ID |
