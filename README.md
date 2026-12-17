# 🤖 AI Sales Bot — Azərbaycan MVP

Azərbaycan dilində işləyən, Excel/JSON məhsul kataloqlu Telegram satış botu.

## 📁 Fayl Strukturu

```
ai_sales_bot/
├── bot.py            ← Əsas bot kodu
├── products.xlsx     ← Məhsul kataloqu (Excel)
├── products.json     ← Məhsul kataloqu (JSON alternativ)
├── requirements.txt  ← Python asılılıqları
└── README.md
```

## ⚙️ Quraşdırma (3 addım)

### 1. Asılılıqları yüklə
```bash
pip install -r requirements.txt
```

### 2. Token-ləri əlavə et
Token-ləri koda yazmayın. `.env.example` faylını `.env` adı ilə kopyalayıb doldurun
(`.env` git-ə düşmür, bot onu `python-dotenv` ilə avtomatik oxuyur):
```bash
cp .env.example .env
```
```env
TELEGRAM_TOKEN=...      # @BotFather-dən al
ANTHROPIC_API_KEY=...   # console.anthropic.com
SPREADSHEET_ID=...      # SETUP_GOOGLE_SHEETS.md-ə bax
```

### 3. Botu işə sal
```bash
python bot.py
```

## 📊 Məhsul Kataloqu Necə Doldurulur?

`products.xlsx` faylında bu sütunlar olmalıdır:

| Sütun | Nümunə |
|-------|--------|
| Ad | Kişi Köynəyi |
| Kateqoriya | Geyim |
| Qiymət (AZN) | 45.00 |
| Rənglər | Ağ, Mavi, Qara |
| Ölçülər | S, M, L, XL |
| Stok | 50 |
| Təsvir | 100% pambıq... |

## 🤖 Bot Komandaları

| Komanda | İşlevi |
|---------|--------|
| `/start` | Botü başladır |
| `/reload` | Kataloqu yenidən yükləyir |
| `/clear` | Söhbət tarixçəsini silir |

## 🔄 OpenAI-a Keçid

`bot.py`-da şərhdən çıxarın:
```python
# ask_ai_openai funksiyasını aktivləşdirin
# OPENAI_API_KEY əlavə edin
```

## 🚀 Növbəti MVP Addımları

- [ ] Sifariş bazaya (SQLite) yazmaq
- [ ] Admin paneli (`/orders` komutu)
- [ ] Ödəniş inteqrasiyası (Stripe / lokal ödəniş)
- [ ] Şəkil göndərmək (məhsul fotoları)
- [ ] Webhook ilə server deploy
