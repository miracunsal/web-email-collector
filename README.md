# Exhibition Company Email Search

Çıktı Excel kolonları sadece:

- company
- emails

## Standart kullanım

```bash
python -m pip install -r requirements.txt
python fuar_company_email_search.py --url "https://www.foodistexpo.com/katilimci-listesi" --output company_emails_20.xlsx --max-companies 20
```

## Website olmayan firmalar için arama API ile kullanım

SerpAPI veya Brave Search API key verirsen, fuar detayında website olmayan firmaların adını internette arayıp resmi site adaylarını bulmaya çalışır.

SerpAPI:

```bash
python fuar_company_email_search.py --url "https://www.foodistexpo.com/katilimci-listesi" --output company_emails_20.xlsx --max-companies 20 --serpapi-key "API_KEY"
```

Brave:

```bash
python fuar_company_email_search.py --url "https://www.foodistexpo.com/katilimci-listesi" --output company_emails_20.xlsx --max-companies 20 --brave-key "API_KEY"
```

## Tüm liste

```bash
python fuar_company_email_search.py --url "https://www.foodistexpo.com/katilimci-listesi" --output company_emails.xlsx --max-pages 40
```

## Taranan sayfalar

Ana sayfa + aşağıdaki yollar:

- /contact
- /contact-us
- /iletisim
- /iletişim
- /hakkimizda
- /about
- /kurumsal

Ana sayfadaki iletişim/contact/hakkımızda/kurumsal linklerini de takip eder.

## Alınan mail türleri

Sadece şunlarla başlayan mailleri alır:

- bilgi@
- destek@
- support@
- info@
- sales@
- export@
- marketing@
- contact@
- iletisim@
