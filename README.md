🇹🇷
SAP export (CSV/Excel/JSON) verilerini otomatik alıp tek pipeline’da birleştiren mini otomasyon aracı geliştirdim.

Config-driven yapı: ürün bazlı ideal cycle time ve reason code mapping’i config.json ile yönetip hardcode’u kaldırdım.

Veri doğrulama & temizleme: schema kontrolü, duplicate temizleme, boş değer standardizasyonu, negatif/uygunsuz kayıtları Exceptions listesine ayırma.

KPI hesaplamaları: OEE (A/P/Q), MTTR/MTBF, downtime Pareto (Top reasons) ve haftalık trendler.

Logging & audit trail: run_id, input file timestamp’leri, uyarılar/hatalar ve çalışma süresi ile izlenebilirlik sağladım.

Excel VBA orkestrasyonu: Excel UI üzerinden tek tuşla Python pipeline çalıştırma, sonuçları dashboard’a yazdırma (fail-safe yaklaşım).

IT kısıtlarına uyum: SAP GUI scripting’e bağımlı olmadan, standart rapor/export dosyaları üzerinden çalışacak şekilde tasarladım.

🇬🇧 
Built a mini automation toolkit that consolidates SAP export data (CSV/Excel/JSON) into a single processing pipeline.

Implemented a config-driven design (config.json) for product-specific ideal cycle times and reason-code standardization (no hardcoding).

Added data validation & cleaning: schema checks, duplicate removal, missing value normalization, and routing invalid records to an Exceptions report.

Delivered automated KPI calculations: OEE (A/P/Q), MTTR/MTBF, downtime Pareto analysis (Top reasons), and weekly trends.

Developed logging & auditability: run_id, input file timestamps, warnings/errors, and execution duration for traceability.

Used Excel VBA as an orchestrator: one-click execution of the Python pipeline and automatic dashboard refresh with fail-safe handling.

Designed to operate under IT restrictions (no SAP GUI scripting), relying on standardized exports and controlled data inputs.
