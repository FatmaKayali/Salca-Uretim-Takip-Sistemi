# Salça Üretim Takip Sistemi

Windows için geliştirilmiş, günlük üretim ve enerji tüketimi kayıtlarını takip etmeye yönelik bir masaüstü uygulamasıdır.

## Özellikler

- Günlük domates, biber ve aseptik üretim kayıtlarını ekleme, düzenleme ve silme
- Elektrik ve doğalgaz tüketim bilgilerini takip etme
- Tarih aralığına göre kayıtları filtreleme
- Excel ve CSV dosyalarından veri içe aktarma ve kayıtları dışa aktarma
- Verileri yerel SQLite veritabanında saklama

## Gereksinimler

- Windows
- [.NET 8 SDK](https://dotnet.microsoft.com/download/dotnet/8.0)

## Çalıştırma

Depo klasöründe PowerShell veya Komut İstemi açıp şu komutları çalıştırın:

```powershell
dotnet restore .\UretimTakip.sln
dotnet run --project .\UretimTakip\UretimTakip.csproj
```

Uygulama ilk çalıştırmada veritabanını şu konumda oluşturur:

```text
%LOCALAPPDATA%\UretimTakip\UretimTakip.db
```

Veritabanı yerel bilgisayarda saklanır; proje deposuna eklenmez.
