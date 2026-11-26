using System.Globalization;
using Microsoft.Data.Sqlite;
using UretimTakip.Models;

namespace UretimTakip.Data
{
    public class DatabaseHelper
    {
        private readonly string _connectionString;

        public DatabaseHelper()
        {
            var databaseDirectory = Path.Combine(
                Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),
                "UretimTakip");
            Directory.CreateDirectory(databaseDirectory);

            var databasePath = Path.Combine(databaseDirectory, "UretimTakip.db");
            _connectionString = new SqliteConnectionStringBuilder
            {
                DataSource = databasePath
            }.ToString();

            using var connection = new SqliteConnection(_connectionString);
            connection.Open();
            using var command = connection.CreateCommand();
            command.CommandText = @"
                CREATE TABLE IF NOT EXISTS UretimKayitlari (
                    Id INTEGER PRIMARY KEY AUTOINCREMENT,
                    Tarih TEXT,
                    ElektrikTuketimi_KWH TEXT NOT NULL DEFAULT '0',
                    DogalgazTuketimi_SM3 TEXT NOT NULL DEFAULT '0',
                    DogalgazTuketimi_KWH TEXT NOT NULL DEFAULT '0',
                    IslenenDomates_KG TEXT NOT NULL DEFAULT '0',
                    IslenenBiber_KG TEXT NOT NULL DEFAULT '0',
                    DomatestenUretim_KG TEXT NOT NULL DEFAULT '0',
                    BiberdenUretim_KG TEXT NOT NULL DEFAULT '0',
                    AseptikDomates_KG TEXT NOT NULL DEFAULT '0',
                    AseptikBiber_KG TEXT NOT NULL DEFAULT '0',
                    AseptikDomatestenUretim_KG TEXT NOT NULL DEFAULT '0',
                    AseptikBiberdenUretim_KG TEXT NOT NULL DEFAULT '0',
                    YeniciftlikDomatestenUretim_KG TEXT NOT NULL DEFAULT '0',
                    GonenDomatestenUretim_KG TEXT NOT NULL DEFAULT '0',
                    YeniciftlikBiberdenUretim_KG TEXT NOT NULL DEFAULT '0',
                    GonenBiberdenUretim_KG TEXT NOT NULL DEFAULT '0',
                    ToplamImalat_KG TEXT NOT NULL DEFAULT '0',
                    DogalgazBirimMaliyet_SM3 TEXT NOT NULL DEFAULT '0',
                    DogalgazBirimMaliyet_TL TEXT NOT NULL DEFAULT '0',
                    ElektrikBirimMaliyet_TL TEXT NOT NULL DEFAULT '0',
                    ElektrikBirimMaliyet_KWH TEXT NOT NULL DEFAULT '0',
                    ElektrikMaliyet_TL TEXT NOT NULL DEFAULT '0',
                    GercekDomatesRandimani TEXT NOT NULL DEFAULT '0',
                    GercekBiberRandimani TEXT NOT NULL DEFAULT '0'
                );";
            command.ExecuteNonQuery();
        }

        public void KayitEkle(UretimKayit kayit)
        {
            const string sql = @"
                INSERT INTO UretimKayitlari (
                    Tarih, ElektrikTuketimi_KWH, DogalgazTuketimi_SM3, DogalgazTuketimi_KWH,
                    IslenenDomates_KG, IslenenBiber_KG, DomatestenUretim_KG, BiberdenUretim_KG,
                    AseptikDomates_KG, AseptikBiber_KG, AseptikDomatestenUretim_KG, AseptikBiberdenUretim_KG,
                    YeniciftlikDomatestenUretim_KG, GonenDomatestenUretim_KG, YeniciftlikBiberdenUretim_KG, GonenBiberdenUretim_KG,
                    ToplamImalat_KG, DogalgazBirimMaliyet_SM3, DogalgazBirimMaliyet_TL,
                    ElektrikBirimMaliyet_TL, ElektrikBirimMaliyet_KWH, ElektrikMaliyet_TL, GercekDomatesRandimani, GercekBiberRandimani
                ) VALUES (
                    @Tarih, @ElektrikTuketimi_KWH, @DogalgazTuketimi_SM3, @DogalgazTuketimi_KWH,
                    @IslenenDomates_KG, @IslenenBiber_KG, @DomatestenUretim_KG, @BiberdenUretim_KG,
                    @AseptikDomates_KG, @AseptikBiber_KG, @AseptikDomatestenUretim_KG, @AseptikBiberdenUretim_KG,
                    @YeniciftlikDomatestenUretim_KG, @GonenDomatestenUretim_KG, @YeniciftlikBiberdenUretim_KG, @GonenBiberdenUretim_KG,
                    @ToplamImalat_KG, @DogalgazBirimMaliyet_SM3, @DogalgazBirimMaliyet_TL,
                    @ElektrikBirimMaliyet_TL, @ElektrikBirimMaliyet_KWH, @ElektrikMaliyet_TL, @GercekDomatesRandimani, @GercekBiberRandimani
                );";

            using var connection = OpenConnection();
            using var command = connection.CreateCommand();
            command.CommandText = sql;
            AddCommonParameters(command, kayit);
            command.ExecuteNonQuery();
        }

        public List<UretimKayit> TumKayitlariGetir()
        {
            const string sql = "SELECT * FROM UretimKayitlari ORDER BY Tarih ASC";
            var kayitlar = new List<UretimKayit>();

            using var connection = OpenConnection();
            using var command = connection.CreateCommand();
            command.CommandText = sql;
            using var reader = command.ExecuteReader();

            while (reader.Read())
            {
                kayitlar.Add(MapKayit(reader));
            }

            return kayitlar;
        }

        public List<UretimKayit> TarihAraliginaGoreGetir(DateTime baslangic, DateTime bitis)
        {
            const string sql = @"
                SELECT * FROM UretimKayitlari
                WHERE Tarih BETWEEN @Baslangic AND @Bitis
                ORDER BY Tarih ASC";
            var kayitlar = new List<UretimKayit>();

            using var connection = OpenConnection();
            using var command = connection.CreateCommand();
            command.CommandText = sql;
            command.Parameters.AddWithValue("@Baslangic", FormatDate(baslangic));
            command.Parameters.AddWithValue("@Bitis", FormatDate(bitis));
            using var reader = command.ExecuteReader();

            while (reader.Read())
            {
                kayitlar.Add(MapKayit(reader));
            }

            return kayitlar;
        }

        public UretimKayit? TariheGoreGetir(DateTime tarih)
        {
            const string sql = "SELECT * FROM UretimKayitlari WHERE Tarih = @Tarih LIMIT 1";

            using var connection = OpenConnection();
            using var command = connection.CreateCommand();
            command.CommandText = sql;
            command.Parameters.AddWithValue("@Tarih", FormatDate(tarih));
            using var reader = command.ExecuteReader();
            return reader.Read() ? MapKayit(reader) : null;
        }

        public UretimKayit? IdyeGoreGetir(int id)
        {
            const string sql = "SELECT * FROM UretimKayitlari WHERE Id = @Id LIMIT 1";

            using var connection = OpenConnection();
            using var command = connection.CreateCommand();
            command.CommandText = sql;
            command.Parameters.AddWithValue("@Id", id);
            using var reader = command.ExecuteReader();
            return reader.Read() ? MapKayit(reader) : null;
        }

        public void KayitSil(int id)
        {
            const string sql = "DELETE FROM UretimKayitlari WHERE Id = @Id";

            using var connection = OpenConnection();
            using var command = connection.CreateCommand();
            command.CommandText = sql;
            command.Parameters.AddWithValue("@Id", id);
            command.ExecuteNonQuery();
        }

        public void KayitGuncelle(UretimKayit kayit)
        {
            const string sql = @"
                UPDATE UretimKayitlari SET
                    Tarih = @Tarih,
                    ElektrikTuketimi_KWH = @ElektrikTuketimi_KWH,
                    DogalgazTuketimi_SM3 = @DogalgazTuketimi_SM3,
                    DogalgazTuketimi_KWH = @DogalgazTuketimi_KWH,
                    IslenenDomates_KG = @IslenenDomates_KG,
                    IslenenBiber_KG = @IslenenBiber_KG,
                    DomatestenUretim_KG = @DomatestenUretim_KG,
                    BiberdenUretim_KG = @BiberdenUretim_KG,
                    AseptikDomates_KG = @AseptikDomates_KG,
                    AseptikBiber_KG = @AseptikBiber_KG,
                    AseptikDomatestenUretim_KG = @AseptikDomatestenUretim_KG,
                    AseptikBiberdenUretim_KG = @AseptikBiberdenUretim_KG,
                    YeniciftlikDomatestenUretim_KG = @YeniciftlikDomatestenUretim_KG,
                    GonenDomatestenUretim_KG = @GonenDomatestenUretim_KG,
                    YeniciftlikBiberdenUretim_KG = @YeniciftlikBiberdenUretim_KG,
                    GonenBiberdenUretim_KG = @GonenBiberdenUretim_KG,
                    ToplamImalat_KG = @ToplamImalat_KG,
                    DogalgazBirimMaliyet_SM3 = @DogalgazBirimMaliyet_SM3,
                    DogalgazBirimMaliyet_TL = @DogalgazBirimMaliyet_TL,
                    ElektrikBirimMaliyet_TL = @ElektrikBirimMaliyet_TL,
                    ElektrikBirimMaliyet_KWH = @ElektrikBirimMaliyet_KWH,
                    ElektrikMaliyet_TL = @ElektrikMaliyet_TL,
                    GercekDomatesRandimani = @GercekDomatesRandimani,
                    GercekBiberRandimani = @GercekBiberRandimani
                WHERE Id = @Id";

            using var connection = OpenConnection();
            using var command = connection.CreateCommand();
            command.CommandText = sql;
            AddCommonParameters(command, kayit);
            command.Parameters.AddWithValue("@Id", kayit.Id);
            command.ExecuteNonQuery();
        }

        public void TumKayitlariSil()
        {
            using var connection = OpenConnection();
            using var command = connection.CreateCommand();
            command.CommandText = "DELETE FROM UretimKayitlari";
            command.ExecuteNonQuery();
        }

        private SqliteConnection OpenConnection()
        {
            var connection = new SqliteConnection(_connectionString);
            connection.Open();
            return connection;
        }

        private static void AddCommonParameters(SqliteCommand command, UretimKayit kayit)
        {
            command.Parameters.AddWithValue(
                "@Tarih",
                kayit.Tarih == DateTime.MinValue ? DBNull.Value : FormatDate(kayit.Tarih));
            command.Parameters.AddWithValue("@ElektrikTuketimi_KWH", FormatDecimal(kayit.ElektrikTuketimi_KWH));
            command.Parameters.AddWithValue("@DogalgazTuketimi_SM3", FormatDecimal(kayit.DogalgazTuketimi_SM3));
            command.Parameters.AddWithValue("@DogalgazTuketimi_KWH", FormatDecimal(kayit.DogalgazTuketimi_KWH));
            command.Parameters.AddWithValue("@IslenenDomates_KG", FormatDecimal(kayit.IslenenDomates_KG));
            command.Parameters.AddWithValue("@IslenenBiber_KG", FormatDecimal(kayit.IslenenBiber_KG));
            command.Parameters.AddWithValue("@DomatestenUretim_KG", FormatDecimal(kayit.DomatestenUretim_KG));
            command.Parameters.AddWithValue("@BiberdenUretim_KG", FormatDecimal(kayit.BiberdenUretim_KG));
            command.Parameters.AddWithValue("@AseptikDomates_KG", FormatDecimal(kayit.AseptikDomates_KG));
            command.Parameters.AddWithValue("@AseptikBiber_KG", FormatDecimal(kayit.AseptikBiber_KG));
            command.Parameters.AddWithValue("@AseptikDomatestenUretim_KG", FormatDecimal(kayit.AseptikDomatestenUretim_KG));
            command.Parameters.AddWithValue("@AseptikBiberdenUretim_KG", FormatDecimal(kayit.AseptikBiberdenUretim_KG));
            command.Parameters.AddWithValue("@YeniciftlikDomatestenUretim_KG", FormatDecimal(kayit.YeniciftlikDomatestenUretim_KG));
            command.Parameters.AddWithValue("@GonenDomatestenUretim_KG", FormatDecimal(kayit.GonenDomatestenUretim_KG));
            command.Parameters.AddWithValue("@YeniciftlikBiberdenUretim_KG", FormatDecimal(kayit.YeniciftlikBiberdenUretim_KG));
            command.Parameters.AddWithValue("@GonenBiberdenUretim_KG", FormatDecimal(kayit.GonenBiberdenUretim_KG));
            command.Parameters.AddWithValue("@ToplamImalat_KG", FormatDecimal(kayit.ToplamImalat_KG));
            command.Parameters.AddWithValue("@DogalgazBirimMaliyet_SM3", FormatDecimal(kayit.DogalgazBirimMaliyet_SM3));
            command.Parameters.AddWithValue("@DogalgazBirimMaliyet_TL", FormatDecimal(kayit.DogalgazBirimMaliyet_TL));
            command.Parameters.AddWithValue("@ElektrikBirimMaliyet_TL", FormatDecimal(kayit.ElektrikBirimMaliyet_TL));
            command.Parameters.AddWithValue("@ElektrikBirimMaliyet_KWH", FormatDecimal(kayit.ElektrikBirimMaliyet_KWH));
            command.Parameters.AddWithValue("@ElektrikMaliyet_TL", FormatDecimal(kayit.ElektrikMaliyet_TL));
            command.Parameters.AddWithValue("@GercekDomatesRandimani", FormatDecimal(kayit.GercekDomatesRandimani));
            command.Parameters.AddWithValue("@GercekBiberRandimani", FormatDecimal(kayit.GercekBiberRandimani));
        }

        private static UretimKayit MapKayit(SqliteDataReader reader)
        {
            return new UretimKayit
            {
                Id = reader.GetInt32(reader.GetOrdinal("Id")),
                Tarih = reader.IsDBNull(reader.GetOrdinal("Tarih"))
                    ? DateTime.MinValue
                    : DateTime.Parse(reader.GetString(reader.GetOrdinal("Tarih")), CultureInfo.InvariantCulture),
                ElektrikTuketimi_KWH = GetDecimalSafe(reader, "ElektrikTuketimi_KWH"),
                DogalgazTuketimi_SM3 = GetDecimalSafe(reader, "DogalgazTuketimi_SM3"),
                DogalgazTuketimi_KWH = GetDecimalSafe(reader, "DogalgazTuketimi_KWH"),
                IslenenDomates_KG = GetDecimalSafe(reader, "IslenenDomates_KG"),
                IslenenBiber_KG = GetDecimalSafe(reader, "IslenenBiber_KG"),
                DomatestenUretim_KG = GetDecimalSafe(reader, "DomatestenUretim_KG"),
                BiberdenUretim_KG = GetDecimalSafe(reader, "BiberdenUretim_KG"),
                AseptikDomates_KG = GetDecimalSafe(reader, "AseptikDomates_KG"),
                AseptikBiber_KG = GetDecimalSafe(reader, "AseptikBiber_KG"),
                AseptikDomatestenUretim_KG = GetDecimalSafe(reader, "AseptikDomatestenUretim_KG"),
                AseptikBiberdenUretim_KG = GetDecimalSafe(reader, "AseptikBiberdenUretim_KG"),
                YeniciftlikDomatestenUretim_KG = GetDecimalSafe(reader, "YeniciftlikDomatestenUretim_KG"),
                GonenDomatestenUretim_KG = GetDecimalSafe(reader, "GonenDomatestenUretim_KG"),
                YeniciftlikBiberdenUretim_KG = GetDecimalSafe(reader, "YeniciftlikBiberdenUretim_KG"),
                GonenBiberdenUretim_KG = GetDecimalSafe(reader, "GonenBiberdenUretim_KG"),
                ToplamImalat_KG = GetDecimalSafe(reader, "ToplamImalat_KG"),
                DogalgazBirimMaliyet_SM3 = GetDecimalSafe(reader, "DogalgazBirimMaliyet_SM3"),
                DogalgazBirimMaliyet_TL = GetDecimalSafe(reader, "DogalgazBirimMaliyet_TL"),
                ElektrikBirimMaliyet_TL = GetDecimalSafe(reader, "ElektrikBirimMaliyet_TL"),
                ElektrikBirimMaliyet_KWH = GetDecimalSafe(reader, "ElektrikBirimMaliyet_KWH"),
                ElektrikMaliyet_TL = GetDecimalSafe(reader, "ElektrikMaliyet_TL"),
                GercekDomatesRandimani = GetDecimalSafe(reader, "GercekDomatesRandimani"),
                GercekBiberRandimani = GetDecimalSafe(reader, "GercekBiberRandimani")
            };
        }

        private static decimal GetDecimalSafe(SqliteDataReader reader, string columnName)
        {
            var index = reader.GetOrdinal(columnName);
            if (reader.IsDBNull(index))
            {
                return 0m;
            }

            var value = Convert.ToString(reader.GetValue(index), CultureInfo.InvariantCulture);
            return decimal.Parse(value!, NumberStyles.Number, CultureInfo.InvariantCulture);
        }

        private static string FormatDate(DateTime date) =>
            date.ToString("yyyy-MM-dd", CultureInfo.InvariantCulture);

        private static string FormatDecimal(decimal value) =>
            value.ToString(CultureInfo.InvariantCulture);
    }
}
