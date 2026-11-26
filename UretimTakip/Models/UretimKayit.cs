namespace UretimTakip.Models
{
    public class UretimKayit
    {
        public int Id { get; set; }
        public DateTime Tarih { get; set; }
        
        // Enerji Tüketimleri
        public decimal ElektrikTuketimi_KWH { get; set; }
        public decimal DogalgazTuketimi_SM3 { get; set; }
        public decimal DogalgazTuketimi_KWH { get; set; }
        
        // İşlenen Ürünler
        public decimal IslenenDomates_KG { get; set; }
        public decimal IslenenBiber_KG { get; set; }
        
        // Üretim Miktarları
        public decimal DomatestenUretim_KG { get; set; }
        public decimal BiberdenUretim_KG { get; set; }
        
        // Aseptik Üretim
        public decimal AseptikDomates_KG { get; set; }
        public decimal AseptikBiber_KG { get; set; }
        public decimal AseptikDomatestenUretim_KG { get; set; }
        public decimal AseptikBiberdenUretim_KG { get; set; }

        // Bölgeye ait (transferli) aseptik üretimler
        public decimal YeniciftlikDomatestenUretim_KG { get; set; }
        public decimal GonenDomatestenUretim_KG { get; set; }
        public decimal YeniciftlikBiberdenUretim_KG { get; set; }
        public decimal GonenBiberdenUretim_KG { get; set; }
        
        // Toplam
        public decimal ToplamImalat_KG { get; set; }
        
        // Maliyet Bilgileri
        public decimal DogalgazBirimMaliyet_SM3 { get; set; }
        public decimal DogalgazBirimMaliyet_TL { get; set; }
        public decimal ElektrikBirimMaliyet_KWH { get; set; }
        public decimal ElektrikMaliyet_TL { get; set; }
        // Elektrik birim maliyet (TL / KG) - explicit property for per-kg electricity cost
        public decimal ElektrikBirimMaliyet_TL { get; set; }
        
        // Randıman
        public decimal GercekDomatesRandimani { get; set; }
        public decimal GercekBiberRandimani { get; set; }
    }
}
