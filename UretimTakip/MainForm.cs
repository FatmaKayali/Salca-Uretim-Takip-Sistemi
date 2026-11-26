using Microsoft.Data.Sqlite;
using UretimTakip.Data;
using UretimTakip.Models;
using System;
using System.Linq;
using System.Collections.Generic;
using System.IO;
using ClosedXML.Excel;
using ExcelDataReader;

namespace UretimTakip
{
    public partial class MainForm : Form
    {
        private readonly DatabaseHelper _db;
        private int? _seciliKayitId = null;

        // Form kontrolleri
        private DateTimePicker dtpTarih = null!;
        private TextBox txtIslenenDomates = null!;
        private TextBox txtIslenenBiber = null!;
        private TextBox txtDomatestenUretim = null!;
        private TextBox txtBiberdenUretim = null!;
        private TextBox txtAseptikDomates = null!;
        private TextBox txtAseptikBiber = null!;
        private TextBox txtAseptikDomatestenUretim = null!;
        private TextBox txtAseptikBiberdenUretim = null!;
        private DataGridView dgvKayitlar = null!;
        private DateTimePicker dtpFiltreBas = null!;
        private DateTimePicker dtpFiltreBit = null!;
        private Label lblToplamKG = null!;
        // Panning (fareyle sürükleyerek kaydırma) durumu
        private bool _isPanning = false;
        private Point _panStartPoint;
        private int _panStartFirstCol = 0;
        private int _panStartFirstRow = 0;
        private int _panStartHScroll = 0;

        // Trackpad yatay kaydŽñrmayŽñ desteklemek iÇõin özel DataGridView
        private sealed class TouchFriendlyDataGridView : DataGridView
        {
            private const int WM_MOUSEHWHEEL = 0x20E;
            private const int WHEEL_DELTA = 120;

            protected override void OnMouseWheel(MouseEventArgs e)
            {
                if (ModifierKeys.HasFlag(Keys.Shift))
                {
                    ScrollHorizontally(e.Delta);
                    return;
                }

                base.OnMouseWheel(e);
            }

            protected override void WndProc(ref Message m)
            {
                if (m.Msg == WM_MOUSEHWHEEL)
                {
                    int delta = (short)((m.WParam.ToInt64() >> 16) & 0xffff);
                    if (delta != 0)
                    {
                        ScrollHorizontally(delta);
                        return;
                    }
                }

                base.WndProc(ref m);
            }

            private void ScrollHorizontally(int delta)
            {
                if (Columns.Count == 0)
                    return;

                int visibleCount = Columns.Cast<DataGridViewColumn>().Count(c => c.Visible);
                if (visibleCount == 0)
                    return;

                int totalWidth = Columns.Cast<DataGridViewColumn>().Where(c => c.Visible).Sum(c => c.Width);
                int avgWidth = Math.Max(1, totalWidth / visibleCount);

                int notchCount = Math.Max(1, Math.Abs(delta) / WHEEL_DELTA);
                int direction = delta > 0 ? 1 : -1;
                int pixelDelta = direction * notchCount * avgWidth;

                int maxOffset = GetMaxHorizontalOffset();
                int newOffset = HorizontalScrollingOffset + pixelDelta;
                if (newOffset < 0) newOffset = 0;
                if (newOffset > maxOffset) newOffset = maxOffset;
                HorizontalScrollingOffset = newOffset;
            }

            private int GetMaxHorizontalOffset()
            {
                int totalWidth = Columns.Cast<DataGridViewColumn>()
                    .Where(c => c.Visible)
                    .Sum(c => c.Width);
                int viewportWidth = DisplayRectangle.Width;
                return Math.Max(0, totalWidth - viewportWidth);
            }
        }

        // Bölgesel transfer değerleri (form alanı yok, dialog ile girilir)
        private decimal _yeniciftlikDomatestenUretim = 0;
        private decimal _gonenDomatestenUretim = 0;
        private decimal _yeniciftlikBiberdenUretim = 0;
        private decimal _gonenBiberdenUretim = 0;

        // Doğalgaz aylık parametreleri
        private DateTime _dogalgazAylikBaslangic = DateTime.MinValue;
        private DateTime _dogalgazAylikBitis = DateTime.MinValue;
        private decimal _dogalgazDonusumKatsayisi = 0; // kWh per SM3
        private decimal _dogalgazBirimFiyat = 0; // TL/SM3 (user-facing: birim fiyatı SM3 başına giriniz)

        // Elektrik aylık parametreleri
        private DateTime _elektrikAylikBaslangic = DateTime.MinValue;
        private DateTime _elektrikAylikBitis = DateTime.MinValue;
        private decimal _elektrikBirimFiyat = 0; // TL/kWh

        public MainForm()
        {
            _db = new DatabaseHelper();
            InitializeComponent();

            try
            {
                KayitlariYukle();
            }
            catch (SqliteException ex)
            {
                MessageBox.Show(
                    "Yerel veritabanına erişilemedi.\n\nDetay: " + ex.Message,
                    "Veritabanı Bağlantı Hatası",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Error);
            }
            catch (Exception ex)
            {
                MessageBox.Show(
                    "Kayıtlar yüklenirken beklenmeyen bir hata oluştu: " + ex.Message,
                    "Uygulama Hatası",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Error);
            }
        }

        private void InitializeComponent()
        {
            this.Text = "Salça Üretim Takip Sistemi";
            this.Size = new Size(1400, 900);
            this.StartPosition = FormStartPosition.CenterScreen;
            this.BackColor = Color.FromArgb(240, 240, 240);
            this.WindowState = FormWindowState.Maximized;

            // Ana Panel
            var mainPanel = new TableLayoutPanel
            {
                Dock = DockStyle.Fill,
                ColumnCount = 1,
                RowCount = 3,
                Padding = new Padding(10)
            };
            mainPanel.RowStyles.Add(new RowStyle(SizeType.Absolute, 50));
            mainPanel.RowStyles.Add(new RowStyle(SizeType.Absolute, 200));
            mainPanel.RowStyles.Add(new RowStyle(SizeType.Percent, 100));

            // Başlık
            var lblBaslik = new Label
            {
                Text = "ÜRETİM TAKİP SİSTEMİ",
                Font = new Font("Segoe UI", 18, FontStyle.Bold),
                ForeColor = Color.FromArgb(0, 100, 0),
                Dock = DockStyle.Fill,
                TextAlign = ContentAlignment.MiddleCenter
            };
            mainPanel.Controls.Add(lblBaslik, 0, 0);

            // Veri Giriş Paneli
            var pnlGiris = CreateGirisPanel();
            mainPanel.Controls.Add(pnlGiris, 0, 1);

            // Liste Paneli
            var pnlListe = CreateListePanel();
            mainPanel.Controls.Add(pnlListe, 0, 2);

            this.Controls.Add(mainPanel);
        }

        private Panel CreateGirisPanel()
        {
            var pnl = new Panel
            {
                Dock = DockStyle.Fill,
                BorderStyle = BorderStyle.FixedSingle,
                BackColor = Color.White,
                Padding = new Padding(15)
            };

            var tblGiris = new TableLayoutPanel
            {
                Dock = DockStyle.Fill,
                ColumnCount = 8,
                RowCount = 4
            };

            // İlk 6 kolon için eşit genişlik, son 2 kolon buton alanı için
            for (int i = 0; i < 6; i++)
                tblGiris.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 14f));
            tblGiris.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 8f));  // Buton alanı
            tblGiris.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 8f));  // Buton alanı
            for (int i = 0; i < 4; i++)
                tblGiris.RowStyles.Add(new RowStyle(SizeType.Percent, 25));

            // Satır 1 - Tarih ve İşlenen Ürünler
            AddLabelAndControl(tblGiris, "Tarih:", dtpTarih = new DateTimePicker { Format = DateTimePickerFormat.Short, Dock = DockStyle.Fill }, 0, 0);
            AddLabelAndControl(tblGiris, "İşlenen Domates (KG):", txtIslenenDomates = CreateNumericTextBox(), 2, 0);
            AddLabelAndControl(tblGiris, "İşlenen Biber (KG):", txtIslenenBiber = CreateNumericTextBox(), 4, 0);

            // Satır 2 - Üretim
            AddLabelAndControl(tblGiris, "Domatesten Yapılan Üretim (KG):", txtDomatestenUretim = CreateNumericTextBox(), 0, 1);
            AddLabelAndControl(tblGiris, "Biberden Yapılan Üretim (KG):", txtBiberdenUretim = CreateNumericTextBox(), 2, 1);
            AddLabelAndControl(tblGiris, "Domatesten Yapılan Aseptik Domates (KG):", txtAseptikDomates = CreateNumericTextBox(), 4, 1);

            // Satır 3 - Aseptik
            AddLabelAndControl(tblGiris, "Biberden Yapılan Aseptik Biber (KG):", txtAseptikBiber = CreateNumericTextBox(), 0, 2);
            AddLabelAndControl(tblGiris, "Aseptik Domatesten Yapılan Üretim (KG):", txtAseptikDomatestenUretim = CreateNumericTextBox(), 2, 2);
            AddLabelAndControl(tblGiris, "Aseptik Biberden Yapılan Üretim (KG):", txtAseptikBiberdenUretim = CreateNumericTextBox(), 4, 2);

            // ToolTip oluştur
            var toolTip = new ToolTip();

            // Kaydet / Temizle butonları (sağ üst köşe)
            var btnKaydet = new Button
            {
                Text = "Kaydet",
                Size = new Size(120, 35),
                BackColor = Color.FromArgb(40, 167, 69),
                ForeColor = Color.White,
                FlatStyle = FlatStyle.Flat,
                Font = new Font("Segoe UI", 10, FontStyle.Bold)
            };
            btnKaydet.Click += BtnKaydet_Click;
            toolTip.SetToolTip(btnKaydet, "Girilen verileri veritabanına kaydeder");

            var btnTemizle = new Button
            {
                Text = "Temizle",
                Size = new Size(120, 35),
                BackColor = Color.FromArgb(23, 162, 184),
                ForeColor = Color.White,
                FlatStyle = FlatStyle.Flat,
                Font = new Font("Segoe UI", 10, FontStyle.Bold)
            };
            btnTemizle.Click += BtnTemizle_Click;
            toolTip.SetToolTip(btnTemizle, "Tüm giriş alanlarını temizler");

            pnl.Controls.Add(tblGiris);

            // Tüm işlem butonları - Yatay FlowLayoutPanel içinde (formun alt kısmında)
            var btnBolgeselTransfer = new Button
            {
                Text = "Transferden Yapılan Üretim Ekle",
                Size = new Size(280, 35),
                BackColor = Color.FromArgb(255, 140, 0),
                ForeColor = Color.White,
                FlatStyle = FlatStyle.Flat,
                Font = new Font("Segoe UI", 10, FontStyle.Bold),
                Anchor = AnchorStyles.Top | AnchorStyles.Right
            };
            btnBolgeselTransfer.Click += BtnBolgeselTransfer_Click;
            toolTip.SetToolTip(btnBolgeselTransfer, "Yeniçiftlik veya Gönen'den gelen transferleri ekle");

            pnl.Controls.Add(btnBolgeselTransfer);
            btnBolgeselTransfer.BringToFront();

            // Günlük Doğalgaz Girişi Butonu - Sağ üst köşe (Transfer butonunun altında)
            var btnDogalgazGunluk = new Button
            {
                Text = "Doğalgaz Tüketim Ekle",
                Size = new Size(280, 35),
                BackColor = Color.FromArgb(0, 123, 255),
                ForeColor = Color.White,
                FlatStyle = FlatStyle.Flat,
                Font = new Font("Segoe UI", 10, FontStyle.Bold),
                Anchor = AnchorStyles.Top | AnchorStyles.Right
            };
            btnDogalgazGunluk.Click += BtnDogalgazGunluk_Click;
            toolTip.SetToolTip(btnDogalgazGunluk, "Doğalgaz tüketimini gir");

            pnl.Controls.Add(btnDogalgazGunluk);
            btnDogalgazGunluk.BringToFront();

            // Elektrik Tüketim Butonu - Sağ üst köşe (Doğalgaz butonunun altında)
            var btnElektrikTuketim = new Button
            {
                Text = "Elektrik Günlük Tüketim",
                Size = new Size(280, 35),
                BackColor = Color.FromArgb(156, 39, 176),
                ForeColor = Color.White,
                FlatStyle = FlatStyle.Flat,
                Font = new Font("Segoe UI", 10, FontStyle.Bold)
            };
            btnElektrikTuketim.Click += BtnElektrikTuketim_Click;
            toolTip.SetToolTip(btnElektrikTuketim, "Elektrik tüketimini gir");

            var btnDogalgazAylik = new Button
            {
                Text = "Doğalgaz Aylık Parametreler",
                Size = new Size(280, 35),
                BackColor = Color.FromArgb(0, 150, 136),
                ForeColor = Color.White,
                FlatStyle = FlatStyle.Flat,
                Font = new Font("Segoe UI", 10, FontStyle.Bold)
            };
            btnDogalgazAylik.Click += BtnDogalgazAylik_Click;
            toolTip.SetToolTip(btnDogalgazAylik, "Doğalgaz aylık kWh ve TL parametrelerini gir");

            var btnElektrikAylik = new Button
            {
                Text = "Elektrik Aylık Parametreler",
                Size = new Size(280, 35),
                BackColor = Color.FromArgb(233, 30, 99),
                ForeColor = Color.White,
                FlatStyle = FlatStyle.Flat,
                Font = new Font("Segoe UI", 10, FontStyle.Bold)
            };
            btnElektrikAylik.Click += BtnElektrikAylik_Click;
            toolTip.SetToolTip(btnElektrikAylik, "Elektrik aylık kWh ve TL parametrelerini gir");

            // Alt yatay panel: Transfer, Kaydet, Temizle (alt-kısım, solda)
            var pnlIslemButonlar5 = new FlowLayoutPanel
            {
                AutoSize = true,
                FlowDirection = FlowDirection.LeftToRight,
                WrapContents = false
            };
            pnlIslemButonlar5.Controls.AddRange(new Control[] { btnBolgeselTransfer, btnKaydet, btnTemizle });
            pnl.Controls.Add(pnlIslemButonlar5);
            pnlIslemButonlar5.BringToFront();

            // Sağ-alt dikey panel: günlük/aylık butonlar (alt-sağta, alt alta)
            var pnlSagDikey = new FlowLayoutPanel
            {
                AutoSize = true,
                FlowDirection = FlowDirection.TopDown,
                WrapContents = false,
                Padding = new Padding(0, 0, 0, 0)
            };
            // Ensure consistent width and spacing
            var rightButtons = new Button[] { btnDogalgazGunluk, btnElektrikTuketim, btnDogalgazAylik, btnElektrikAylik };
            foreach (var b in rightButtons)
            {
                b.Width = 280;
                b.Margin = new Padding(0, 0, 0, 8);
                pnlSagDikey.Controls.Add(b);
                pnlSagDikey.SetFlowBreak(b, true);
            }
            pnl.Controls.Add(pnlSagDikey);
            pnlSagDikey.BringToFront();

            // Buton konumlarını ayarla: alt panel solda, sağ dikey panel sağ-altta
            pnl.Resize += (s, e) => {
                // Sağ-alt dikey panel (diğer dört buton)
                var xRight = pnl.Width - pnlSagDikey.PreferredSize.Width - 20;
                var yBottom = pnl.Height - pnlSagDikey.PreferredSize.Height - 10;
                // If height too big, align to top of input area (fallback to 20)
                if (yBottom < 20) yBottom = Math.Max(20, pnl.Height - pnlSagDikey.PreferredSize.Height - 10);
                pnlSagDikey.Location = new Point(xRight, yBottom);

                // Alt-orta: Transfer/Kaydet/Temizle panelini formun alt ortasına (biraz sağa kaydırılmış) yerleştir
                int shiftRight = 360; // px — ihtiyaca göre azalt/artır
                var centerX = (pnl.Width - pnlIslemButonlar5.PreferredSize.Width) / 2 + shiftRight;
                var maxAllowedX = pnl.Width - pnlIslemButonlar5.PreferredSize.Width - 20;
                if (centerX > maxAllowedX) centerX = maxAllowedX;
                if (centerX < 20) centerX = 20;
                var bottomY = pnl.Height - pnlIslemButonlar5.PreferredSize.Height - 10;
                if (bottomY < 10) bottomY = 10;
                pnlIslemButonlar5.Location = new Point(centerX, bottomY);
            };
            // initial placement: sağ-alt dikey panel ve alt-orta buton paneli
            var initXRight = pnl.Width - pnlSagDikey.PreferredSize.Width - 20;
            var initYBottom = pnl.Height - pnlSagDikey.PreferredSize.Height - 10;
            if (initYBottom < 20) initYBottom = Math.Max(20, pnl.Height - pnlSagDikey.PreferredSize.Height - 10);
            pnlSagDikey.Location = new Point(initXRight, initYBottom);
            int initShiftRight = 80; // same offset as runtime
            var initCenterX = (pnl.Width - pnlIslemButonlar5.PreferredSize.Width) / 2 + initShiftRight;
            var initMaxX = pnl.Width - pnlIslemButonlar5.PreferredSize.Width - 20;
            if (initCenterX > initMaxX) initCenterX = initMaxX;
            if (initCenterX < 20) initCenterX = 20;
            var initBottomY = pnl.Height - pnlIslemButonlar5.PreferredSize.Height - 10;
            if (initBottomY < 10) initBottomY = 10;
            pnlIslemButonlar5.Location = new Point(initCenterX, initBottomY);

            return pnl;
        }

        private Panel CreateListePanel()
        {
            var pnl = new Panel
            {
                Dock = DockStyle.Fill,
                BorderStyle = BorderStyle.FixedSingle,
                BackColor = Color.White,
                Padding = new Padding(10)
            };

            var tblListe = new TableLayoutPanel
            {
                Dock = DockStyle.Fill,
                ColumnCount = 1,
                RowCount = 2
            };
            tblListe.RowStyles.Add(new RowStyle(SizeType.Absolute, 50));
            tblListe.RowStyles.Add(new RowStyle(SizeType.Percent, 100));

            // Filtre Paneli
            var pnlFiltre = new FlowLayoutPanel { Dock = DockStyle.Fill, FlowDirection = FlowDirection.LeftToRight };
            var toolTipFiltre = new ToolTip();
            
            pnlFiltre.Controls.Add(new Label { Text = "Başlangıç Tarihi:", AutoSize = true, Margin = new Padding(5, 10, 5, 0) });
            dtpFiltreBas = new DateTimePicker { Format = DateTimePickerFormat.Short, Width = 120 };
            dtpFiltreBas.Value = DateTime.Now.AddMonths(-1);
            pnlFiltre.Controls.Add(dtpFiltreBas);
            AttachEnterKeyHandler(dtpFiltreBas);

            pnlFiltre.Controls.Add(new Label { Text = "Bitiş Tarihi:", AutoSize = true, Margin = new Padding(15, 10, 5, 0) });
            dtpFiltreBit = new DateTimePicker { Format = DateTimePickerFormat.Short, Width = 120 };
            pnlFiltre.Controls.Add(dtpFiltreBit);
            AttachEnterKeyHandler(dtpFiltreBit);

            var btnFiltrele = new Button
            {
                Text = "Tarihe Göre Filtrele",
                Size = new Size(140, 30),
                BackColor = Color.FromArgb(0, 123, 255),
                ForeColor = Color.White,
                FlatStyle = FlatStyle.Flat,
                Margin = new Padding(15, 5, 0, 0)
            };
            btnFiltrele.Click += BtnFiltrele_Click;
            toolTipFiltre.SetToolTip(btnFiltrele, "Seçilen tarih aralığındaki kayıtları listeler");
            pnlFiltre.Controls.Add(btnFiltrele);

            var btnTumKayitlar = new Button
            {
                Text = "Tüm Kayıtları Göster",
                Size = new Size(140, 30),
                BackColor = Color.FromArgb(108, 117, 125),
                ForeColor = Color.White,
                FlatStyle = FlatStyle.Flat,
                Margin = new Padding(10, 5, 0, 0)
            };
            btnTumKayitlar.Click += (s, e) => KayitlariYukle();
            toolTipFiltre.SetToolTip(btnTumKayitlar, "Tüm kayıtları tarih filtresiz listeler");
            pnlFiltre.Controls.Add(btnTumKayitlar);

            var btnExcel = new Button
            {
                Text = "Excel/CSV İndir",
                Size = new Size(160, 30),
                BackColor = Color.FromArgb(32, 156, 76),
                ForeColor = Color.White,
                FlatStyle = FlatStyle.Flat,
                Margin = new Padding(10, 5, 0, 0)
            };
            btnExcel.Click += BtnExcel_Click;
            toolTipFiltre.SetToolTip(btnExcel, "Tablodaki verileri indir (Excel / CSV)");
            pnlFiltre.Controls.Add(btnExcel);

            // Yeni: Tabloya veri yükleme butonu (ilk sütun tarih olacak şekilde)
            var btnTabloYukle = new Button
            {
                Text = "Excel Yükle",
                Size = new Size(160, 30),
                BackColor = Color.FromArgb(111, 66, 193), // mor ton
                ForeColor = Color.White,
                FlatStyle = FlatStyle.Flat,
                Margin = new Padding(6, 5, 0, 0)
            };
            btnTabloYukle.Click += BtnTabloYukle_Click;
            toolTipFiltre.SetToolTip(btnTabloYukle, "Excel/CSV içe aktar (ilk sütun tarih olmalı). Sütun başlıkları eşleşirse değerler güncellenir.");
            pnlFiltre.Controls.Add(btnTabloYukle);

            

            var btnSil = new Button
            {
                Text = "Sil",
                Size = new Size(100, 30),
                BackColor = Color.FromArgb(220, 53, 69),
                ForeColor = Color.White,
                FlatStyle = FlatStyle.Flat,
                Margin = new Padding(10, 5, 0, 0)
            };
            btnSil.Click += BtnSil_Click;
            toolTipFiltre.SetToolTip(btnSil, "Seçili kaydı veritabanından siler");
            pnlFiltre.Controls.Add(btnSil);

            

            lblToplamKG = new Label
            {
                Text = "Toplam: 0 KG",
                Font = new Font("Segoe UI", 12, FontStyle.Bold),
                ForeColor = Color.FromArgb(0, 100, 0),
                AutoSize = true,
                Margin = new Padding(30, 8, 0, 0)
            };
            pnlFiltre.Controls.Add(lblToplamKG);

            tblListe.Controls.Add(pnlFiltre, 0, 0);

            // DataGridView
            dgvKayitlar = new TouchFriendlyDataGridView
            {
                Dock = DockStyle.Fill,
                // Disable automatic column resizing so horizontal scrollbar can appear
                AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.None,
                SelectionMode = DataGridViewSelectionMode.FullRowSelect,
                MultiSelect = false,
                ReadOnly = true,
                AllowUserToAddRows = false,
                BackgroundColor = Color.White,
                BorderStyle = BorderStyle.None,
                RowHeadersVisible = false,
                ScrollBars = ScrollBars.Both,
                AllowUserToResizeColumns = true,
                // Başlık yüksekliğini programlı olarak artırmak için
                ColumnHeadersHeightSizeMode = DataGridViewColumnHeadersHeightSizeMode.EnableResizing,
                ColumnHeadersHeight = 138
            };
            dgvKayitlar.CellDoubleClick += DgvKayitlar_CellDoubleClick;
            // Fare ile sürükleyerek pan (kaydırma) için event'ler
            dgvKayitlar.MouseDown += DgvKayitlar_MouseDown;
            dgvKayitlar.MouseMove += DgvKayitlar_MouseMove;
            dgvKayitlar.MouseUp += DgvKayitlar_MouseUp;
            dgvKayitlar.MouseLeave += DgvKayitlar_MouseLeave;
            // Not clearing selection on Leave anymore — keep user's manual selection when they click buttons

            // Kolon Başlık Stili
            dgvKayitlar.ColumnHeadersDefaultCellStyle.BackColor = Color.FromArgb(0, 100, 0);
            dgvKayitlar.ColumnHeadersDefaultCellStyle.ForeColor = Color.White;
            dgvKayitlar.ColumnHeadersDefaultCellStyle.Font = new Font("Segoe UI", 9, FontStyle.Bold);
            // Başlık içi boşluğu biraz artırıyoruz ve uzun başlık metinleri sarmasını açıyoruz
            dgvKayitlar.ColumnHeadersDefaultCellStyle.Padding = new Padding(8, 8, 8, 8);
            dgvKayitlar.ColumnHeadersDefaultCellStyle.WrapMode = DataGridViewTriState.True;
            dgvKayitlar.EnableHeadersVisualStyles = false;

            // Alternatif Satır Rengi
            dgvKayitlar.AlternatingRowsDefaultCellStyle.BackColor = Color.FromArgb(240, 255, 240);

            // Seçim rengi - açık yeşil
            dgvKayitlar.DefaultCellStyle.SelectionBackColor = Color.FromArgb(144, 238, 144); // Açık yeşil
            dgvKayitlar.DefaultCellStyle.SelectionForeColor = Color.Black;

            tblListe.Controls.Add(dgvKayitlar, 0, 1);

            pnl.Controls.Add(tblListe);
            return pnl;
        }

        private TextBox CreateNumericTextBox()
        {
            var txt = new TextBox
            {
                Dock = DockStyle.Fill,
                Font = new Font("Segoe UI", 10),
                Text = "0"
            };
            txt.KeyPress += (s, e) =>
            {
                if (!char.IsControl(e.KeyChar) && !char.IsDigit(e.KeyChar) && e.KeyChar != ',' && e.KeyChar != '.')
                    e.Handled = true;
            };
            AttachEnterKeyHandler(txt);
            return txt;
        }

        private TextBox CreateNumericTextBoxReadOnly()
        {
            var txt = new TextBox
            {
                Dock = DockStyle.Fill,
                Font = new Font("Segoe UI", 10),
                Text = "0",
                ReadOnly = true,
                BackColor = Color.FromArgb(230, 255, 230) // Açık yeşil - hesaplanan alan
            };
            return txt;
        }

        private void AddLabelAndControl(TableLayoutPanel tbl, string labelText, Control control, int col, int row)
        {
            var lbl = new Label
            {
                Text = labelText,
                Font = new Font("Segoe UI", 9),
                Dock = DockStyle.Fill,
                TextAlign = ContentAlignment.MiddleRight,
                AutoSize = false
            };
            tbl.Controls.Add(lbl, col, row);
            tbl.Controls.Add(control, col + 1, row);
            // Attach Enter key navigation for input controls
            AttachEnterKeyHandler(control);
        }

        private void AttachEnterKeyHandler(Control ctrl)
        {
            if (ctrl == null) return;
            // Only attach to input-like controls
            if (!(ctrl is TextBox) && !(ctrl is DateTimePicker) && !(ctrl is ComboBox) && !(ctrl is NumericUpDown))
                return;

            ctrl.KeyDown += (s, e) =>
            {
                if (e.KeyCode == Keys.Enter)
                {
                    e.SuppressKeyPress = true;
                    // Move focus to next control in tab order
                    try
                    {
                        this.SelectNextControl((Control)s, true, true, true, true);
                    }
                    catch
                    {
                        // ignore any selection errors
                    }
                }
            };
        }

        private void BtnKaydet_Click(object? sender, EventArgs e)
        {
            try
            {
                var secilenTarih = dtpTarih.Value.Date;
                
                // Aynı güne yeni kayıt eklenmesini engelle (güncelleme hariç)
                if (!_seciliKayitId.HasValue)
                {
                    var mevcutKayitlar = _db.TarihAraliginaGoreGetir(secilenTarih, secilenTarih);
                    if (mevcutKayitlar.Count > 0)
                    {
                        MessageBox.Show($"{secilenTarih:dd.MM.yyyy} tarihine ait kayıt zaten mevcut!\n\nMevcut kaydı güncellemek için tablodan ilgili satıra çift tıklayın.", 
                            "Uyarı", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                        return;
                    }
                }

                // Güncellemede boş bırakılan alanları eski değerlerle koru
                UretimKayit? mevcutKayit = null;
                if (_seciliKayitId.HasValue)
                {
                    mevcutKayit = _db.IdyeGoreGetir(_seciliKayitId.Value) ?? _db.TariheGoreGetir(secilenTarih);
                }
                else
                {
                    mevcutKayit = _db.TariheGoreGetir(secilenTarih);
                }

                decimal InputOrOld(TextBox tb, decimal oldVal)
                {
                    // Hiç dokunulmamış veya tamamen boş bırakılmış alanlar eski değeri korusun
                    if (string.IsNullOrWhiteSpace(tb.Text))
                        return oldVal;

                    var val = ParseDecimal(tb.Text);

                    // Güncelleme modunda, önceki değer > 0 iken yeni değer 0 ise,
                    // bunu "değiştirilmedi" kabul edip eskiyi koru.
                    if (_seciliKayitId.HasValue && oldVal > 0 && val == 0)
                        return oldVal;

                    return val;
                }

                decimal domatesUretim = mevcutKayit != null ? InputOrOld(txtDomatestenUretim, mevcutKayit.DomatestenUretim_KG) : ParseDecimal(txtDomatestenUretim.Text);
                decimal biberUretim = mevcutKayit != null ? InputOrOld(txtBiberdenUretim, mevcutKayit.BiberdenUretim_KG) : ParseDecimal(txtBiberdenUretim.Text);
                decimal aseptikDomatesUretim = mevcutKayit != null ? InputOrOld(txtAseptikDomatestenUretim, mevcutKayit.AseptikDomatestenUretim_KG) : ParseDecimal(txtAseptikDomatestenUretim.Text);
                decimal aseptikBiberUretim = mevcutKayit != null ? InputOrOld(txtAseptikBiberdenUretim, mevcutKayit.AseptikBiberdenUretim_KG) : ParseDecimal(txtAseptikBiberdenUretim.Text);
                // Aseptik girdileri (ham)
                decimal aseptikDomates = mevcutKayit != null ? InputOrOld(txtAseptikDomates, mevcutKayit.AseptikDomates_KG) : ParseDecimal(txtAseptikDomates.Text);
                decimal aseptikBiber = mevcutKayit != null ? InputOrOld(txtAseptikBiber, mevcutKayit.AseptikBiber_KG) : ParseDecimal(txtAseptikBiber.Text);
                decimal yeniciftlikDomates = _yeniciftlikDomatestenUretim;
                decimal gonenDomates = _gonenDomatestenUretim;
                decimal yeniciftlikBiber = _yeniciftlikBiberdenUretim;
                decimal gonenBiber = _gonenBiberdenUretim;

                // Toplam imalata aseptik (ham) ve aseptikten elde edilen üretimler dahil ediliyor
                decimal toplamImalat = domatesUretim + biberUretim + aseptikDomates + aseptikBiber +
                                        aseptikDomatesUretim + aseptikBiberUretim +
                                        yeniciftlikDomates + gonenDomates + yeniciftlikBiber + gonenBiber;

                decimal islenenDomates = mevcutKayit != null ? InputOrOld(txtIslenenDomates, mevcutKayit.IslenenDomates_KG) : ParseDecimal(txtIslenenDomates.Text);
                decimal islenenBiber = mevcutKayit != null ? InputOrOld(txtIslenenBiber, mevcutKayit.IslenenBiber_KG) : ParseDecimal(txtIslenenBiber.Text);
                decimal toplamIslenen = islenenDomates + islenenBiber;

                // Gerçek randımanları otomatik hesapla: işlenen / (normal üretim + aseptik (aynı kaynaktan))
                decimal gercekDomatesRandimani = 0m;
                decimal domatesDenom = domatesUretim + aseptikDomates; // domatesten yapılan üretim + domatesten yapılan aseptik domates
                if (domatesDenom > 0) gercekDomatesRandimani = islenenDomates / domatesDenom;

                decimal gercekBiberRandimani = 0m;
                decimal biberDenom = biberUretim + aseptikBiber; // biberden yapılan üretim + biberden yapılan aseptik biber
                if (biberDenom > 0) gercekBiberRandimani = islenenBiber / biberDenom;

                var kayit = mevcutKayit ?? new UretimKayit();
                kayit.Tarih = dtpTarih.Value.Date;
                // Enerji alanlarını koru; burada set etmiyoruz
                kayit.IslenenDomates_KG = islenenDomates;
                kayit.IslenenBiber_KG = islenenBiber;
                kayit.DomatestenUretim_KG = domatesUretim;
                kayit.BiberdenUretim_KG = biberUretim;
                kayit.AseptikDomates_KG = aseptikDomates;
                kayit.AseptikBiber_KG = aseptikBiber;
                kayit.AseptikDomatestenUretim_KG = aseptikDomatesUretim;
                kayit.AseptikBiberdenUretim_KG = aseptikBiberUretim;
                kayit.YeniciftlikDomatestenUretim_KG = yeniciftlikDomates;
                kayit.GonenDomatestenUretim_KG = gonenDomates;
                kayit.YeniciftlikBiberdenUretim_KG = yeniciftlikBiber;
                kayit.GonenBiberdenUretim_KG = gonenBiber;
                kayit.ToplamImalat_KG = toplamImalat;
                // Enerji/maliyet alanları güncellenmediği sürece mevcut değerler korunur
                kayit.GercekDomatesRandimani = gercekDomatesRandimani;
                kayit.GercekBiberRandimani = gercekBiberRandimani;

                if (_seciliKayitId.HasValue)
                {
                    kayit.Id = _seciliKayitId.Value;
                    _db.KayitGuncelle(kayit);
                    MessageBox.Show("Kayıt başarıyla güncellendi!", "Başarılı", MessageBoxButtons.OK, MessageBoxIcon.Information);
                }
                else
                {
                    _db.KayitEkle(kayit);
                    MessageBox.Show("Kayıt başarıyla eklendi!", "Başarılı", MessageBoxButtons.OK, MessageBoxIcon.Information);
                }

                BtnTemizle_Click(null, EventArgs.Empty);
                KayitlariYukle();
            }
            catch (Exception ex)
            {
                MessageBox.Show($"Hata oluştu: {ex.Message}", "Hata", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        private void BtnTemizle_Click(object? sender, EventArgs e)
        {
            _seciliKayitId = null;
            dtpTarih.Value = DateTime.Now;
            txtIslenenDomates.Text = "0";
            txtIslenenBiber.Text = "0";
            txtDomatestenUretim.Text = "0";
            txtBiberdenUretim.Text = "0";
            txtAseptikDomates.Text = "0";
            txtAseptikBiber.Text = "0";
            txtAseptikDomatestenUretim.Text = "0";
            txtAseptikBiberdenUretim.Text = "0";
            _yeniciftlikDomatestenUretim = 0;
            _gonenDomatestenUretim = 0;
            _yeniciftlikBiberdenUretim = 0;
            _gonenBiberdenUretim = 0;
        }

        private void BtnSil_Click(object? sender, EventArgs e)
        {
            if (dgvKayitlar.SelectedRows.Count == 0)
            {
                MessageBox.Show("Lütfen silmek istediğiniz kaydı seçin!", "Uyarı", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }

            var seciliRow = dgvKayitlar.SelectedRows[0];

            // Toplam satırı seçiliyse silme yapılmaz
            if (seciliRow.Tag != null && seciliRow.Tag is int tagId && tagId == -1)
            {
                MessageBox.Show("Toplam satırı silinemez. Lütfen normal bir kayıt seçin.", "Uyarı", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }

            var result = MessageBox.Show("Seçili kaydı silmek istediğinize emin misiniz?", "Onay",
                MessageBoxButtons.YesNo, MessageBoxIcon.Question);

            if (result == DialogResult.Yes)
            {
                // Silmeden önce satır index'ini sakla
                int eskiIndex = seciliRow.Index;

                // Id'yi önceden Tag'e yazmıştık; oradan oku
                int id;
                if (seciliRow.Tag != null && seciliRow.Tag is int rowId && rowId > 0)
                {
                    id = rowId;
                }
                else
                {
                    // Geriye dönük uyumluluk için hücreden dene
                    id = (int)seciliRow.Cells["Id"].Value;
                }

                _db.KayitSil(id);
                KayitlariYukle();

                // Silme sonrası bir sonraki satırı otomatik seç
                // (son satırı sildiysen yukarıdaki satırı seç)
                if (dgvKayitlar.Rows.Count > 1) // en az 1 kayıt + 1 toplam satırı
                {
                    int sonVeriSatiriIndex = dgvKayitlar.Rows.Count - 2; // son satır TOPLAM
                    int yeniIndex = Math.Min(eskiIndex, sonVeriSatiriIndex);

                    if (yeniIndex >= 0 && yeniIndex <= sonVeriSatiriIndex)
                    {
                        var yeniRow = dgvKayitlar.Rows[yeniIndex];

                        // Her ihtimale karşı toplam satırı seçme
                        if (yeniRow.Tag != null && yeniRow.Tag is int yeniTag && yeniTag == -1 && sonVeriSatiriIndex >= 0)
                        {
                            yeniIndex = sonVeriSatiriIndex;
                            yeniRow = dgvKayitlar.Rows[yeniIndex];
                        }

                        dgvKayitlar.ClearSelection();
                        yeniRow.Selected = true;
                        if (dgvKayitlar.Columns.Contains("Tarih"))
                            dgvKayitlar.CurrentCell = yeniRow.Cells["Tarih"];
                    }
                }

                MessageBox.Show("Kayıt silindi!", "Başarılı", MessageBoxButtons.OK, MessageBoxIcon.Information);
            }
        }

        // Tarih silme feature removed (KayitTarihi removed from model/db)

        private void BtnFiltrele_Click(object? sender, EventArgs e)
        {
            var kayitlar = _db.TarihAraliginaGoreGetir(dtpFiltreBas.Value.Date, dtpFiltreBit.Value.Date);
            KayitlariGoster(kayitlar);
        }

        private void BtnYukle_Click(object? sender, EventArgs e)
        {
            using var ofd = new OpenFileDialog
            {
                Filter = "Excel dosyaları (*.xls;*.xlsx)|*.xls;*.xlsx|Tüm dosyalar (*.*)|*.*",
                Title = "Doğalgaz Verisi Yükle (Excel)"
            };

            if (ofd.ShowDialog() != DialogResult.OK)
                return;

            var path = ofd.FileName;

            try
            {
                // ExcelDataReader ile hem .xls hem .xlsx okuyabiliyoruz
                System.Text.Encoding.RegisterProvider(System.Text.CodePagesEncodingProvider.Instance);

                using var stream = File.Open(path, FileMode.Open, FileAccess.Read, FileShare.ReadWrite);
                using var reader = ExcelDataReader.ExcelReaderFactory.CreateReader(stream);
                var dataSet = reader.AsDataSet();

                if (dataSet.Tables.Count == 0)
                {
                    MessageBox.Show("Excel dosyasında sayfa bulunamadı.", "Hata", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                    return;
                }

                var table = dataSet.Tables[0];
                int rowCount = table.Rows.Count;
                int colCount = table.Columns.Count;

                // Helper: hücre değerini string olarak al
                string GetCell(int r, int c)
                {
                    if (r < 0 || r >= rowCount || c < 0 || c >= colCount) return "";
                    var val = table.Rows[r][c];
                    return val?.ToString()?.Trim() ?? "";
                }

                // 1) "TOPLAM" başlığını içeren sütunu bul (ilk satırda)
                int toplamCol = -1;
                for (int c = 0; c < colCount; c++)
                {
                    var val = GetCell(0, c);
                    if (!string.IsNullOrEmpty(val) && val.IndexOf("TOPLAM", StringComparison.OrdinalIgnoreCase) >= 0)
                    {
                        toplamCol = c;
                        break;
                    }
                }

                if (toplamCol < 0)
                {
                    MessageBox.Show("Dosyanın 1. satırında 'TOPLAM' başlığı bulunamadı.", "Hata", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                    return;
                }

                // 2) TOPLAM sütununun altında "Hat1+Hat2" içeren satırı bul
                int hat12Row = -1;
                for (int r = 1; r < Math.Min(rowCount, 20); r++)
                {
                    var val = GetCell(r, toplamCol);
                    if (!string.IsNullOrEmpty(val) && val.IndexOf("Hat1", StringComparison.OrdinalIgnoreCase) >= 0 && val.IndexOf("Hat2", StringComparison.OrdinalIgnoreCase) >= 0)
                    {
                        hat12Row = r;
                        break;
                    }
                }

                if (hat12Row < 0)
                {
                    MessageBox.Show("TOPLAM sütununun altında 'Hat1+Hat2' satırı bulunamadı.", "Hata", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                    return;
                }

                // 3) TOPLAM sütununun altında [Stdm3] veya "Stdm3" içeren satırı bul
                int stdm3Row = -1;
                for (int r = hat12Row + 1; r < Math.Min(rowCount, hat12Row + 10); r++)
                {
                    var val = GetCell(r, toplamCol);
                    if (!string.IsNullOrEmpty(val) && val.IndexOf("Stdm3", StringComparison.OrdinalIgnoreCase) >= 0)
                    {
                        stdm3Row = r;
                        break;
                    }
                }

                if (stdm3Row < 0)
                {
                    MessageBox.Show("TOPLAM sütununun altında '[Stdm3]' başlık satırı bulunamadı.", "Hata", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                    return;
                }

                // 4) Aynı satırda tarih sütununu bul
                int tarihCol = -1;
                for (int c = 0; c <= toplamCol; c++)
                {
                    var val = GetCell(stdm3Row, c);
                    if (!string.IsNullOrEmpty(val) && (val.IndexOf("Ölçüm", StringComparison.OrdinalIgnoreCase) >= 0 || val.IndexOf("Zaman", StringComparison.OrdinalIgnoreCase) >= 0 || val.IndexOf("Tarih", StringComparison.OrdinalIgnoreCase) >= 0))
                    {
                        tarihCol = c;
                        break;
                    }
                }
                if (tarihCol < 0) tarihCol = 0;

                // 5) Veriyi oku ve veritabanındaki kayıtlarla eşleştir
                int updatedCount = 0;
                int dataStartRow = stdm3Row + 1;
                for (int r = dataStartRow; r < rowCount; r++)
                {
                    var tarihCell = GetCell(r, tarihCol);
                    if (string.IsNullOrWhiteSpace(tarihCell)) continue;

                    // Tarihi parse et
                    if (!DateTime.TryParse(tarihCell, System.Globalization.CultureInfo.GetCultureInfo("tr-TR"), System.Globalization.DateTimeStyles.None, out var tarih))
                    {
                        if (!DateTime.TryParse(tarihCell, out tarih)) continue;
                    }

                    var stdm3Cell = GetCell(r, toplamCol);
                    if (string.IsNullOrWhiteSpace(stdm3Cell)) continue;

                    // Sayısal değeri parse et
                    // Türkçe Excel formatı: nokta (.) binlik ayracı, virgül (,) ondalık ayracı
                    // Önce binlik ayracı noktaları kaldır, sonra virgülü ondalık olarak kullan
                    stdm3Cell = stdm3Cell.Replace(".", ""); // binlik ayracı kaldır
                    stdm3Cell = stdm3Cell.Replace(",", "."); // ondalık virgülü noktaya çevir (InvariantCulture için)
                    if (!decimal.TryParse(stdm3Cell, System.Globalization.NumberStyles.Any, System.Globalization.CultureInfo.InvariantCulture, out var stdm3Val))
                    {
                        continue;
                    }

                    // Veritabanında bu tarihe ait kayıt var mı?
                    var kayit = _db.TariheGoreGetir(tarih.Date);
                    bool created = false;
                    if (kayit == null)
                    {
                        // create a new record with default zero values
                        kayit = new UretimKayit
                        {
                            Tarih = tarih.Date,
                            ElektrikTuketimi_KWH = 0,
                            DogalgazTuketimi_SM3 = 0,
                            DogalgazTuketimi_KWH = 0,
                            IslenenDomates_KG = 0,
                            IslenenBiber_KG = 0,
                            DomatestenUretim_KG = 0,
                            BiberdenUretim_KG = 0,
                            AseptikDomates_KG = 0,
                            AseptikBiber_KG = 0,
                            AseptikDomatestenUretim_KG = 0,
                            AseptikBiberdenUretim_KG = 0,
                            YeniciftlikDomatestenUretim_KG = 0,
                            GonenDomatestenUretim_KG = 0,
                            YeniciftlikBiberdenUretim_KG = 0,
                            GonenBiberdenUretim_KG = 0,
                            ToplamImalat_KG = 0,
                            DogalgazBirimMaliyet_SM3 = 0,
                            DogalgazBirimMaliyet_TL = 0,
                            ElektrikBirimMaliyet_KWH = 0,
                            ElektrikMaliyet_TL = 0,
                            ElektrikBirimMaliyet_TL = 0,
                            GercekDomatesRandimani = 0,
                            GercekBiberRandimani = 0
                        };
                        created = true;
                    }

                    // DogalgazTuketimi_SM3'ü güncelle
                    kayit.DogalgazTuketimi_SM3 = stdm3Val;

                    // Doğalgaz Birim Maliyet (SM3/KG) = Doğalgaz Tüketim (SM3) / Toplam İmalat (KG)
                    if (kayit.ToplamImalat_KG > 0)
                    {
                        kayit.DogalgazBirimMaliyet_SM3 = stdm3Val / kayit.ToplamImalat_KG;
                    }
                    else
                    {
                        kayit.DogalgazBirimMaliyet_SM3 = 0;
                    }

                    if (created)
                    {
                        _db.KayitEkle(kayit);
                    }
                    else
                    {
                        _db.KayitGuncelle(kayit);
                    }
                    updatedCount++;
                }

                if (updatedCount > 0)
                {
                    MessageBox.Show($"{updatedCount} kayıt güncellendi (Doğalgaz Tüketimi SM3).", "Başarılı", MessageBoxButtons.OK, MessageBoxIcon.Information);
                    KayitlariYukle();
                }
                else
                {
                    MessageBox.Show("Eşleşen tarih bulunamadı veya güncelleme yapılmadı.", "Bilgi", MessageBoxButtons.OK, MessageBoxIcon.Information);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show($"Dosya okuma hatası: {ex.Message}", "Hata", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        private void BtnTabloYukle_Click(object? sender, EventArgs e)
        {
            using var ofd = new OpenFileDialog
            {
                Filter = "Excel/CSV dosyaları (*.xls;*.xlsx;*.csv)|*.xls;*.xlsx;*.csv|Tüm dosyalar (*.*)|*.*",
                Title = "Veri Yükle (Excel/CSV)"
            };

            if (ofd.ShowDialog() != DialogResult.OK)
                return;

            var path = ofd.FileName;

            try
            {
                // Normalleştirme yardımcıları: boşlukları kırp, küçük harfe çevir, Türkçe karakterleri ASCII benzeri hale getir.
                string Normalize(string s)
                {
                    if (string.IsNullOrWhiteSpace(s)) return string.Empty;
                    s = s.Trim().ToLowerInvariant();
                    var map = new Dictionary<char, char>
                    {
                        ['ğ'] = 'g', ['ü'] = 'u', ['ş'] = 's', ['ı'] = 'i', ['ö'] = 'o', ['ç'] = 'c',
                        ['Ğ'] = 'g', ['Ü'] = 'u', ['Ş'] = 's', ['İ'] = 'i', ['Ö'] = 'o', ['Ç'] = 'c'
                    };
                    var sb = new System.Text.StringBuilder(s.Length);
                    foreach (var ch in s)
                    {
                        if (map.ContainsKey(ch)) sb.Append(map[ch]);
                        else if (char.IsLetterOrDigit(ch)) sb.Append(ch);
                        else sb.Append(' ');
                    }
                    // karmaşık boşlukları tek boşluk yap
                    var normalized = System.Text.RegularExpressions.Regex.Replace(sb.ToString(), "\\s+", " ").Trim();
                    return normalized;
                }
// map : sütun başlıklarını normalize edilmiş hallerine göre eşleştirmek için
var headerToKeywords = new Dictionary<string, string[]>
{

    ["dogalgaz_sm3"] = new[]
    {
        "dogalgaz tuketim sm3", "dogalgaz tuketimi sm3", "doğalgaz tüketimi (sm3)",
        "dogalgaz tuketimleri (sm3)"
    },
    ["dogalgaz_kwh"] = new[]
    {
        "dogalgaz tuketimi kwh", "dogalgaz tuketim kwh",
        "doğalgaz tüketimi (kwh)", "doğalgaz tüketim (kwh)",
        "doğalgaz tüketimi kwh", "doğalgaz tüketim kwh",
        "dogalgaz_kwh", "dogalgaz kwh", "dogalgaz (kwh)", "kwh dogalgaz"
    },
    ["elektrik_kwh"] = new[]
    {
        "elektrik tuketimi", "elektrik tuketimi kwh",
        "elektrik tüketimi (kwh)", "elektrik tüketimi kwh",
        "elektrik tuketim (kwh)", "elektrik tuketim kwh",
        "kwh elektrik", "elektrik (kwh)"
    },

    // (Opsiyonel/eski) TL alanları — geriye dönük uyum
    ["dogalgaz_birim_tl"] = new[] { "dogalgaz birim fiyat", "dogalgaz birim tl", "dogalgaz tl", "dogalgaz fiyat" },
    ["elektrik_maliyet_tl"] = new[] { "elektrik maliyet", "elektrik maliyet tl", "elektrik tutar", "elektrik tl" },

    // İşlenen
    ["islenen_domates"] = new[]
    {
        "islenen domates", "işlenen domates", "islenen_domates",
        "islenen domates kg", "işlenen domates (kg)", "işlenen domates (kg):",
        "işlenen domates (kg):", "işlenen domates kg:"
    },
    ["islenen_biber"] = new[]
    {
        "islenen biber", "işlenen biber", "islenen_biber",
        "islenen biber kg", "işlenen biber (kg)", "işlenen biber (kg):",
        "işlenen biber (kg):", "işlenen biber kg:"
    },

    // Üretim (normal)
    ["domatesten_uretim"] = new[]
    {
        "domatesten uretim", "domatesten yapilan uretim", "domatesten yapılan üretim",
        "domatesten yapilan", "domatesten", "domates uretim", "domates ureti", "domatesten_uretim",
        "domatesten yapılan üretim (kg)", "domatesten yapilan uretim (kg)"
    },
    ["biberden_uretim"] = new[]
    {
        "biberden uretim", "biberden yapilan uretim", "biberden yapılan üretim",
        "biberden", "biber uretim", "biberden_uretim",
        "biberden yapılan üretim (kg)", "biberden yapilan uretim (kg)"
    },

    ["aseptik_domates"] = new[]
    {
        "aseptik domates", "aseptik domates kg", "aseptik domates (kg)",
        "domatesten yapılan aseptik domates", "domatesten yapilan aseptik domates",
        "domatesten yapılan aseptik domates (kg)", "domatesten yapilan aseptik domates (kg)"
    },
    ["aseptik_biber"] = new[]
    {
        "aseptik biber", "aseptik biber kg", "aseptik biber (kg)",
        "biberden yapılan aseptik biber", "biberden yapilan aseptik biber",
        "biberden yapılan aseptik biber (kg)", "biberden yapilan aseptik biber (kg)"
    },

    ["aseptik_domates_uretim"] = new[]
    {
        "aseptik domatesten yapilan uretim", "aseptik domatesten yapılan üretim",
        "aseptik domatesten uretim", "aseptik domates uretim", "aseptik domates ureti",
        "aseptik domatesten"
    },
    ["aseptik_biber_uretim"] = new[]
    {
        "aseptik biberden yapilan uretim", "aseptik biberden yapılan üretim",
        "aseptik biberden uretim", "aseptik biberden"
    },

    ["yeniciftlik_domatesten_uretim"] = new[]
    {
        // Aseptik
        "yeniciftlik aseptik domatesten yapilan uretim", "yeniçiftlik aseptik domatesten yapılan üretim",
        "yeniciftlik aseptik domatesten uretim", "yeniçiftlik aseptik domatesten uretim",
        "yeniciftlik aseptik domatesten", "yeniçiftlik aseptik domatesten"
    },
    ["yeniciftlik_biberden_uretim"] = new[]
    {
        // Aseptik
        "yeniciftlik aseptik biberden yapilan uretim", "yeniçiftlik aseptik biberden yapılan üretim",
        "yeniciftlik aseptik biberden uretim", "yeniçiftlik aseptik biberden uretim",
        "yeniciftlik aseptik biberden", "yeniçiftlik aseptik biberden"
    },
    ["gonen_domatesten_uretim"] = new[]
    {
        // Aseptik
        "gonen aseptik domatesten yapilan uretim", "gönen aseptik domatesten yapılan üretim",
        "gonen aseptik domatesten uretim", "gönen aseptik domatesten uretim",
        "gonen aseptik domatesten", "gönen aseptik domatesten"
    },
    ["gonen_biberden_uretim"] = new[]
    {
        // Aseptik
        "gonen aseptik biberden yapilan uretim", "gönen aseptik biberden yapılan üretim",
        "gonen aseptik biberden uretim", "gönen aseptik biberden uretim",
        "gonen aseptik biberden", "gönen aseptik biberden"
    },

    ["toplam_imalat"] = new[]
    {
        "toplam imalat", "toplam imalat kg", "toplam imalat (kg)", "toplam imalat (kg):",
        "toplam"
    },

    ["dogalgaz_birim_maliyet_sm3kg"] = new[]
    {
        "doğalgaz birim maliyet (sm3/kg)", "dogalgaz birim maliyet (sm3/kg)",
        "doğalgaz birim maliyet sm3/kg", "dogalgaz birim maliyet sm3/kg",
        "sm3/kg", "sm³/kg",
        // variants from files
        "doğalgaz birim maliyet (sm3)", "dogalgaz birim maliyet (sm3)", "doğalgaz birim maliyet sm3"
    },
    ["dogalgaz_birim_maliyet_tlkg"] = new[]
    {
        "doğalgaz birim maliyet (₺/kg)", "dogalgaz birim maliyet (₺/kg)",
        "doğalgaz birim maliyet (tl/kg)", "dogalgaz birim maliyet (tl/kg)",
        "doğalgaz birim maliyet ₺/kg", "dogalgaz birim maliyet tl/kg",
        "₺/kg", "tl/kg",
        "doğalgaz birim maliyet (tl)", "dogalgaz birim maliyet (tl)", "doğalgaz birim maliyet tl", "dogalgaz birim maliyet"
    },
    ["elektrik_birim_maliyet_kwhkg"] = new[]
    {
        "elektrik birim maliyet (kwh/kg)", "elektrik birim maliyet kwh/kg",
        "kwh/kg", "elektrik birim maliyet (kwh)", "elektrik birim maliyet kwh", "elektrik birim maliyet (kwh/kg)",
        "elektrik birim maliyet (kwh/kg):", "elektrik birim maliyet (kwh):", "elektrik birim maliyet kwhkg",
        "elektrik birim maliyet kwh kg", "elektrik birim maliyet (kwh/kg) :", "elektrik birim maliyet kwh/kg:"
    },
    ["elektrik_birim_maliyet_tlkg"] = new[]
    {
        "elektrik birim maliyet (₺/kg)", "elektrik birim maliyet (tl/kg)",
        "elektrik birim maliyet ₺/kg", "elektrik birim maliyet tl/kg",
        "elektrik birim maliyet (tl)", "elektrik birim maliyet tl", "elektrik birim maliyet (tl)",
        "elektrik birim maliyet (tl/kg):", "elektrik birim maliyet (₺/kg):", "elektrik birim maliyet tlkg",
        "elektrik birim maliyet tl/kg:", "elektrik birim maliyet tl kg"
    },
    ["elektrik_birim_maliyet_tlkwh"] = new[]
    {
        "elektrik birim maliyet (tl/kwh)", "elektrik birim maliyet tl/kwh",
        "elektrik birim maliyet (₺/kwh)", "elektrik birim maliyet ₺/kwh",
        "tl/kwh", "₺/kwh", "elektrik birim maliyet tl kwh", "elektrik birim maliyet tl/kwh:", "elektrik birim maliyet tlkwh",
        "elektrik birim maliyet (tl) kwh", "elektrik birim maliyet (tl per kwh)"
    },

    // Randıman (resimde: Gerçek Domates Randımanı / Gerçek Biber Randımanı)
    ["gercek_domates_randimani"] = new[]
    {
        "gercek domates randimani", "gerçek domates randımanı", "gerçek domates randimani",
        "gercek domates rand", "gerçek domates rand", "gercek domates"
    },
    ["gercek_biber_randimani"] = new[]
    {
        "gercek biber randimani", "gerçek biber randımanı", "gerçek biber randimani",
        "gercek biber", "gerçek biber"
    }
};


                decimal ParseNumericString(string s)
                {
                    if (string.IsNullOrWhiteSpace(s)) return 0m;
                    s = s.Trim();
                    s = s.Replace("\u00A0", ""); // non-breaking space
                    // Remove common currency words/symbols and units that may appear in CSV cells
                    var lowered = s.ToLowerInvariant();
                    lowered = lowered.Replace("tl", "");
                    lowered = lowered.Replace("₺", "");
                    lowered = lowered.Replace("kwh", "");
                    lowered = lowered.Replace("kg", "");
                    lowered = lowered.Replace("per", "");
                    // Remove any non-numeric aside from dot, comma, minus
                    lowered = System.Text.RegularExpressions.Regex.Replace(lowered, "[^0-9.,-]", "");

                    // Decide separator handling: if both '.' and ',' present assume '.' is thousands and ',' is decimal
                    int dotCount = lowered.Count(ch => ch == '.');
                    int commaCount = lowered.Count(ch => ch == ',');
                    if (dotCount > 0 && commaCount > 0)
                    {
                        lowered = lowered.Replace(".", "");
                        lowered = lowered.Replace(",", ".");
                    }
                    else if (commaCount > 0 && dotCount == 0)
                    {
                        lowered = lowered.Replace(",", ".");
                    }

                    if (decimal.TryParse(lowered, System.Globalization.NumberStyles.Any, System.Globalization.CultureInfo.InvariantCulture, out var v))
                        return v;
                    if (decimal.TryParse(lowered, out v))
                        return v;
                    return 0m;
                }

                List<string> headers = new();
                List<string[]> rows = new();

                var ext = Path.GetExtension(path).ToLowerInvariant();
                if (ext == ".xls" || ext == ".xlsx")
                {
                    System.Text.Encoding.RegisterProvider(System.Text.CodePagesEncodingProvider.Instance);
                    using var stream = File.Open(path, FileMode.Open, FileAccess.Read, FileShare.ReadWrite);
                    using var reader = ExcelDataReader.ExcelReaderFactory.CreateReader(stream);
                    var ds = reader.AsDataSet();
                    if (ds.Tables.Count == 0)
                    {
                        MessageBox.Show("Seçilen Excel dosyasında sayfa bulunamadı.", "Hata", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                        return;
                    }
                    var table = ds.Tables[0];
                    if (table.Rows.Count == 0) { MessageBox.Show("Excel sayfası boş.", "Hata", MessageBoxButtons.OK, MessageBoxIcon.Warning); return; }

                    // Detect header row within the first few rows (headers might not be exactly at row 0)
                    int maxSearchRows = Math.Min(30, table.Rows.Count);
                    int bestHeaderRow = 0;
                    int bestScore = -1;
                    for (int hr = 0; hr < maxSearchRows; hr++)
                    {
                        int score = 0;
                        for (int c = 0; c < table.Columns.Count; c++)
                        {
                            var hv = Normalize(table.Rows[hr][c]?.ToString() ?? string.Empty);
                            foreach (var kwList in headerToKeywords.Values)
                            {
                                if (kwList.Any(k => Normalize(k).Length > 0 && hv.Contains(Normalize(k))))
                                {
                                    score++;
                                    break;
                                }
                            }
                        }
                        if (score > bestScore)
                        {
                            bestScore = score;
                            bestHeaderRow = hr;
                        }
                    }
                    // If no keyword matches found, default header row is 0
                    if (bestScore <= 0) bestHeaderRow = 0;

                    // read headers from detected header row
                    for (int c = 0; c < table.Columns.Count; c++)
                        headers.Add(table.Rows[bestHeaderRow][c]?.ToString() ?? string.Empty);

                    // data starts from the row after header
                    for (int r = bestHeaderRow + 1; r < table.Rows.Count; r++)
                    {
                        var vals = new string[table.Columns.Count];
                        for (int c = 0; c < table.Columns.Count; c++)
                            vals[c] = table.Rows[r][c]?.ToString() ?? string.Empty;
                        rows.Add(vals);
                    }
                }
                else // CSV
                {
                    // Read a chunk of lines to detect header row (headers may not be on the first line)
                    var lines = new List<string>();
                    using var sr = new StreamReader(path, System.Text.Encoding.Default);
                    for (int i = 0; i < 50 && !sr.EndOfStream; i++)
                    {
                        var l = sr.ReadLine();
                        if (l != null) lines.Add(l);
                    }
                    if (lines.Count == 0) { MessageBox.Show("CSV dosyası boş.", "Hata", MessageBoxButtons.OK, MessageBoxIcon.Warning); return; }

                    // Try separators and pick the one that yields the best header candidate
                    char[] candidates = new[] { ';', ',' };
                    int chosenSepIndex = 0;
                    int bestHeaderRowIndex = 0;
                    int bestHeaderScore = -1;
                    List<string[]> splitLinesChosen = null!;

                    for (int si = 0; si < candidates.Length; si++)
                    {
                        var sep = candidates[si];
                        var splitLines = lines.Select(l => l.Split(sep)).ToList();
                        int maxCols = splitLines.Max(a => a.Length);
                        int maxSearchRows = Math.Min(30, splitLines.Count);
                        int localBestScore = -1;
                        int localBestRow = 0;
                        for (int hr = 0; hr < maxSearchRows; hr++)
                        {
                            var parts = splitLines[hr];
                            int score = 0;
                            for (int c = 0; c < parts.Length; c++)
                            {
                                var hv = Normalize(parts[c]);
                                foreach (var kwList in headerToKeywords.Values)
                                {
                                    if (kwList.Any(k => Normalize(k).Length > 0 && hv.Contains(Normalize(k))))
                                    {
                                        score++;
                                        break;
                                    }
                                }
                            }
                            if (score > localBestScore)
                            {
                                localBestScore = score;
                                localBestRow = hr;
                            }
                        }
                        if (localBestScore > bestHeaderScore)
                        {
                            bestHeaderScore = localBestScore;
                            chosenSepIndex = si;
                            bestHeaderRowIndex = localBestRow;
                            splitLinesChosen = splitLines;
                        }
                    }

                    if (bestHeaderScore <= 0)
                    {
                        var sep = lines[0].Contains(';') ? ';' : ',';
                        headers = lines[0].Split(sep).Select(h => h.Trim()).ToList();
                        for (int i = 1; i < lines.Count; i++)
                        {
                            var parts = lines[i].Split(sep);
                            rows.Add(parts);
                        }
                    }
                    else
                    {
                        // use chosen separator and header row
                        headers = splitLinesChosen[bestHeaderRowIndex].Select(h => h.Trim()).ToList();
                        for (int i = bestHeaderRowIndex + 1; i < splitLinesChosen.Count; i++)
                        {
                            rows.Add(splitLinesChosen[i]);
                        }
                        // if file has more lines beyond the ones we read, append them using chosen separator
                        if (!sr.EndOfStream)
                        {
                            var sep = candidates[chosenSepIndex];
                            while (!sr.EndOfStream)
                            {
                                var l = sr.ReadLine();
                                if (l == null) continue;
                                rows.Add(l.Split(sep));
                            }
                        }
                    }
                }

                if (headers.Count == 0 || rows.Count == 0)
                {
                    MessageBox.Show("Dosyada uygun veri bulunamadı.", "Hata", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                    return;
                }

                // Local mapping function: takes both the raw header and normalized header
                void ApplyColumnMapping(string rawHeader, string h, decimal val, UretimKayit kayit)
                {
                    // prepare rawLower for currency/symbol checks (use raw header because Normalize strips symbols)
                    var rawLower = (rawHeader ?? string.Empty).ToLowerInvariant();

                    // Direct guards for critical columns - if matched, write immediately and skip fuzzy scoring
                    try
                    {
                        bool containsIslenen = h.Contains("islenen") || rawLower.Contains("işlenen") || rawLower.Contains("islenen");
                        bool containsDomates = h.Contains("domatesten") || h.Contains("domates") || rawLower.Contains("domatesten") || rawLower.Contains("domates");
                        bool containsBiber = h.Contains("biber") || rawLower.Contains("biber");
                        bool containsAseptik = h.Contains("aseptik") || rawLower.Contains("aseptik");
                        bool containsUretimWord = h.Contains("uretim") || rawLower.Contains("üretim") || rawLower.Contains("uretim");
                        bool containsYapilanWord = h.Contains("yapilan") || rawLower.Contains("yapılan") || rawLower.Contains("yapilan");
                        bool containsKgToken = h.Contains("kg") || h.Contains("(kg)") || rawLower.Contains("(kg)");
                        bool hasYeniciftlikToken = h.Contains("yenicift") || rawLower.Contains("yenicift") || rawLower.Contains("yeniçift");
                        bool hasGonenToken = h.Contains("gonen") || rawLower.Contains("gonen") || rawLower.Contains("gönen");

                        // Bölgesel aseptik üretimler - öncelikli ham kontrol
                        if (hasYeniciftlikToken && containsDomates && containsAseptik)
                        {
                            kayit.YeniciftlikDomatestenUretim_KG = val;
                            return;
                        }
                        if (hasYeniciftlikToken && containsBiber && containsAseptik)
                        {
                            kayit.YeniciftlikBiberdenUretim_KG = val;
                            return;
                        }
                        if (hasGonenToken && containsDomates && containsAseptik)
                        {
                            kayit.GonenDomatestenUretim_KG = val;
                            return;
                        }
                        if (hasGonenToken && containsBiber && containsAseptik)
                        {
                            kayit.GonenBiberdenUretim_KG = val;
                            return;
                        }

                            // İşlenen domates / biber (direct guard)
                            if (containsIslenen && containsDomates)
                            {
                                kayit.IslenenDomates_KG = val;
                                return;
                            }
                            if (containsIslenen && containsBiber)
                            {
                                kayit.IslenenBiber_KG = val;
                                return;
                            }
                        // Ham aseptik (üretim kelimesi geçmeyen) domates/biber
                        if (containsAseptik && containsDomates && !containsBiber && !containsUretimWord)
                        {
                            kayit.AseptikDomates_KG = val;
                            return;
                        }
                        if (containsAseptik && containsBiber && !containsDomates && !containsUretimWord)
                        {
                            kayit.AseptikBiber_KG = val;
                            return;
                        }
                        // Domatesten yapılan üretim (normal, not aseptik or location-specific)
                        if (containsDomates && (containsUretimWord || containsYapilanWord || containsKgToken) && !containsAseptik && !containsBiber && !hasYeniciftlikToken && !hasGonenToken)
                        {
                            kayit.DomatestenUretim_KG = val;
                            return;
                        }

                        // Aseptik domatesten yapılan üretim
                        if (containsAseptik && containsDomates && containsUretimWord)
                        {
                            kayit.AseptikDomatestenUretim_KG = val;
                            return;
                        }

                        // Aseptik biberden yapılan üretim
                        if (containsAseptik && containsBiber && containsUretimWord)
                        {
                            kayit.AseptikBiberdenUretim_KG = val;
                            return;
                        }

                        // Bölgesel aseptik üretimler (aseptik bilgisi olmayan başlıklar için fallback)
                        bool hasYeniciftlik = hasYeniciftlikToken;
                        bool hasGonen = hasGonenToken;
                        if (hasYeniciftlik && containsDomates)
                        {
                            kayit.YeniciftlikDomatestenUretim_KG = val;
                            return;
                        }
                        if (hasYeniciftlik && containsBiber)
                        {
                            kayit.YeniciftlikBiberdenUretim_KG = val;
                            return;
                        }
                        if (hasGonen && containsDomates)
                        {
                            kayit.GonenDomatestenUretim_KG = val;
                            return;
                        }
                        if (hasGonen && containsBiber)
                        {
                            kayit.GonenBiberdenUretim_KG = val;
                            return;
                        }

                        // Toplam imalat
                        if (h.Contains("toplam") && h.Contains("imalat"))
                        {
                            kayit.ToplamImalat_KG = val;
                            return;
                        }
                            // Direct guard: explicit Elektrik Birim Maliyet headers with currency/unit disambiguation
                            if ((h.Contains("elektrik birim maliyet") || h.Contains("elektrikbirim maliyet") || h.Contains("elektrikbirim") || rawLower.Contains("elektrik birim maliyet"))
                                && (rawLower.Contains("tl") || rawLower.Contains("₺") || h.Contains("tl")))
                            {
                                // If header includes kwh -> it's TL per kWh (map to ElektrikBirimMaliyet_KWH)
                                if (h.Contains("kwh") || rawLower.Contains("/kwh") || rawLower.Contains("kwh"))
                                {
                                    kayit.ElektrikBirimMaliyet_KWH = val;
                                    return;
                                }

                                // If header includes kg -> it's TL per kg (map to ElektrikBirimMaliyet_TL)
                                if (h.Contains("kg") || rawLower.Contains("/kg") || h.Contains("/kg"))
                                {
                                    kayit.ElektrikBirimMaliyet_TL = val;
                                    return;
                                }

                                // Fallback: prefer TL per kg when ambiguous
                                kayit.ElektrikBirimMaliyet_TL = val;
                                return;
                            }
                    }
                    catch
                    {
                        // ignore guard errors and fall back to fuzzy mapping
                    }

                    // Scoring-based fuzzy mapping
                    var scores = new Dictionary<string, int>();
                    foreach (var k in headerToKeywords.Keys) scores[k] = 0;

                    if (h.Contains("kwh"))
                    {
                        if (h.Contains("elektrik")) scores["elektrik_kwh"] += 5;
                        if (h.Contains("dogalgaz")) scores["dogalgaz_kwh"] += 5;
                        if (h.Contains("kg") || h.Contains("/kg") || h.Contains("birim")) scores["elektrik_kwh"] -= 1;
                    }
                    if (h.Contains("sm3") || h.Contains("stdm3")) scores["dogalgaz_sm3"] += 8;
                    if (h.Contains("tuketim") || h.Contains("tüketim"))
                    {
                        scores["elektrik_kwh"] += 4;
                        scores["dogalgaz_sm3"] += 4;
                    }
                    // Note: check both normalized `h` and raw header for currency symbols like '₺' or literal 'tl'
                    if (h.Contains("maliyet") || rawLower.Contains("tl") || rawLower.Contains("₺") || h.Contains("tutar"))
                    {
                        scores["elektrik_maliyet_tl"] += 6;
                        scores["dogalgaz_birim_tl"] += 6;
                    }
                    if (h.Contains("maliyet") && (h.Contains("sm3") || h.Contains("sm³") || h.Contains("stdm3")))
                    {
                        if (scores.ContainsKey("dogalgaz_birim_maliyet_sm3kg")) scores["dogalgaz_birim_maliyet_sm3kg"] += 10;
                        if (scores.ContainsKey("dogalgaz_sm3")) scores["dogalgaz_sm3"] -= 6;
                    }
                    if (h.Contains("maliyet") && (rawLower.Contains("tl") || rawLower.Contains("₺") || h.Contains("tl")))
                    {
                        // If the header explicitly references doğalgaz / sm3, prefer the doğalgaz TL-per-kg keys
                        if (h.Contains("dogalgaz") || h.Contains("doğalgaz") || h.Contains("sm3") || h.Contains("stdm3"))
                        {
                            if (scores.ContainsKey("dogalgaz_birim_maliyet_tlkg")) scores["dogalgaz_birim_maliyet_tlkg"] += 10;
                            if (scores.ContainsKey("dogalgaz_birim_tl")) scores["dogalgaz_birim_tl"] += 2;
                        }
                        // If the header references elektrik / kwh, prefer the elektrik TL-per-kg keys
                        else if (h.Contains("elektrik") || h.Contains("kwh"))
                        {
                            if (scores.ContainsKey("elektrik_birim_maliyet_tlkg")) scores["elektrik_birim_maliyet_tlkg"] += 10;
                            if (scores.ContainsKey("elektrik_maliyet_tl")) scores["elektrik_maliyet_tl"] += 2;
                        }
                        else
                        {
                            // Generic TL maliyet header — split modest boosts so fuzzy matching can disambiguate using other tokens
                            if (scores.ContainsKey("dogalgaz_birim_maliyet_tlkg")) scores["dogalgaz_birim_maliyet_tlkg"] += 4;
                            if (scores.ContainsKey("elektrik_birim_maliyet_tlkg")) scores["elektrik_birim_maliyet_tlkg"] += 4;
                            if (scores.ContainsKey("dogalgaz_birim_tl")) scores["dogalgaz_birim_tl"] += 1;
                            if (scores.ContainsKey("elektrik_maliyet_tl")) scores["elektrik_maliyet_tl"] += 1;
                        }
                    }
                    // Explicit TL per kWh (e.g. "Elektrik Birim Maliyet (TL/kWh)")
                    if (h.Contains("maliyet") && h.Contains("kwh") && (rawLower.Contains("tl") || rawLower.Contains("₺") || h.Contains("tl")))
                    {
                        if (scores.ContainsKey("elektrik_birim_maliyet_tlkwh")) scores["elektrik_birim_maliyet_tlkwh"] += 12;
                        if (scores.ContainsKey("elektrik_maliyet_tl")) scores["elektrik_maliyet_tl"] += 2;
                    }
                    if (h.Contains("birim") && h.Contains("kwh")) scores["elektrik_kwh"] += 1;
                    // Stronger boost for explicit "Elektrik Birim Maliyet (KWH/KG)" style headers
                    if (h.Contains("birim") && h.Contains("kwh") && h.Contains("kg"))
                    {
                        if (scores.ContainsKey("elektrik_birim_maliyet_kwhkg")) scores["elektrik_birim_maliyet_kwhkg"] += 10;
                    }
                    // Stronger boost for explicit "Elektrik Birim Maliyet (TL/KG)" style headers
                    if (h.Contains("birim") && (h.Contains("tl") || h.Contains("₺")) && h.Contains("kg"))
                    {
                        if (scores.ContainsKey("elektrik_birim_maliyet_tlkg")) scores["elektrik_birim_maliyet_tlkg"] += 10;
                    }

                    if (h.Contains("yenicift") || rawLower.Contains("yenicift") || rawLower.Contains("yeniçift"))
                    {
                        if (scores.ContainsKey("aseptik_domates_uretim")) scores["aseptik_domates_uretim"] += 2;
                        if (scores.ContainsKey("aseptik_biber_uretim")) scores["aseptik_biber_uretim"] += 2;
                        if (scores.ContainsKey("yeniciftlik_domatesten_uretim")) scores["yeniciftlik_domatesten_uretim"] += 6;
                        if (scores.ContainsKey("yeniciftlik_biberden_uretim")) scores["yeniciftlik_biberden_uretim"] += 6;
                    }
                    if (h.Contains("gonen") || rawLower.Contains("gonen") || rawLower.Contains("gönen"))
                    {
                        if (scores.ContainsKey("aseptik_domates_uretim")) scores["aseptik_domates_uretim"] += 2;
                        if (scores.ContainsKey("aseptik_biber_uretim")) scores["aseptik_biber_uretim"] += 2;
                        if (scores.ContainsKey("gonen_domatesten_uretim")) scores["gonen_domatesten_uretim"] += 6;
                        if (scores.ContainsKey("gonen_biberden_uretim")) scores["gonen_biberden_uretim"] += 6;
                    }

                    foreach (var kv in headerToKeywords)
                    {
                        var key = kv.Key;
                        foreach (var kw in kv.Value)
                        {
                            var nk = Normalize(kw);
                            if (string.IsNullOrEmpty(nk)) continue;
                            if (h.Contains(nk)) scores[key] += 3;
                        }
                    }

                    var best = scores.OrderByDescending(p => p.Value).FirstOrDefault();
                    if (best.Value > 0)
                    {
                        switch (best.Key)
                        {
                            case "dogalgaz_sm3": kayit.DogalgazTuketimi_SM3 = val; break;
                            case "dogalgaz_kwh": kayit.DogalgazTuketimi_KWH = val; break;
                            case "dogalgaz_birim_tl": kayit.DogalgazBirimMaliyet_TL = val; break;
                            case "dogalgaz_birim_maliyet_sm3kg": kayit.DogalgazBirimMaliyet_SM3 = val; break;
                            case "dogalgaz_birim_maliyet_tlkg": kayit.DogalgazBirimMaliyet_TL = val; break;
                            case "elektrik_kwh": kayit.ElektrikTuketimi_KWH = val; break;
                            case "elektrik_maliyet_tl": kayit.ElektrikMaliyet_TL = val; break;
                            case "elektrik_birim_maliyet_kwhkg": kayit.ElektrikBirimMaliyet_KWH = val; break;
                            case "elektrik_birim_maliyet_tlkg": kayit.ElektrikBirimMaliyet_TL = val; break;
                            case "elektrik_birim_maliyet_tlkwh": kayit.ElektrikBirimMaliyet_KWH = val; break;
                            case "domatesten_uretim": kayit.DomatestenUretim_KG = val; break;
                            case "biberden_uretim": kayit.BiberdenUretim_KG = val; break;
                            case "islenen_domates": kayit.IslenenDomates_KG = val; break;
                            case "islenen_biber": kayit.IslenenBiber_KG = val; break;
                            case "aseptik_domates_uretim": kayit.AseptikDomatestenUretim_KG = val; break;
                            case "aseptik_biber_uretim": kayit.AseptikBiberdenUretim_KG = val; break;
                            case "aseptik_domates": kayit.AseptikDomates_KG = val; break;
                            case "aseptik_biber": kayit.AseptikBiber_KG = val; break;
                            case "yeniciftlik_domatesten_uretim": kayit.YeniciftlikDomatestenUretim_KG = val; break;
                            case "yeniciftlik_biberden_uretim": kayit.YeniciftlikBiberdenUretim_KG = val; break;
                            case "gonen_domatesten_uretim": kayit.GonenDomatestenUretim_KG = val; break;
                            case "gonen_biberden_uretim": kayit.GonenBiberdenUretim_KG = val; break;
                            case "toplam_imalat": kayit.ToplamImalat_KG = val; break;
                            case "gercek_domates_randimani": kayit.GercekDomatesRandimani = val; break;
                            case "gercek_biber_randimani": kayit.GercekBiberRandimani = val; break;
                        }
                    }
                }

                int updated = 0;
                foreach (var row in rows)
                {
                    if (row.Length == 0) continue;
                    var dateStr = row[0];
                    if (string.IsNullOrWhiteSpace(dateStr)) continue;
                    if (!DateTime.TryParse(dateStr, System.Globalization.CultureInfo.GetCultureInfo("tr-TR"), System.Globalization.DateTimeStyles.None, out var tarih))
                    {
                        if (!DateTime.TryParse(dateStr, out tarih)) continue;
                    }

                    var kayit = _db.TariheGoreGetir(tarih.Date);
                    bool created = false;
                    if (kayit == null)
                    {
                        kayit = new UretimKayit
                        {
                            Tarih = tarih.Date,
                            ElektrikTuketimi_KWH = 0,
                            DogalgazTuketimi_SM3 = 0,
                            DogalgazTuketimi_KWH = 0,
                            IslenenDomates_KG = 0,
                            IslenenBiber_KG = 0,
                            DomatestenUretim_KG = 0,
                            BiberdenUretim_KG = 0,
                            AseptikDomates_KG = 0,
                            AseptikBiber_KG = 0,
                            AseptikDomatestenUretim_KG = 0,
                            AseptikBiberdenUretim_KG = 0,
                            YeniciftlikDomatestenUretim_KG = 0,
                            GonenDomatestenUretim_KG = 0,
                            YeniciftlikBiberdenUretim_KG = 0,
                            GonenBiberdenUretim_KG = 0,
                            ToplamImalat_KG = 0,
                            DogalgazBirimMaliyet_SM3 = 0,
                            DogalgazBirimMaliyet_TL = 0,
                            ElektrikBirimMaliyet_KWH = 0,
                            ElektrikMaliyet_TL = 0,
                            GercekDomatesRandimani = 0,
                            GercekBiberRandimani = 0
                        };
                        created = true;
                    }

                        // For each column (starting from index 1) try to map header -> property
                        for (int c = 1; c < Math.Min(headers.Count, row.Length); c++)
                        {
                            var rawHeader = headers[c] ?? string.Empty;
                            var h = Normalize(rawHeader);
                            var cell = row[c];
                            var val = ParseNumericString(cell);

                            ApplyColumnMapping(rawHeader, h, val, kayit);
                        }

                    // After applying columns, update derived fields if needed (e.g., unit costs) - keep existing logic minimal
                    if (kayit.ToplamImalat_KG > 0 && kayit.DogalgazTuketimi_SM3 > 0)
                    {
                        kayit.DogalgazBirimMaliyet_SM3 = kayit.DogalgazTuketimi_SM3 / kayit.ToplamImalat_KG;
                    }

                    if (created)
                    {
                        _db.KayitEkle(kayit);
                    }
                    else
                    {
                        _db.KayitGuncelle(kayit);
                    }

                    updated++;
                }

                MessageBox.Show($"İçeriden {updated} kayıt güncellendi.", "Tamam", MessageBoxButtons.OK, MessageBoxIcon.Information);
                if (updated > 0) KayitlariYukle();
            }
            catch (Exception ex)
            {
                MessageBox.Show($"Dosya yükleme hatası: {ex.Message}", "Hata", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        

        private void BtnExcel_Click(object? sender, EventArgs e)
        {
            try
            {
                using var saveDialog = new SaveFileDialog
                {
                    Filter = "Excel Dosyası (*.xlsx)|*.xlsx|Styled HTML (Excel ile açılabilir) (*.html)|*.html|CSV dosyası (*.csv)|*.csv",
                    Title = "Excel/CSV'e Aktar",
                    FileName = $"Uretim Raporu {DateTime.Now:yyyy.MM.dd}",
                    DefaultExt = "xlsx",
                    AddExtension = true
                };

                if (saveDialog.ShowDialog() != DialogResult.OK)
                    return;

                var filePath = saveDialog.FileName;
                var ext = Path.GetExtension(filePath).ToLowerInvariant();

                if (ext == ".xlsx")
                {
                    using var wb = new XLWorkbook();
                    var ws = wb.Worksheets.Add("Uretim Raporu");

                    // Başlık satırı yaz
                    int col = 1;
                    foreach (DataGridViewColumn c in dgvKayitlar.Columns)
                    {
                        if (!c.Visible) continue;
                        ws.Cell(1, col).Value = c.HeaderText;
                        col++;
                    }

                    // Veriler
                    int row = 2;
                    foreach (DataGridViewRow r in dgvKayitlar.Rows)
                    {
                        if (r.IsNewRow) continue;
                        col = 1;
                        foreach (DataGridViewColumn c in dgvKayitlar.Columns)
                        {
                            if (!c.Visible) continue;
                            var val = r.Cells[c.Index].Value;
                            ws.Cell(row, col).Value = val?.ToString() ?? "";
                            col++;
                        }
                        row++;
                    }

                    // Stil: başlıklar
                    var headerRange = ws.Range(1, 1, 1, ws.LastColumnUsed().ColumnNumber());
                    headerRange.Style.Fill.BackgroundColor = XLColor.FromHtml("#006400"); // koyu yeşil
                    headerRange.Style.Font.FontColor = XLColor.White;
                    headerRange.Style.Font.SetBold();
                    // Center header text vertically and horizontally and enable wrap so long headers fit
                    try
                    {
                        headerRange.Style.Alignment.Vertical = ClosedXML.Excel.XLAlignmentVerticalValues.Center;
                        headerRange.Style.Alignment.Horizontal = ClosedXML.Excel.XLAlignmentHorizontalValues.Center;
                        headerRange.Style.Alignment.WrapText = true;
                        // Auto-adjust header row height so wrapped text is visible
                        ws.Row(1).AdjustToContents();
                    }
                    catch
                    {
                        // ignore if style adjustments fail on some environments
                    }

                    // Toplam satır index'i (varsayımsal: son satır) ve stil uygula
                    var totalRowIndex = ws.LastRowUsed().RowNumber();
                    var totalRange = ws.Range(totalRowIndex, 1, totalRowIndex, ws.LastColumnUsed().ColumnNumber());
                    totalRange.Style.Fill.BackgroundColor = XLColor.FromHtml("#007BFF"); // mavi
                    totalRange.Style.Font.FontColor = XLColor.White;
                    totalRange.Style.Font.SetBold();

                    // Sütun genişliklerini DataGridView'den al
                    int xcol = 1;
                    foreach (DataGridViewColumn c in dgvKayitlar.Columns)
                    {
                        if (!c.Visible) continue;
                        // Sütun genişliği çarpanı artırıldı, böylece Excel'de açıldığında daha geniş görünür
                        double excelWidth = Math.Max(8, c.Width * 0.18);
                        ws.Column(xcol).Width = excelWidth;
                        xcol++;
                    }

                    // Başlık yüksekliğini biraz artır (sarmalı başlıkların daha iyi görünmesi için)
                    ws.Row(1).Height = 48;

                    // Add visible borders around the whole table so Excel shows a clear frame
                    try
                    {
                        var lastColUsed = ws.LastColumnUsed().ColumnNumber();
                        var lastRowUsed = ws.LastRowUsed().RowNumber();
                        var fullRange = ws.Range(1, 1, lastRowUsed, lastColUsed);
                        fullRange.Style.Border.OutsideBorder = ClosedXML.Excel.XLBorderStyleValues.Thick;
                        fullRange.Style.Border.InsideBorder = ClosedXML.Excel.XLBorderStyleValues.Thin;
                        // Set border colors to a visible light gray so frame is seen in Excel
                        fullRange.Style.Border.OutsideBorderColor = XLColor.LightGray;
                        fullRange.Style.Border.InsideBorderColor = XLColor.LightGray;
                    }
                    catch
                    {
                        // ignore if LastRow/LastColumn not available
                    }

                    wb.SaveAs(filePath);
                    MessageBox.Show("Excel dosyası kaydedildi.", "Tamam", MessageBoxButtons.OK, MessageBoxIcon.Information);
                }
                else if (ext == ".html")
                {
                    // Build simple HTML table with inline styling so Excel will open it and show colors
                    var sb = new System.Text.StringBuilder();
                    sb.AppendLine("<!DOCTYPE html>");
                    sb.AppendLine("<html><head><meta charset='utf-8' /><title>Üretim Raporu</title>");
                    sb.AppendLine("<style>");
                    sb.AppendLine("table{border-collapse:collapse;width:100%;font-family:Segoe UI, Arial, sans-serif;font-size:12px;table-layout:fixed;} ");
                    sb.AppendLine("th{background:#006400;color:#ffffff;padding:8px;text-align:left;border:1px solid #dddddd;word-wrap:break-word;white-space:normal;} ");
                    sb.AppendLine("td{padding:6px;border:1px solid #dddddd;word-wrap:break-word;white-space:normal;overflow:hidden;text-overflow:ellipsis;} ");
                    sb.AppendLine("tr.total{background:#007BFF;color:#ffffff;font-weight:bold;} ");
                    sb.AppendLine("</style>");
                    sb.AppendLine("</head><body>");
                    sb.AppendLine("<table>");
                    sb.AppendLine("<thead><tr>");

                    // headers
                    foreach (DataGridViewColumn c in dgvKayitlar.Columns)
                    {
                        if (!c.Visible) continue;
                        var headerText = c.HeaderText ?? string.Empty;
                        int widthPx;
                        try
                        {
                            using var bmp = new Bitmap(1, 1);
                            using var g = Graphics.FromImage(bmp);
                            // Match visual style: Segoe UI, bold, approximate pixel size
                            using var hdrFont = new Font("Segoe UI", 12, FontStyle.Bold, GraphicsUnit.Pixel);
                            var sizeF = g.MeasureString(headerText, hdrFont);
                            widthPx = (int)Math.Ceiling(sizeF.Width) + 24; // padding
                        }
                        catch
                        {
                            // fallback to simple heuristic
                            widthPx = Math.Max(80, headerText.Length * 9 + 24);
                        }
                        // clamp to sensible bounds
                        widthPx = Math.Max(80, Math.Min(520, widthPx));
                        sb.Append("<th style=\"");
                        sb.Append($"width:{widthPx}px;\"");
                        sb.Append(">");
                        sb.Append(System.Net.WebUtility.HtmlEncode(headerText));
                        sb.AppendLine("</th>");
                    }

                    sb.AppendLine("</tr></thead>");
                    sb.AppendLine("<tbody>");

                    // rows
                    foreach (DataGridViewRow r in dgvKayitlar.Rows)
                    {
                        if (r.IsNewRow) continue;
                        var isTotal = (r.Tag != null && r.Tag is int t && t == -1);
                        sb.Append(isTotal ? "<tr class=\"total\">" : "<tr>");
                        foreach (DataGridViewColumn c in dgvKayitlar.Columns)
                        {
                            if (!c.Visible) continue;
                            var val = r.Cells[c.Index].Value?.ToString() ?? "";
                            sb.Append("<td>");
                            sb.Append(System.Net.WebUtility.HtmlEncode(val));
                            sb.AppendLine("</td>");
                        }
                        sb.AppendLine("</tr>");
                    }

                    sb.AppendLine("</tbody></table>");
                    sb.AppendLine("</body></html>");

                    System.IO.File.WriteAllText(filePath, sb.ToString(), System.Text.Encoding.UTF8);
                    MessageBox.Show("Styled HTML dosyası kaydedildi. Bu dosyayı Excel ile açabilirsiniz.", "Tamam", MessageBoxButtons.OK, MessageBoxIcon.Information);
                }
                else
                {
                    // CSV fallback (UTF8 BOM + system list separator)
                    using var writer = new System.IO.StreamWriter(filePath, false, new System.Text.UTF8Encoding(encoderShouldEmitUTF8Identifier: true));
                    var sep = System.Globalization.CultureInfo.CurrentCulture.TextInfo.ListSeparator ?? ";";
                    var headers = dgvKayitlar.Columns.Cast<DataGridViewColumn>().Where(c => c.Visible).Select(c => c.HeaderText);
                    writer.WriteLine(string.Join(sep, headers));
                    foreach (DataGridViewRow row in dgvKayitlar.Rows)
                    {
                        if (row.IsNewRow) continue;
                        var cells = row.Cells.Cast<DataGridViewCell>().Where(c => dgvKayitlar.Columns[c.ColumnIndex].Visible).Select(c => (c.Value?.ToString() ?? "").Replace("\r"," ").Replace("\n"," "));
                        writer.WriteLine(string.Join(sep, cells));
                    }
                    writer.Flush();
                    writer.Close();

                    // Additionally create an XLSX sibling file so Excel opens with matching column widths and styling
                    try
                    {
                        var xlsxPath = Path.ChangeExtension(filePath, ".xlsx");
                        using var wb2 = new XLWorkbook();
                        var ws2 = wb2.Worksheets.Add("Uretim Raporu");

                        // headers
                        int ccol = 1;
                        foreach (DataGridViewColumn c in dgvKayitlar.Columns)
                        {
                            if (!c.Visible) continue;
                            ws2.Cell(1, ccol).Value = c.HeaderText;
                            ccol++;
                        }

                        // data rows
                        int rrow = 2;
                        foreach (DataGridViewRow r in dgvKayitlar.Rows)
                        {
                            if (r.IsNewRow) continue;
                            ccol = 1;
                            foreach (DataGridViewColumn c in dgvKayitlar.Columns)
                            {
                                if (!c.Visible) continue;
                                ws2.Cell(rrow, ccol).Value = r.Cells[c.Index].Value?.ToString() ?? "";
                                ccol++;
                            }
                            rrow++;
                        }

                        // Style header and total (if any)
                        var headerRange2 = ws2.Range(1, 1, 1, ws2.LastColumnUsed().ColumnNumber());
                        headerRange2.Style.Fill.BackgroundColor = XLColor.FromHtml("#006400");
                        headerRange2.Style.Font.FontColor = XLColor.White;
                        headerRange2.Style.Font.SetBold();
                        // Center header text and wrap in sibling XLSX
                        try
                        {
                            headerRange2.Style.Alignment.Vertical = ClosedXML.Excel.XLAlignmentVerticalValues.Center;
                            headerRange2.Style.Alignment.Horizontal = ClosedXML.Excel.XLAlignmentHorizontalValues.Center;
                            headerRange2.Style.Alignment.WrapText = true;
                            ws2.Row(1).AdjustToContents();
                        }
                        catch
                        {
                        }

                        var totalRowIndex2 = ws2.LastRowUsed().RowNumber();
                        var totalRange2 = ws2.Range(totalRowIndex2, 1, totalRowIndex2, ws2.LastColumnUsed().ColumnNumber());
                        totalRange2.Style.Fill.BackgroundColor = XLColor.FromHtml("#007BFF");
                        totalRange2.Style.Font.FontColor = XLColor.White;
                        totalRange2.Style.Font.SetBold();

                        // set column widths based on DataGridView widths
                        int xcol2 = 1;
                        foreach (DataGridViewColumn c in dgvKayitlar.Columns)
                        {
                            if (!c.Visible) continue;
                            // CSV için oluşturulan sibling XLSX'te de daha geniş sütun kullan
                            double excelWidth = Math.Max(8, c.Width * 0.18);
                            ws2.Column(xcol2).Width = excelWidth;
                            xcol2++;
                        }

                        // Başlık yüksekliğini artır
                        ws2.Row(1).Height = 48;
                        // Add visible borders around the whole table in the sibling xlsx as well
                        try
                        {
                            var lastColUsed2 = ws2.LastColumnUsed().ColumnNumber();
                            var lastRowUsed2 = ws2.LastRowUsed().RowNumber();
                            var fullRange2 = ws2.Range(1, 1, lastRowUsed2, lastColUsed2);
                            fullRange2.Style.Border.OutsideBorder = ClosedXML.Excel.XLBorderStyleValues.Thick;
                            fullRange2.Style.Border.InsideBorder = ClosedXML.Excel.XLBorderStyleValues.Thin;
                            // Set border colors to a visible light gray so frame is seen in Excel
                            fullRange2.Style.Border.OutsideBorderColor = XLColor.LightGray;
                            fullRange2.Style.Border.InsideBorderColor = XLColor.LightGray;
                        }
                        catch
                        {
                            // ignore
                        }

                        wb2.SaveAs(xlsxPath);
                        MessageBox.Show($"CSV dosyası ve Excel uyumlu dosya oluşturuldu:\n{filePath}\n{xlsxPath}", "Tamam", MessageBoxButtons.OK, MessageBoxIcon.Information);
                    }
                    catch
                    {
                        MessageBox.Show("CSV dosyası oluşturuldu. (Excel uyumlu ek dosya oluşturulamadı.)", "Tamam", MessageBoxButtons.OK, MessageBoxIcon.Information);
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show($"Hata: {ex.Message}", "Hata", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        private void DgvKayitlar_CellDoubleClick(object? sender, DataGridViewCellEventArgs e)
        {
            if (e.RowIndex < 0) return;

            var row = dgvKayitlar.Rows[e.RowIndex];

            // Toplam satırına tıklandıysa işlem yapma
            if (row.Tag != null && (int)row.Tag == -1)
            {
                return;
            }

            // Id'yi Tag'den al
            if (row.Tag == null) return;
            _seciliKayitId = (int)row.Tag;

            // Saf şekilde Tarih değerini al ve DateTimePicker'a uygula (boş/"silinmiş" tarihler DateTime.MinValue olur)
            var cellTarih = row.Cells["Tarih"].Value;
            DateTime tarihDeger;
            if (cellTarih == null)
            {
                tarihDeger = DateTime.Now;
            }
            else if (cellTarih is DateTime dt)
            {
                tarihDeger = dt;
            }
            else if (!DateTime.TryParse(cellTarih.ToString(), out tarihDeger))
            {
                tarihDeger = DateTime.Now;
            }

            if (tarihDeger == DateTime.MinValue)
                dtpTarih.Value = DateTime.Now;
            else
                dtpTarih.Value = tarihDeger;

            // Sayısal değerleri parse et (string olarak geliyor artık)
            txtIslenenDomates.Text = ParseGridValue(row.Cells["IslenenDomates_KG"].Value);
            txtIslenenBiber.Text = ParseGridValue(row.Cells["IslenenBiber_KG"].Value);
            txtDomatestenUretim.Text = ParseGridValue(row.Cells["DomatestenUretim_KG"].Value);
            txtBiberdenUretim.Text = ParseGridValue(row.Cells["BiberdenUretim_KG"].Value);
            txtAseptikDomates.Text = ParseGridValue(row.Cells["AseptikDomates_KG"].Value);
            txtAseptikBiber.Text = ParseGridValue(row.Cells["AseptikBiber_KG"].Value);
            txtAseptikDomatestenUretim.Text = ParseGridValue(row.Cells["AseptikDomatestenUretim_KG"].Value);
            txtAseptikBiberdenUretim.Text = ParseGridValue(row.Cells["AseptikBiberdenUretim_KG"].Value);
            if (dgvKayitlar.Columns["YeniciftlikDomatestenUretim_KG"] != null)
                _yeniciftlikDomatestenUretim = ParseDecimal(row.Cells["YeniciftlikDomatestenUretim_KG"].Value?.ToString() ?? "0");
            if (dgvKayitlar.Columns["GonenDomatestenUretim_KG"] != null)
                _gonenDomatestenUretim = ParseDecimal(row.Cells["GonenDomatestenUretim_KG"].Value?.ToString() ?? "0");
            if (dgvKayitlar.Columns["YeniciftlikBiberdenUretim_KG"] != null)
                _yeniciftlikBiberdenUretim = ParseDecimal(row.Cells["YeniciftlikBiberdenUretim_KG"].Value?.ToString() ?? "0");
            if (dgvKayitlar.Columns["GonenBiberdenUretim_KG"] != null)
                _gonenBiberdenUretim = ParseDecimal(row.Cells["GonenBiberdenUretim_KG"].Value?.ToString() ?? "0");
        }

        // Fareyle sürükleyerek DataGridView içinde pan yapmayı sağlayan event handlerlar
        private void DgvKayitlar_MouseDown(object? sender, MouseEventArgs e)
        {
            if (e.Button != MouseButtons.Left) return;
            _isPanning = true;
            _panStartPoint = e.Location;
            try
            {
                _panStartFirstCol = dgvKayitlar.FirstDisplayedScrollingColumnIndex;
            }
            catch
            {
                _panStartFirstCol = 0;
            }
            try
            {
                _panStartFirstRow = dgvKayitlar.FirstDisplayedScrollingRowIndex;
            }
            catch
            {
                _panStartFirstRow = 0;
            }
            try
            {
                _panStartHScroll = dgvKayitlar.HorizontalScrollingOffset;
            }
            catch
            {
                _panStartHScroll = 0;
            }
            Cursor.Current = Cursors.Hand;
        }

        private void DgvKayitlar_MouseMove(object? sender, MouseEventArgs e)
        {
            if (!_isPanning) return;
            // Hesaplama: hareket edilen pikselleri kullanarak doğrudan yatay pixel kaydırma uygula
            int dx = e.Location.X - _panStartPoint.X;
            int dy = e.Location.Y - _panStartPoint.Y;

            // Yatay: sütun bazlı kaydırma (dikeydeki satır yaklaşımına benzer)
            try
            {
                // Ortalama sütun genişliğini al ve kaydırılacak sütun sayısını hesapla
                int avgColWidth = dgvKayitlar.Columns.Count > 0 ? (int)dgvKayitlar.Columns.Cast<DataGridViewColumn>().Average(c => c.Width) : 80;
                int shiftCols = 0;
                if (avgColWidth > 0)
                    shiftCols = (int)Math.Round((double)dx / avgColWidth);

                int newFirstCol = _panStartFirstCol - shiftCols;
                newFirstCol = Math.Max(0, Math.Min(Math.Max(0, dgvKayitlar.Columns.Count - 1), newFirstCol));
                try { dgvKayitlar.FirstDisplayedScrollingColumnIndex = newFirstCol; }
                catch
                {
                    // Eğer FirstDisplayedScrollingColumnIndex desteklenmezse, pixel-offset fallback
                    try
                    {
                        int totalWidth = dgvKayitlar.Columns.Cast<DataGridViewColumn>().Sum(c => c.Width);
                        int maxOffset = Math.Max(0, totalWidth - dgvKayitlar.ClientSize.Width);
                        int newH = _panStartHScroll - dx;
                        if (newH < 0) newH = 0;
                        if (newH > maxOffset) newH = maxOffset;
                        dgvKayitlar.HorizontalScrollingOffset = newH;
                    }
                    catch
                    {
                        // ignore
                    }
                }
            }
            catch
            {
                // ignore if not supported
            }

            // Dikey: satır bazında kaydırma (eski yaklaşım)
            int avgRowHeight = dgvKayitlar.RowCount > 0 ? (int)dgvKayitlar.Rows.Cast<DataGridViewRow>().Average(r => r.Height) : 20;
            int shiftRows = 0;
            if (avgRowHeight > 0)
                shiftRows = (int)Math.Round((double)dy / avgRowHeight);

            int newFirstRow = _panStartFirstRow - shiftRows;
            newFirstRow = Math.Max(0, Math.Min(Math.Max(0, dgvKayitlar.RowCount - 1), newFirstRow));
            try { dgvKayitlar.FirstDisplayedScrollingRowIndex = newFirstRow; } catch { }
        }

        private void DgvKayitlar_MouseUp(object? sender, MouseEventArgs e)
        {
            if (e.Button != MouseButtons.Left) return;
            _isPanning = false;
            Cursor.Current = Cursors.Default;
        }

        private void DgvKayitlar_MouseLeave(object? sender, EventArgs e)
        {
            // Fare dışarı çıkarsa pan modunu kapat
            _isPanning = false;
            Cursor.Current = Cursors.Default;
        }

        private string ParseGridValue(object? value)
        {
            if (value == null) return "0";
            return value.ToString() ?? "0";
        }

        private void KayitlariYukle()
        {
            try
            {
                var kayitlar = _db.TumKayitlariGetir();
                KayitlariGoster(kayitlar);
            }
            catch (SqliteException ex)
            {
                MessageBox.Show(
                    "Yerel veritabanına erişilemedi.\n\nDetay: " + ex.Message,
                    "Veritabanı Bağlantı Hatası",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Error);
            }
            catch (Exception ex)
            {
                MessageBox.Show(
                    "Kayıtlar yüklenirken beklenmeyen bir hata oluştu: " + ex.Message,
                    "Uygulama Hatası",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Error);
            }
        }

        private void KayitlariGoster(List<UretimKayit> kayitlar)
        {
            // Toplam hesapla ve toplam satırı ekle
            ToplamSatiriEkle(kayitlar);
        }

        private void ToplamSatiriEkle(List<UretimKayit> kayitlar)
        {
            if (kayitlar == null || kayitlar.Count == 0)
            {
                lblToplamKG.Text = "Toplam İmalat: 0 KG";
                dgvKayitlar.Rows.Clear();
                dgvKayitlar.Columns.Clear();
                return;
            }

            // Toplamları hesapla
            var toplamElektrik_KWH = kayitlar.Sum(k => k.ElektrikTuketimi_KWH);
            var toplamDogalgaz_SM3 = kayitlar.Sum(k => k.DogalgazTuketimi_SM3);
            var toplamDogalgaz_KWH = kayitlar.Sum(k => k.DogalgazTuketimi_KWH);
            var toplamIslenenDomates = kayitlar.Sum(k => k.IslenenDomates_KG);
            var toplamIslenenBiber = kayitlar.Sum(k => k.IslenenBiber_KG);
            var toplamDomatestenUretim = kayitlar.Sum(k => k.DomatestenUretim_KG);
            var toplamBiberdenUretim = kayitlar.Sum(k => k.BiberdenUretim_KG);
            var toplamAseptikDomates = kayitlar.Sum(k => k.AseptikDomates_KG);
            var toplamAseptikBiber = kayitlar.Sum(k => k.AseptikBiber_KG);
            var toplamAseptikDomatestenUretim = kayitlar.Sum(k => k.AseptikDomatestenUretim_KG);
            var toplamAseptikBiberdenUretim = kayitlar.Sum(k => k.AseptikBiberdenUretim_KG);
            var toplamYeniciftlikDomates = kayitlar.Sum(k => k.YeniciftlikDomatestenUretim_KG);
            var toplamGonenDomates = kayitlar.Sum(k => k.GonenDomatestenUretim_KG);
            var toplamYeniciftlikBiber = kayitlar.Sum(k => k.YeniciftlikBiberdenUretim_KG);
            var toplamGonenBiber = kayitlar.Sum(k => k.GonenBiberdenUretim_KG);
            var toplamImalat = kayitlar.Sum(k => k.ToplamImalat_KG);
            var toplamElektrikMaliyet = kayitlar.Sum(k => k.ElektrikBirimMaliyet_TL);
            decimal ortElektrikBirimTL = 0m; // will compute after toplamElektrikTutar is available

            // Ortalama birim maliyet hesaplamaları (sadece değeri olan günlerin ortalaması)
            // Compute aggregate unit costs using totals (total consumption / total imalat)
            var ortDogalgazBirimSM3 = toplamImalat > 0 ? toplamDogalgaz_SM3 / toplamImalat : 0m;
            decimal ortDogalgazBirimTL = 0m; // will compute after toplamDogalgazTutar is available
            // Elektrik unit costs using totals: kWh per KG and TL per KG (TL calculated after toplamElektrikTutar)
            var ortElektrikBirimKWH = toplamImalat > 0 ? toplamElektrik_KWH / toplamImalat : 0m;

            // Gerçek randımanları toplamlar üzerinden hesapla (işlenen / (normal üretim + aseptik aynı kaynaktan))
            var domatesDenomToplam = toplamDomatestenUretim + toplamAseptikDomates;
            var ortGercekDomatesRandimani = domatesDenomToplam > 0 ? toplamIslenenDomates / domatesDenomToplam : 0m;

            var biberDenomToplam = toplamBiberdenUretim + toplamAseptikBiber;
            var ortGercekBiberRandimani = biberDenomToplam > 0 ? toplamIslenenBiber / biberDenomToplam : 0m;

            // DataGridView'a toplam satırı ekle (AllowUserToAddRows kapalı olduğu için Rows.Add kullanıyoruz)
            // SuspendLayout ile yeniden çizimi azalt ve önce DataSource'u kaldırıp manuel satır ekle
            dgvKayitlar.SuspendLayout();
            dgvKayitlar.DataSource = null;

            // Kolonları manuel oluştur
            dgvKayitlar.Columns.Clear();
            dgvKayitlar.Columns.Add("Tarih", "Tarih:");
            dgvKayitlar.Columns.Add("ElektrikTuketimi_KWH", "Elektrik Tüketimi (KWH):");
            dgvKayitlar.Columns.Add("DogalgazTuketimi_SM3", "Doğalgaz Tüketim (SM3):");
            dgvKayitlar.Columns.Add("DogalgazTuketimi_KWH", "Doğalgaz Tüketim (KWH):");
            dgvKayitlar.Columns.Add("IslenenDomates_KG", "İşlenen Domates (KG):");
            dgvKayitlar.Columns.Add("IslenenBiber_KG", "İşlenen Biber (KG):");
            dgvKayitlar.Columns.Add("DomatestenUretim_KG", "Domatesten Yapılan Üretim (KG):");
            dgvKayitlar.Columns.Add("BiberdenUretim_KG", "Biberden Yapılan Üretim (KG):");
            dgvKayitlar.Columns.Add("AseptikDomates_KG", "Domatesten Yapılan Aseptik Domates (KG):");
            dgvKayitlar.Columns.Add("AseptikBiber_KG", "Biberden Yapılan Aseptik Biber (KG):");
            dgvKayitlar.Columns.Add("AseptikDomatestenUretim_KG", "Aseptik Domatesten Yapılan Üretim (KG):");
            dgvKayitlar.Columns.Add("AseptikBiberdenUretim_KG", "Aseptik Biberden Yapılan Üretim (KG):");
            dgvKayitlar.Columns.Add("YeniciftlikDomatestenUretim_KG", "Yeniçiftlik Aseptik Domatesten Yapılan Üretim (KG):");
            dgvKayitlar.Columns.Add("GonenDomatestenUretim_KG", "Gönen Aseptik Domatesten Yapılan Üretim (KG):");
            dgvKayitlar.Columns.Add("YeniciftlikBiberdenUretim_KG", "Yeniçiftlik Aseptik Biberden Yapılan Üretim (KG):");
            dgvKayitlar.Columns.Add("GonenBiberdenUretim_KG", "Gönen Aseptik Biberden Yapılan Üretim (KG):");
            dgvKayitlar.Columns.Add("ToplamImalat_KG", "Toplam İmalat (KG):");
            dgvKayitlar.Columns.Add("DogalgazBirimMaliyet_SM3", "Doğalgaz Birim Maliyet (SM3/KG):");
            dgvKayitlar.Columns.Add("DogalgazBirimMaliyet_TL", "Doğalgaz Birim Maliyet (₺/KG):");
            dgvKayitlar.Columns.Add("ElektrikBirimMaliyet_KWH", "Elektrik Birim Maliyet (KWH/KG):");
            dgvKayitlar.Columns.Add("ElektrikBirimMaliyet_TL", "Elektrik Birim Maliyet (₺/KG):");
            dgvKayitlar.Columns.Add("GercekDomatesRandimani", "Gerçek Domates Randımanı:");
            dgvKayitlar.Columns.Add("GercekBiberRandimani", "Gerçek Biber Randımanı:");

            // Başlıkların sarmasını etkinleştir ve yüksekliği içeriğe göre ayarla
            dgvKayitlar.ColumnHeadersDefaultCellStyle.WrapMode = DataGridViewTriState.True;
            dgvKayitlar.AutoResizeColumnHeadersHeight();

            // Sütun genişliklerini varsayılan olarak ayarla, böylece yatay kaydırma görünür olur
            foreach (DataGridViewColumn c in dgvKayitlar.Columns)
            {
                c.MinimumWidth = 80;
                c.Width = 112;
                // Kolon başlığına tıklanınca DataGridView'in sort işareti çıkmaması için sort'u devre dışı bırak
                c.SortMode = DataGridViewColumnSortMode.NotSortable;
            }

            // Not showing an Id column in the grid (we keep Id only in the row Tag)

            // Veri satırlarını ekle
            foreach (var kayit in kayitlar)
            {
                int rowIndex = dgvKayitlar.Rows.Add(
                    kayit.Tarih.ToString("dd.MM.yyyy"),
                    kayit.ElektrikTuketimi_KWH.ToString("N2"),
                    kayit.DogalgazTuketimi_SM3.ToString("N2"),
                    kayit.DogalgazTuketimi_KWH.ToString("N2"),
                    kayit.IslenenDomates_KG.ToString("N2"),
                    kayit.IslenenBiber_KG.ToString("N2"),
                    kayit.DomatestenUretim_KG.ToString("N2"),
                    kayit.BiberdenUretim_KG.ToString("N2"),
                    kayit.AseptikDomates_KG.ToString("N2"),
                    kayit.AseptikBiber_KG.ToString("N2"),
                    kayit.AseptikDomatestenUretim_KG.ToString("N2"),
                    kayit.AseptikBiberdenUretim_KG.ToString("N2"),
                    kayit.YeniciftlikDomatestenUretim_KG.ToString("N2"),
                    kayit.GonenDomatestenUretim_KG.ToString("N2"),
                    kayit.YeniciftlikBiberdenUretim_KG.ToString("N2"),
                    kayit.GonenBiberdenUretim_KG.ToString("N2"),
                    kayit.ToplamImalat_KG.ToString("N2"),
                    kayit.DogalgazBirimMaliyet_SM3.ToString("N4"),
                    kayit.DogalgazBirimMaliyet_TL.ToString("N4"),
                    kayit.ElektrikBirimMaliyet_KWH.ToString("N4"),
                    kayit.ElektrikBirimMaliyet_TL.ToString("N2"),
                    kayit.GercekDomatesRandimani.ToString("N2"),
                    kayit.GercekBiberRandimani.ToString("N2")
                );
                dgvKayitlar.Rows[rowIndex].Tag = kayit.Id; // Id'yi sakla
            }

            // TOPLAM için doğalgaz ve elektrik toplam tutarlarını hesapla
            decimal toplamDogalgazTutar = kayitlar.Sum(k => k.DogalgazBirimMaliyet_TL * k.ToplamImalat_KG);
            decimal toplamElektrikTutar = kayitlar.Sum(k => k.ElektrikBirimMaliyet_TL * k.ToplamImalat_KG);

            // Calculate aggregated Doğalgaz TL/KG = total doğalgaz tutar / total imalat
            if (toplamImalat > 0)
            {
                ortDogalgazBirimTL = toplamDogalgazTutar / toplamImalat;
            }

            // Calculate aggregated Elektrik TL/KG = total elektrik tutar / total imalat
            if (toplamImalat > 0)
            {
                ortElektrikBirimTL = toplamElektrikTutar / toplamImalat;
            }

            // TOPLAM satırını ekle
            int toplamRowIndex = dgvKayitlar.Rows.Add(
                "",
                toplamElektrik_KWH.ToString("N2"),
                toplamDogalgaz_SM3.ToString("N2"),
                toplamDogalgaz_KWH.ToString("N2"),
                toplamIslenenDomates.ToString("N2"),
                toplamIslenenBiber.ToString("N2"),
                toplamDomatestenUretim.ToString("N2"),
                toplamBiberdenUretim.ToString("N2"),
                toplamAseptikDomates.ToString("N2"),
                toplamAseptikBiber.ToString("N2"),
                toplamAseptikDomatestenUretim.ToString("N2"),
                toplamAseptikBiberdenUretim.ToString("N2"),
                toplamYeniciftlikDomates.ToString("N2"),
                toplamGonenDomates.ToString("N2"),
                toplamYeniciftlikBiber.ToString("N2"),
                toplamGonenBiber.ToString("N2"),
                toplamImalat.ToString("N2"),
                ortDogalgazBirimSM3.ToString("N4"), // Ortalama SM3/KG
                ortDogalgazBirimTL.ToString("N4"), // Ortalama TL/KG (doğalgaz)
                ortElektrikBirimKWH.ToString("N4"), // Ortalama KWH/KG
                ortElektrikBirimTL.ToString("N4"),  // Ortalama TL/KG (elektrik)
                ortGercekDomatesRandimani.ToString("N2"), // Ortalama gerçek domates randımanı
                ortGercekBiberRandimani.ToString("N2")  // Ortalama gerçek biber randımanı
            );

            // Toplam satırını farklı renkte yap
            var toplamRow = dgvKayitlar.Rows[toplamRowIndex];
            toplamRow.DefaultCellStyle.BackColor = Color.FromArgb(0, 123, 255); // Mavi rengi
            toplamRow.DefaultCellStyle.ForeColor = Color.White;
            toplamRow.DefaultCellStyle.Font = new Font("Segoe UI", 9, FontStyle.Bold);
            toplamRow.Tag = -1; // Toplam satırı olduğunu işaretle

            // Otomatik seçimi kaldır
            dgvKayitlar.ClearSelection();
            dgvKayitlar.CurrentCell = null;

            // Resume layout after populating to avoid flicker
            try { dgvKayitlar.ResumeLayout(); } catch { }

            lblToplamKG.Text = $"Toplam İmalat: {toplamImalat:N2} KG";
        }

        private decimal ParseDecimal(string text)
        {
            if (string.IsNullOrWhiteSpace(text)) return 0;
            text = text.Replace(".", ",");
            return decimal.TryParse(text, out var result) ? result : 0;
        }

        private void BtnBolgeselTransfer_Click(object? sender, EventArgs e)
        {
            // Bölgesel Transfer Dialog
            using var dialog = new Form
            {
                Text = "Bölgesel Transferden Yapılan Üretim",
                Size = new Size(400, 320),
                StartPosition = FormStartPosition.CenterParent,
                FormBorderStyle = FormBorderStyle.FixedDialog,
                MaximizeBox = false,
                MinimizeBox = false,
                BackColor = Color.White
            };

            var tblLayout = new TableLayoutPanel
            {
                Dock = DockStyle.Fill,
                ColumnCount = 2,
                RowCount = 6,
                Padding = new Padding(20)
            };
            tblLayout.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 40));
            tblLayout.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 60));
            for (int i = 0; i < 6; i++)
                tblLayout.RowStyles.Add(new RowStyle(SizeType.Percent, 16.66f));

            // Bilgi Label
            var lblInfo = new Label 
            { 
                Text = "Bu değerler form kaydedildiğinde birlikte kaydedilecektir.", 
                Dock = DockStyle.Fill, 
                TextAlign = ContentAlignment.MiddleCenter, 
                Font = new Font("Segoe UI", 9, FontStyle.Italic),
                ForeColor = Color.FromArgb(100, 100, 100)
            };

            // Bölge Seçimi
            var lblBolge = new Label { Text = "Bölge:", Dock = DockStyle.Fill, TextAlign = ContentAlignment.MiddleLeft, Font = new Font("Segoe UI", 10, FontStyle.Bold) };
            var cmbBolge = new ComboBox { Dock = DockStyle.Fill, DropDownStyle = ComboBoxStyle.DropDownList, Font = new Font("Segoe UI", 10) };
            cmbBolge.Items.AddRange(new object[] { "Yeniçiftlik", "Gönen" });
            cmbBolge.SelectedIndex = 0;

            // Ürün Seçimi
            var lblUrun = new Label { Text = "Ürün:", Dock = DockStyle.Fill, TextAlign = ContentAlignment.MiddleLeft, Font = new Font("Segoe UI", 10, FontStyle.Bold) };
            var cmbUrun = new ComboBox { Dock = DockStyle.Fill, DropDownStyle = ComboBoxStyle.DropDownList, Font = new Font("Segoe UI", 10) };
            cmbUrun.Items.AddRange(new object[] { "Domates", "Biber" });
            cmbUrun.SelectedIndex = 0;

            // Miktar
            var lblMiktar = new Label { Text = "Miktar (KG):", Dock = DockStyle.Fill, TextAlign = ContentAlignment.MiddleLeft, Font = new Font("Segoe UI", 10, FontStyle.Bold) };
            var txtMiktar = CreateNumericTextBox();
            txtMiktar.Dock = DockStyle.Fill;

            // Butonlar
            var pnlButonlar = new FlowLayoutPanel { Dock = DockStyle.Fill, FlowDirection = FlowDirection.RightToLeft };
            var btnIptal = new Button
            {
                Text = "İptal",
                Size = new Size(80, 35),
                BackColor = Color.FromArgb(108, 117, 125),
                ForeColor = Color.White,
                FlatStyle = FlatStyle.Flat,
                Font = new Font("Segoe UI", 10, FontStyle.Bold)
            };
            btnIptal.Click += (s, ev) => dialog.DialogResult = DialogResult.Cancel;

            var btnEkle = new Button
            {
                Text = "Ekle",
                Size = new Size(80, 35),
                BackColor = Color.FromArgb(40, 167, 69),
                ForeColor = Color.White,
                FlatStyle = FlatStyle.Flat,
                Font = new Font("Segoe UI", 10, FontStyle.Bold)
            };
            btnEkle.Click += (s, ev) =>
            {
                var miktar = ParseDecimal(txtMiktar.Text);
                if (miktar <= 0)
                {
                    MessageBox.Show("Lütfen geçerli bir miktar giriniz.", "Uyarı", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                    return;
                }

                var bolge = cmbBolge.SelectedItem?.ToString();
                var urun = cmbUrun.SelectedItem?.ToString();

                // İlgili class değişkenine değeri ekle (Kaydet butonunda kullanılacak)
                if (bolge == "Yeniçiftlik" && urun == "Domates")
                {
                    _yeniciftlikDomatestenUretim += miktar;
                }
                else if (bolge == "Yeniçiftlik" && urun == "Biber")
                {
                    _yeniciftlikBiberdenUretim += miktar;
                }
                else if (bolge == "Gönen" && urun == "Domates")
                {
                    _gonenDomatestenUretim += miktar;
                }
                else if (bolge == "Gönen" && urun == "Biber")
                {
                    _gonenBiberdenUretim += miktar;
                }

                MessageBox.Show($"{bolge} - {urun} için {miktar:N2} KG eklendi.\n\nFormu kaydettiğinizde bu değer de kaydedilecek.", "Başarılı", MessageBoxButtons.OK, MessageBoxIcon.Information);
                dialog.DialogResult = DialogResult.OK;
            };

            pnlButonlar.Controls.Add(btnIptal);
            pnlButonlar.Controls.Add(btnEkle);

            tblLayout.Controls.Add(lblInfo, 0, 0);
            tblLayout.SetColumnSpan(lblInfo, 2);
            tblLayout.Controls.Add(lblBolge, 0, 1);
            tblLayout.Controls.Add(cmbBolge, 1, 1);
            tblLayout.Controls.Add(lblUrun, 0, 2);
            tblLayout.Controls.Add(cmbUrun, 1, 2);
            tblLayout.Controls.Add(lblMiktar, 0, 3);
            tblLayout.Controls.Add(txtMiktar, 1, 3);
            tblLayout.Controls.Add(pnlButonlar, 0, 5);
            tblLayout.SetColumnSpan(pnlButonlar, 2);

            dialog.Controls.Add(tblLayout);
            dialog.ShowDialog();
        }
        private void BtnDogalgazGunluk_Click(object? sender, EventArgs e)
        {
            // Manuel tarih/SM3 giris adimlarini kaldirdik; bu buton
            // dogrudan gunluk dogalgaz Excel yuklemeyi baslatiyor.
            BtnYukle_Click(sender, e);
        }

        private void BtnElektrikTuketim_Click(object? sender, EventArgs e)
        {
            UretimKayit? seciliKayit = null;

            using var dialog = new Form
            {
                Text = "Elektrik Günlük Girişi",
                Size = new Size(600, 400),
                StartPosition = FormStartPosition.CenterParent,
                FormBorderStyle = FormBorderStyle.FixedDialog,
                MaximizeBox = false,
                MinimizeBox = false,
                BackColor = Color.White
            };

            var tblLayout = new TableLayoutPanel
            {
                Dock = DockStyle.Fill,
                ColumnCount = 2,
                RowCount = 6,
                Padding = new Padding(20)
            };
            tblLayout.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 45));
            tblLayout.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 55));
            for (int i = 0; i < 6; i++)
                tblLayout.RowStyles.Add(new RowStyle(SizeType.Percent, 16.66f));

            var lblInfo = new Label
            {
                Text = "Seçili tarihteki imalat kaydı bulunur ve elektrik tüketimi güncellenir.",
                Dock = DockStyle.Fill,
                TextAlign = ContentAlignment.MiddleLeft,
                Font = new Font("Segoe UI", 9, FontStyle.Italic),
                ForeColor = Color.FromArgb(33, 37, 41)
            };

            var lblTarih = new Label { Text = "Tarih:", Dock = DockStyle.Fill, TextAlign = ContentAlignment.MiddleLeft, Font = new Font("Segoe UI", 10, FontStyle.Bold) };
            var dtpTarih = new DateTimePicker { Dock = DockStyle.Fill, Format = DateTimePickerFormat.Short };
            dtpTarih.Value = DateTime.Today;

            var lblTuketimKWH = new Label { Text = "Elektrik Tüketim (kWh):", Dock = DockStyle.Fill, TextAlign = ContentAlignment.MiddleLeft, Font = new Font("Segoe UI", 10, FontStyle.Bold) };
            var txtTuketimKWH = CreateNumericTextBox();
            txtTuketimKWH.Dock = DockStyle.Fill;

            var lblDurum = new Label
            {
                Text = "Kayıt bekleniyor...",
                Dock = DockStyle.Fill,
                TextAlign = ContentAlignment.MiddleLeft,
                Font = new Font("Segoe UI", 9, FontStyle.Regular),
                ForeColor = Color.FromArgb(108, 117, 125),
                Padding = new Padding(0,6,0,0)
            };

            var pnlButonlar = new FlowLayoutPanel { Dock = DockStyle.Fill, FlowDirection = FlowDirection.RightToLeft, WrapContents = false };
            var btnIptal = new Button
            {
                Text = "İptal",
                Size = new Size(90, 36),
                BackColor = Color.FromArgb(108, 117, 125),
                ForeColor = Color.White,
                FlatStyle = FlatStyle.Flat,
                Font = new Font("Segoe UI", 10, FontStyle.Bold)
            };
            btnIptal.Click += (s, ev) => dialog.DialogResult = DialogResult.Cancel;

            var btnKaydet = new Button
            {
                Text = "Kaydet",
                Size = new Size(90, 36),
                BackColor = Color.FromArgb(40, 167, 69),
                ForeColor = Color.White,
                FlatStyle = FlatStyle.Flat,
                Font = new Font("Segoe UI", 10, FontStyle.Bold),
                Enabled = false
            };

            string FormatInput(decimal value) => value == 0 ? string.Empty : value.ToString("N2");

            void Temizle()
            {
                txtTuketimKWH.Text = string.Empty;
            }

            void KaydiYukle()
            {
                seciliKayit = _db.TariheGoreGetir(dtpTarih.Value.Date);

                if (seciliKayit == null)
                {
                    lblDurum.Text = $"{dtpTarih.Value:dd.MM.yyyy} tarihine ait kayıt bulunamadı.";
                    lblDurum.ForeColor = Color.FromArgb(220, 53, 69);
                    Temizle();
                    btnKaydet.Enabled = false;
                    return;
                }

                lblDurum.Text = $"{seciliKayit.Tarih:dd.MM.yyyy} tarihli kayıt bulundu. (İmalat: {seciliKayit.ToplamImalat_KG:N2} KG)";
                lblDurum.ForeColor = seciliKayit.ToplamImalat_KG > 0 ? Color.FromArgb(33, 37, 41) : Color.FromArgb(184, 134, 11);

                txtTuketimKWH.Text = FormatInput(seciliKayit.ElektrikTuketimi_KWH);

                // Aylık parametre tarih aralığı kontrolü ve bilgi mesajı
                var tarih = dtpTarih.Value.Date;
                if (_elektrikAylikBaslangic != DateTime.MinValue && _elektrikAylikBitis != DateTime.MinValue && tarih >= _elektrikAylikBaslangic && tarih <= _elektrikAylikBitis)
                {
                    lblDurum.Text += $"\n(Aylık Parametre kullanılacak: {_elektrikAylikBaslangic:dd.MM} - {_elektrikAylikBitis:dd.MM})";
                }

                // Removed verbose imalat warning to keep dialog concise per user's request.

                btnKaydet.Enabled = true;
            }

            btnKaydet.Click += (s, ev) =>
            {
                if (seciliKayit == null)
                {
                    MessageBox.Show("Lütfen geçerli bir tarih seçiniz.", "Uyarı", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                    return;
                }

                var tuketimKWH = ParseDecimal(txtTuketimKWH.Text);

                // Birim fiyat: önce aylık parametre (tarih aralığında ise), değilse mevcut kayıttan hesapla (varsa)
                decimal birimFiyat = 0;
                var tarihForParam = dtpTarih.Value.Date;
                if ((_elektrikAylikBaslangic != DateTime.MinValue && _elektrikAylikBitis != DateTime.MinValue)
                    && tarihForParam >= _elektrikAylikBaslangic && tarihForParam <= _elektrikAylikBitis)
                {
                    birimFiyat = _elektrikBirimFiyat;
                }
                else
                {
                    if (seciliKayit != null && seciliKayit.ElektrikTuketimi_KWH > 0 && seciliKayit.ToplamImalat_KG > 0 && seciliKayit.ElektrikBirimMaliyet_TL > 0)
                    {
                        var gunlukTutar = seciliKayit.ElektrikBirimMaliyet_TL * seciliKayit.ToplamImalat_KG;
                        birimFiyat = gunlukTutar / seciliKayit.ElektrikTuketimi_KWH;
                    }
                }

                if (tuketimKWH <= 0 && birimFiyat <= 0)
                {
                    MessageBox.Show("Lütfen en az bir değer giriniz veya aylık parametreleri giriniz.", "Uyarı", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                    return;
                }

                var toplamImalat = seciliKayit.ToplamImalat_KG;

                // Yalnızca pozitif giriş değerleri ile güncelleme yap
                if (tuketimKWH > 0)
                {
                    seciliKayit.ElektrikTuketimi_KWH = tuketimKWH;
                }

                // Elektrik Birim Maliyet (kWh/KG) = kWh / Toplam İmalat (sadece toplamImalat>0 ve kWh mevcutsa)
                if (toplamImalat > 0)
                {
                    var kwhForUnit = tuketimKWH > 0 ? tuketimKWH : seciliKayit.ElektrikTuketimi_KWH;
                    if (kwhForUnit > 0)
                        seciliKayit.ElektrikBirimMaliyet_KWH = kwhForUnit / toplamImalat;

                    // Eğer birim fiyat mevcutsa günlük tutarı hesaplayıp TL/kg olarak sakla
                    var mevcutKwh = seciliKayit.ElektrikTuketimi_KWH;
                    if (birimFiyat > 0 && mevcutKwh > 0)
                    {
                        var gunlukTutar = mevcutKwh * birimFiyat; // TL
                        seciliKayit.ElektrikBirimMaliyet_TL = gunlukTutar / toplamImalat;
                    }
                }

                _db.KayitGuncelle(seciliKayit);

                MessageBox.Show($"{seciliKayit.Tarih:dd.MM.yyyy} tarihli kayıt güncellendi.", "Başarılı", MessageBoxButtons.OK, MessageBoxIcon.Information);
                KayitlariYukle();
                dialog.DialogResult = DialogResult.OK;
            };

            dtpTarih.ValueChanged += (s, ev) => KaydiYukle();

            pnlButonlar.Controls.Add(btnIptal);
            pnlButonlar.Controls.Add(btnKaydet);

            tblLayout.Controls.Add(lblInfo, 0, 0);
            tblLayout.SetColumnSpan(lblInfo, 2);
            tblLayout.Controls.Add(lblTarih, 0, 1);
            tblLayout.Controls.Add(dtpTarih, 1, 1);
            tblLayout.Controls.Add(lblTuketimKWH, 0, 2);
            tblLayout.Controls.Add(txtTuketimKWH, 1, 2);
            tblLayout.Controls.Add(lblDurum, 0, 3);
            tblLayout.SetColumnSpan(lblDurum, 2);
            tblLayout.Controls.Add(pnlButonlar, 0, 5);
            tblLayout.SetColumnSpan(pnlButonlar, 2);

            dialog.Controls.Add(tblLayout);

            KaydiYukle();
            dialog.ShowDialog();
        }

        private void BtnDogalgazAylik_Click(object? sender, EventArgs e)
        {
            using var dialog = new Form
            {
                Text = "Doğalgaz Aylık Parametreler",
                Size = new Size(700, 430),
                StartPosition = FormStartPosition.CenterParent,
                FormBorderStyle = FormBorderStyle.FixedDialog,
                MaximizeBox = false,
                MinimizeBox = false,
                BackColor = Color.White
            };

            var tblLayout = new TableLayoutPanel
            {
                Dock = DockStyle.Fill,
                ColumnCount = 2,
                RowCount = 6,
                Padding = new Padding(20)
            };
            tblLayout.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 50));
            tblLayout.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 50));
            for (int i = 0; i < 6; i++)
                tblLayout.RowStyles.Add(new RowStyle(SizeType.Percent, 16.66f));

            var lblInfo = new Label
            {
                Text = "Bu parametreler belirtilen tarih aralığındaki doğalgaz hesaplamalarında kullanılacaktır.",
                Dock = DockStyle.Fill,
                TextAlign = ContentAlignment.MiddleLeft,
                Font = new Font("Segoe UI", 9, FontStyle.Italic),
                ForeColor = Color.FromArgb(33, 37, 41)
            };

            var lblBaslangic = new Label { Text = "Fatura Başlangıç Tarihi:", Dock = DockStyle.Fill, TextAlign = ContentAlignment.MiddleLeft, Font = new Font("Segoe UI", 10, FontStyle.Bold) };
            var dtpBaslangic = new DateTimePicker { Dock = DockStyle.Fill, Format = DateTimePickerFormat.Short };
            dtpBaslangic.Value = _dogalgazAylikBaslangic != DateTime.MinValue ? _dogalgazAylikBaslangic : new DateTime(DateTime.Today.Year, DateTime.Today.Month, 1);

            var lblBitis = new Label { Text = "Fatura Bitiş Tarihi:", Dock = DockStyle.Fill, TextAlign = ContentAlignment.MiddleLeft, Font = new Font("Segoe UI", 10, FontStyle.Bold) };
            var dtpBitis = new DateTimePicker { Dock = DockStyle.Fill, Format = DateTimePickerFormat.Short };
            dtpBitis.Value = _dogalgazAylikBitis != DateTime.MinValue ? _dogalgazAylikBitis : new DateTime(DateTime.Today.Year, DateTime.Today.Month, DateTime.DaysInMonth(DateTime.Today.Year, DateTime.Today.Month));

            var lblKatsayi = new Label { Text = "Doğalgaz Dönüşüm Katsayısı (kWh):", Dock = DockStyle.Fill, TextAlign = ContentAlignment.MiddleLeft, Font = new Font("Segoe UI", 10, FontStyle.Bold) };
            var txtKatsayi = CreateNumericTextBox();
            txtKatsayi.Dock = DockStyle.Fill;
            txtKatsayi.Text = _dogalgazDonusumKatsayisi > 0 ? _dogalgazDonusumKatsayisi.ToString("N4") : "";

            var lblFiyat = new Label { Text = "Doğalgaz Birim Fiyat (₺/SM3):", Dock = DockStyle.Fill, TextAlign = ContentAlignment.MiddleLeft, Font = new Font("Segoe UI", 10, FontStyle.Bold) };
            var txtFiyat = CreateNumericTextBox();
            txtFiyat.Dock = DockStyle.Fill;
            txtFiyat.Text = _dogalgazBirimFiyat > 0 ? _dogalgazBirimFiyat.ToString("N4") : "";

            var pnlButonlar = new FlowLayoutPanel { Dock = DockStyle.Fill, FlowDirection = FlowDirection.RightToLeft, WrapContents = false };
            var btnIptal = new Button
            {
                Text = "İptal",
                Size = new Size(90, 36),
                BackColor = Color.FromArgb(108, 117, 125),
                ForeColor = Color.White,
                FlatStyle = FlatStyle.Flat,
                Font = new Font("Segoe UI", 10, FontStyle.Bold)
            };
            btnIptal.Click += (s, ev) => dialog.DialogResult = DialogResult.Cancel;

            var btnKaydet = new Button
            {
                Text = "Kaydet",
                Size = new Size(90, 36),
                BackColor = Color.FromArgb(0, 150, 136),
                ForeColor = Color.White,
                FlatStyle = FlatStyle.Flat,
                Font = new Font("Segoe UI", 10, FontStyle.Bold)
            };
            btnKaydet.Click += (s, ev) =>
            {
                var katsayi = ParseDecimal(txtKatsayi.Text);
                var fiyat = ParseDecimal(txtFiyat.Text);

                if (katsayi <= 0 || fiyat <= 0)
                {
                    MessageBox.Show("Lütfen dönüşüm katsayısı ve birim fiyat değerlerini giriniz.", "Uyarı", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                    return;
                }

                if (dtpBaslangic.Value > dtpBitis.Value)
                {
                    MessageBox.Show("Başlangıç tarihi bitiş tarihinden sonra olamaz.", "Uyarı", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                    return;
                }

                _dogalgazAylikBaslangic = dtpBaslangic.Value.Date;
                _dogalgazAylikBitis = dtpBitis.Value.Date;
                _dogalgazDonusumKatsayisi = katsayi;
                _dogalgazBirimFiyat = fiyat;

                MessageBox.Show($"Doğalgaz aylık parametreleri kaydedildi.\n\nTarih Aralığı: {_dogalgazAylikBaslangic:dd.MM.yyyy} - {_dogalgazAylikBitis:dd.MM.yyyy}\nDönüşüm Katsayısı: {katsayi:N4} kWh/SM3\nBirim Fiyat: {fiyat:N4} ₺/SM3", "Başarılı", MessageBoxButtons.OK, MessageBoxIcon.Information);
                dialog.DialogResult = DialogResult.OK;
            };

            pnlButonlar.Controls.Add(btnIptal);
            pnlButonlar.Controls.Add(btnKaydet);

            tblLayout.Controls.Add(lblInfo, 0, 0);
            tblLayout.SetColumnSpan(lblInfo, 2);
            tblLayout.Controls.Add(lblBaslangic, 0, 1);
            tblLayout.Controls.Add(dtpBaslangic, 1, 1);
            tblLayout.Controls.Add(lblBitis, 0, 2);
            tblLayout.Controls.Add(dtpBitis, 1, 2);
            tblLayout.Controls.Add(lblKatsayi, 0, 3);
            tblLayout.Controls.Add(txtKatsayi, 1, 3);
            tblLayout.Controls.Add(lblFiyat, 0, 4);
            tblLayout.Controls.Add(txtFiyat, 1, 4);
            tblLayout.Controls.Add(pnlButonlar, 0, 5);
            tblLayout.SetColumnSpan(pnlButonlar, 2);

            dialog.Controls.Add(tblLayout);
            dialog.ShowDialog();
        }

        private void BtnElektrikAylik_Click(object? sender, EventArgs e)
        {
            using var dialog = new Form
            {
                Text = "Elektrik Aylık Parametreler",
                Size = new Size(600, 380),
                StartPosition = FormStartPosition.CenterParent,
                FormBorderStyle = FormBorderStyle.FixedDialog,
                MaximizeBox = false,
                MinimizeBox = false,
                BackColor = Color.White
            };

            var tbl = new TableLayoutPanel { Dock = DockStyle.Fill, ColumnCount = 2, RowCount = 4, Padding = new Padding(20) };
            tbl.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 50));
            tbl.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 50));
            for (int i = 0; i < 4; i++) tbl.RowStyles.Add(new RowStyle(SizeType.Percent, 25));

            var lblInfo = new Label { Text = "Bu parametreler belirtilen tarih aralığındaki elektrik hesaplamalarında kullanılacaktır.", Dock = DockStyle.Fill, TextAlign = ContentAlignment.MiddleLeft, Font = new Font("Segoe UI", 9, FontStyle.Italic) };

            var lblBas = new Label { Text = "Fatura Başlangıç Tarihi:", Dock = DockStyle.Fill, TextAlign = ContentAlignment.MiddleLeft, Font = new Font("Segoe UI", 10, FontStyle.Bold) };
            var dtpBas = new DateTimePicker { Dock = DockStyle.Fill, Format = DateTimePickerFormat.Short };
            dtpBas.Value = _elektrikAylikBaslangic != DateTime.MinValue ? _elektrikAylikBaslangic : new DateTime(DateTime.Today.Year, DateTime.Today.Month, 1);

            var lblBit = new Label { Text = "Fatura Bitiş Tarihi:", Dock = DockStyle.Fill, TextAlign = ContentAlignment.MiddleLeft, Font = new Font("Segoe UI", 10, FontStyle.Bold) };
            var dtpBit = new DateTimePicker { Dock = DockStyle.Fill, Format = DateTimePickerFormat.Short };
            dtpBit.Value = _elektrikAylikBitis != DateTime.MinValue ? _elektrikAylikBitis : new DateTime(DateTime.Today.Year, DateTime.Today.Month, DateTime.DaysInMonth(DateTime.Today.Year, DateTime.Today.Month));

            var lblFiyat = new Label { Text = "Elektrik Birim Fiyat (₺/kWh):", Dock = DockStyle.Fill, TextAlign = ContentAlignment.MiddleLeft, Font = new Font("Segoe UI", 10, FontStyle.Bold) };
            var txtFiyat = CreateNumericTextBox(); txtFiyat.Dock = DockStyle.Fill; txtFiyat.Text = _elektrikBirimFiyat > 0 ? _elektrikBirimFiyat.ToString("N4") : "";

            var pnlBut = new FlowLayoutPanel { Dock = DockStyle.Fill, FlowDirection = FlowDirection.RightToLeft };
            var btnIpt = new Button { Text = "İptal", Size = new Size(90,36), BackColor = Color.FromArgb(108,117,125), ForeColor = Color.White, FlatStyle = FlatStyle.Flat, Font = new Font("Segoe UI",10,FontStyle.Bold) };
            btnIpt.Click += (s, ev) => dialog.DialogResult = DialogResult.Cancel;
            var btnKay = new Button { Text = "Kaydet", Size = new Size(90,36), BackColor = Color.FromArgb(233,30,99), ForeColor = Color.White, FlatStyle = FlatStyle.Flat, Font = new Font("Segoe UI",10,FontStyle.Bold) };
            btnKay.Click += (s, ev) =>
            {
                if (dtpBas.Value.Date > dtpBit.Value.Date)
                {
                    MessageBox.Show("Başlangıç tarihi bitiş tarihinden sonra olamaz.", "Uyarı", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                    return;
                }
                var fiyat = ParseDecimal(txtFiyat.Text);
                if (fiyat <= 0)
                {
                    MessageBox.Show("Lütfen aylık birim fiyat (₺/kWh) giriniz.", "Uyarı", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                    return;
                }

                _elektrikAylikBaslangic = dtpBas.Value.Date;
                _elektrikAylikBitis = dtpBit.Value.Date;
                _elektrikBirimFiyat = fiyat;

                MessageBox.Show($"Elektrik aylık parametreleri kaydedildi.\n{_elektrikAylikBaslangic:dd.MM.yyyy} - {_elektrikAylikBitis:dd.MM.yyyy}\nBirim Fiyat: {_elektrikBirimFiyat:N4} ₺/kWh", "Başarılı", MessageBoxButtons.OK, MessageBoxIcon.Information);
                dialog.DialogResult = DialogResult.OK;
            };

            pnlBut.Controls.Add(btnIpt);
            pnlBut.Controls.Add(btnKay);

            tbl.Controls.Add(lblInfo, 0, 0);
            tbl.SetColumnSpan(lblInfo, 2);
            tbl.Controls.Add(lblBas, 0, 1); tbl.Controls.Add(dtpBas, 1, 1);
            tbl.Controls.Add(lblBit, 0, 2); tbl.Controls.Add(dtpBit, 1, 2);
            tbl.Controls.Add(lblFiyat, 0, 3); tbl.Controls.Add(txtFiyat, 1, 3);
            tbl.Controls.Add(pnlBut, 0, 4);
            tbl.SetColumnSpan(pnlBut, 2);

            dialog.Controls.Add(tbl);
            dialog.ShowDialog();
        }
    }
}
