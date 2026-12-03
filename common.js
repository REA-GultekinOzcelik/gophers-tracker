// ---- Tracker workbook builder (shared by page + node test) ----
const ITEMS = [
  {k:"i01", col:"C", n:"01", l:"ONE Thing", h:"Günün tek en önemli işi bitti", g:"is"},
  {k:"i02", col:"D", n:"02", l:"Lead Block 09–12", h:"3 saatlik lead üretim bloğu korundu", g:"is"},
  {k:"touch", col:"E", n:"03", l:"Touches", h:"Kaç kişiye dokundun", g:"is", t:"num"},
  {k:"appt", col:"F", n:"04", l:"Appointments", h:"Kaç randevu", g:"is", t:"num"},
  {k:"i05", col:"G", n:"05", l:"Follow-up & CRM", h:"Takipler yapıldı, CRM güncel", g:"is"},
  {k:"i06", col:"H", n:"06", l:"USA Window", h:"18:00–19:00 ABD dokunuş penceresi", g:"is"},
  {k:"i16", col:"U", n:"16", l:"Sahibinden Listings", h:"Sahibinden ilanları kontrol edildi", g:"is"},
  {k:"i17", col:"V", n:"17", l:"Endeksa Alerts", h:"Endeksa alarmları incelendi", g:"is"},
  {k:"i07", col:"I", n:"07", l:"Movement", h:"Yürüyüş ya da gym", g:"beden"},
  {k:"i08", col:"J", n:"08", l:"Diet & Water", h:"Kahvaltı, öğle yok, son öğün 17:00, su", g:"beden"},
  {k:"i09", col:"K", n:"09", l:"Sleep", h:"23:30 yatak / 06:00 kalkış", g:"beden"},
  {k:"i10", col:"L", n:"10", l:"Reading", h:"1–1,5 saat okuma", g:"zihin"},
  {k:"i11", col:"M", n:"11", l:"MN License (30 dk)", h:"20:00–20:30 çalışma", g:"zihin"},
  {k:"energy", col:"N", n:"12a", l:"Energy", h:"1–10", g:"zihin", t:"scale"},
  {k:"mood", col:"O", n:"12b", l:"Mood", h:"1–10", g:"zihin", t:"scale"},
  {k:"i13", col:"P", n:"13", l:"MREA Learning", h:"Podcast ya da özet + bir uygulanabilir fikir", g:"zihin"},
  {k:"i18", col:"W", n:"18", l:"KW Kitapları (30 dk)", h:"MREA + SHIFT + ONE Thing · Sal · Cum · Cmt 20:00–20:30", g:"zihin"},
  {k:"i14", col:"Q", n:"14", l:"Gratitude & Service", h:"Bir teşekkür, bir hizmet jesti", g:"zihin"},
  {k:"i15", col:"R", n:"15", l:"White Space", h:"Planlı boş alan korundu", g:"zihin"}
];
const YN_KEYS = ITEMS.filter(i => !i.t).map(i => i.k);
const SCORE_MAX = YN_KEYS.length + 3;               // Y/N items + touches + appointments + energy/mood = 18
const colIdx = c => c.charCodeAt(0) - 65;
const CORE_ITEMS = ITEMS.filter(i => i.col <= "R").sort((a,b) => a.col < b.col ? -1 : 1);   // columns C..R
const EXTRA_ITEMS = ITEMS.filter(i => i.col > "T").sort((a,b) => a.col < b.col ? -1 : 1);   // columns U..W
const DAILY_EXTRA_HEADERS = ["16 Sahibinden Listings", "17 Endeksa Alerts", "18 SHIFT"];
const DAILY_WIDTH = 20 + DAILY_EXTRA_HEADERS.length;   // A..T + extras = 23 columns (A..W)
const LAST_COL = String.fromCharCode(64 + DAILY_WIDTH); // "W"

// ---- KW Kitapları: MREA + SHIFT + The ONE Thing birleşik 30 haftalık program (2026-12-03: ekrandan okuma, p = haftalık PDF + oturum sayfaları). Mon of each week → reading + adaptation + output ----
const SHIFT_PLAN = [
  {mon:"2026-11-30", t:"MREA · Önsöz, Giriş, Genel Bakış", p:"Hafta_01_Okuma.pdf · Salı s. 2–14 · Cuma s. 15–27", a:"Bugünkü fotoğrafını çek: 2026 işlem sayısı, ortalama satış fiyatı, ortalama komisyon, GCI, gider, net. KW SHIFT 6 Strateji (1–2/6) AHA'larını not et", o:"Başlangıç fotoğrafı (1 sayfa): 2026 GCI, işlem, ort. fiyat, net"},
  {mon:"2026-12-07", t:"ONE · Tek Şey, Domino Etkisi, Başarı İz Bırakır + SHIFT · Giriş (Denge Yasası)", p:"Hafta_02_Okuma.pdf · Salı s. 2–16 · Cuma s. 17–36", a:"Çankaya, Gölbaşı, İncek, Oran için pazar payı tabanı; Odak Sorusu'nun ilk taslağı: 2027'de işinde ilk dominonu ne devirir. SHIFT 6 Strateji (3–4/6) AHA'ları", o:"Ankara pazar payı tabanı + 2027 hedef payı + \"tek şeyim\" taslağı (1 cümle)"},
  {mon:"2026-12-14", t:"MREA · Altı Yanılgı + ONE · Her Şey Eşit Önemli Değil, Çoklu Görev", p:"Hafta_03_Okuma.pdf · Salı s. 2–19 · Cuma s. 20–42", a:"Seni sınırlayan varsayımları yaz (ör. \"premium Ankara'da hacim sınırlı\"); yapılacaklar listeni başarı listesine çevir (80/20). SHIFT 6 Strateji (5–6/6) AHA'ları", o:"6 yanılgı öz değerlendirmesi + başarı listesi (sonucun yüzde 80'ini getiren işler)"},
  {mon:"2026-12-21", t:"MREA · Milyon Gibi Düşün: 9 düşünce", p:"Hafta_04_Okuma.pdf · Salı s. 2–16 · Cuma s. 17–31", a:"Büyük Neden'ini yaz; 9 düşünce biçimine 1–10 puan ver, en düşük ikisi için bir alışkanlık seç", o:"Büyük Neden (1 paragraf) + 9 düşünce karnesi"},
  {mon:"2026-12-28", t:"ONE · Odak Sorusu, Başarı Alışkanlığı, Büyük Cevaplara Giden Yol", p:"Hafta_05_Okuma.pdf · Salı s. 2–14 · Cuma s. 15–28", a:"Hedefini şimdiye kadar indir: bir gün → 5 yıl → 2027 → bu ay → bu hafta → bugün; her basamakta Odak Sorusu", o:"\"Hedefi şimdiye indir\" sayfası (işin ve kişisel hayatın için birer sütun)"},
  {mon:"2027-01-04", t:"MREA · Üç L + Sekiz Hedef Kategorisi", p:"Hafta_06_Okuma.pdf · Salı s. 2–12 · Cuma s. 13–23", a:"Leads, Listings, Leverage için bugünkü durumun; 2027 hedeflerini 8 kategoride yaz; tepeye geçen haftanın tek hedefini koy", o:"2027 hedef sayfası (8 kategori, tepede tek hedef)"},
  {mon:"2027-01-11", t:"MREA · Milyon Kazan + Economic Model · SHIFT · #1 Get Real", p:"Hafta_07_Okuma.pdf · Salı s. 2–12 · Cuma s. 13–23", a:"Hedef netten geriye hesapla: GCI → işlem → listeleme → randevu → lead. Dönüşüm oranlarını son 8 haftanın Tracker gerçeklerinden al", o:"Economic Model v1 + gerçeklik raporu (temas, randevu, skor ortalaması)"},
  {mon:"2027-01-18", t:"MREA · Lead Generation Model", p:"Hafta_08_Okuma.pdf · Salı s. 2–10 · Cuma s. 11–20", a:"Veritabanını Met / Haven't Met olarak ayır; 8x8, 33 Touch ve 12 Direct programlarını ESKİ / YENİ / YABANCI dokunuş planına eşle", o:"2027 lead üretim takvimi: kime 8x8, kime 33 Touch, kime 12 Direct"},
  {mon:"2027-01-25", t:"SHIFT · #4 Find the Motivated (1) + ONE · Verimlilik İçin Yaşa (time block)", p:"Hafta_09_Okuma.pdf · Salı s. 2–18 · Cuma s. 19–34", a:"ESKİ / YENİ / YABANCI ve süresi dolan, sahibinden satan ilanlar için mesaj + teklif; günde 4 saatlik tek şey bloğunu takvime koy", o:"Hedef kitle × mesaj × teklif matrisi + tek şey zaman bloğu"},
  {mon:"2027-02-01", t:"SHIFT · #4 Find the Motivated (2) + ONE · Dört Hırsız", p:"Hafta_10_Okuma.pdf · Salı s. 2–18 · Cuma s. 19–33", a:"Yıllık time block: önce izinler ve Minneapolis dönemi, sonra lead blokları; bloğunu çalan dört hırsıza karşı kurallar", o:"2027 takvimi (izinler önce) + dört hırsız savunma kuralları"},
  {mon:"2027-02-08", t:"SHIFT · #6 Catch People in Your Web", p:"Hafta_11_Okuma.pdf · Salı s. 2–14 · Cuma s. 15–27", a:"Web sitesi, Instagram, LinkedIn; ince yem teklifi; formdan CRM'e akış", o:"2 ince yem (bölge raporu, Golden Visa rehberi) + yakalama akışı"},
  {mon:"2027-02-15", t:"MREA · Budget Model + SHIFT · #2 Re-Margin", p:"Hafta_12_Okuma.pdf · Salı s. 2–11 · Cuma s. 12–19", a:"Gophers Finance giderlerini MREA'nın 9 gider kategorisine dağıt (\"çeşitli\" yok); her kalem için getiri; kırmızı ışık / yeşil ışık", o:"Bütçe modeli + gider getiri listesi: kes · koru · büyüt"},
  {mon:"2027-02-22", t:"MREA · Organizational Model + SHIFT · #3 Do More with Less", p:"Hafta_13_Okuma.pdf · Salı s. 2–15 · Cuma s. 16–27", a:"6 temel yetkinlik × kim en iyi yapar: sen, Selin, KW Borsa, dış hizmet; ilk yardım nereden gelmeli", o:"Kaldıraç haritası + devredilecek 3 iş"},
  {mon:"2027-03-01", t:"MREA · Milyoner Modelleri: Economic + Lead Gen", p:"Hafta_14_Okuma.pdf · Salı s. 2–11 · Cuma s. 12–21", a:"Kitabın ABD rakamlarını kendi ortalama fiyat ve komisyonunla değiştir; önce satıcı listelemesi stratejisi", o:"Economic Model v2 (Ankara ve Minnesota ayrı satır)"},
  {mon:"2027-03-08", t:"MREA · Organizational Model: işe alım yolu ve ücret", p:"Hafta_15_Okuma.pdf · Salı s. 2–11 · Cuma s. 12–22", a:"İşe alım sırası (önce idari asistan); yedi işe alım kaynağı; ücret seçenekleri. Türkiye'de sigorta ve ücret yapısını muhasebeciyle teyit et", o:"İlk kaldıraç işe alım profili + iş tanımı (1 sayfa)"},
  {mon:"2027-03-15", t:"SHIFT · #5 Get to the Table: lead dönüşümü", p:"Hafta_16_Okuma.pdf · Salı s. 2–14 · Cuma s. 15–27", a:"EKM 5 Soru + itiraz kütüphanesiyle birleştir; haftada 3 rol provası", o:"3 telefon senaryosu (alıcı, satıcı, yabancı) + 10 kapanış cümlesi"},
  {mon:"2027-03-22", t:"SHIFT · #7 Price Ahead of the Market", p:"Hafta_17_Okuma.pdf · Salı s. 2–12 · Cuma s. 13–23", a:"KRB sunumuna fırsat penceresi + enflasyondan arındırılmış bekleme kaybı", o:"Güncellenmiş KRB şablonu, bir aktif ilanda test"},
  {mon:"2027-03-29", t:"SHIFT · #8 Stand Out + MREA · Net a Million: Leads", p:"Hafta_18_Okuma.pdf · Salı s. 2–11 · Cuma s. 12–22", a:"Satıcıya hazırlık listesi ve çekim standardı; lead takibini başkası üzerinden izleme ve lead bloğunu koruma", o:"Satıcı hazırlık listesi + çekim standardı + korunan lead bloğu kuralları"},
  {mon:"2027-04-05", t:"SHIFT · #9 Create Urgency", p:"Hafta_19_Okuma.pdf · Salı s. 2–16 · Cuma s. 17–31", a:"İstekli / isteksiz alıcı ayrımı CRM'de; isteksizler yetiştirme programına (33 Touch)", o:"Alıcı aciliyet sunumu + CRM etiketi"},
  {mon:"2027-04-12", t:"MREA · Net a Million: Listings + Leverage", p:"Hafta_20_Okuma.pdf · Salı s. 2–11 · Cuma s. 12–22", a:"Ayda alman gereken minimum listeleme sayısı; R/T/C/K (işe al, eğit, danış, tut); doğru standartlara hesap verebilirlik", o:"Aylık minimum listeleme sayısı + standartlar ve hesap verebilirlik tablosu"},
  {mon:"2027-04-19", t:"SHIFT · #10 Expand the Options", p:"Hafta_21_Okuma.pdf · Salı s. 2–14 · Cuma s. 15–27", a:"Türkiye'de uygulanabilir finansman seçenekleri; banka ve avukatla teyit", o:"Teyitli 6 finansman seçeneği listesi"},
  {mon:"2027-04-26", t:"SHIFT · #11 Market of the Moment + MREA · Net: Money", p:"Hafta_22_Okuma.pdf · Salı s. 2–12 · Cuma s. 13–23", a:"İcralık, bankadan satılık, kamu ihaleleri; yatırımcı alıcı segmenti; bütçeye bağlı kal", o:"Yatırımcı listesi (CRM) + ihale / icra takip rutini + aylık bütçe kontrolü"},
  {mon:"2027-05-03", t:"SHIFT · #12 Bulletproof the Transaction", p:"Hafta_23_Okuma.pdf · Salı s. 2–16 · Cuma s. 17–31", a:"Tapuya kadar risk noktaları; işlem iletişim şablonu", o:"İşlem kontrol listesi + haftalık \"ne oldu, sırada ne var\" mesajı"},
  {mon:"2027-05-10", t:"MREA · Net a Million: Sen + ONE · Disiplin, İrade", p:"Hafta_24_Okuma.pdf · Salı s. 2–14 · Cuma s. 15–27", a:"Yüzde 20 listesi; irade en yüksekken (sabah) en önemli işi yap; 66 günlük tek alışkanlık seç", o:"Benim yüzde 20 listem + 66 günlük alışkanlık seçimi"},
  {mon:"2027-05-17", t:"ONE · Dengeli Hayat, Büyük Kötüdür, Amaçla Yaşa", p:"Hafta_25_Okuma.pdf · Salı s. 2–17 · Cuma s. 18–33", a:"Dengeyi değil karşı ağırlığı planla: işte nerede bilerek dengesiz kalırsın, hayatta nerede asla; Büyük Neden'ini amaçla bağla", o:"Karşı ağırlık planı + amaç cümlesi (4. haftanın Büyük Neden'iyle karşılaştır)"},
  {mon:"2027-05-24", t:"MREA · Milyon Al + ONE · Öncelikle Yaşa", p:"Hafta_26_Okuma.pdf · Salı s. 2–18 · Cuma s. 19–36", a:"Aktif ve pasif gelir ayrımı; 7. seviye; amacından önceliğe: hedefi şimdiye indiren zincir", o:"Pasif gelir haritası (Lizbon, Riga, Minnesota portföyü, KW kâr paylaşımı ve yönlendirme ağacı)"},
  {mon:"2027-05-31", t:"ONE · Üç Taahhüt + MREA · Odakla Birleştir", p:"Hafta_27_Okuma.pdf · Salı s. 2–19 · Cuma s. 20–38", a:"Ustalık, girişimci yaklaşımdan amaçlı yaklaşıma (E'den P'ye), hesap verebilirlik döngüsü; kişisel plan, time block, hesap verebilirlik ortağı", o:"Hesap verebilirlik sistemi: kime, ne sıklıkla, hangi rakamla"},
  {mon:"2027-06-07", t:"ONE · Yolculuk + Uygulamaya Koy + SHIFT · The Gift of Shift", p:"Hafta_28_Okuma.pdf · Salı s. 2–14 · Cuma s. 15–27", a:"29 haftanın çıktılarından hangisi kalıcı oldu; üç kitabın tek sayfalık birleşik planı", o:"Benim tek sayfalık planım (MREA + SHIFT + ONE Thing)"},
  {mon:"2027-06-14", t:"MREA · Ekler: kâr-zarar ve bilanço", p:"Hafta_29_Okuma.pdf · Salı s. 2–7 · Cuma s. 8–13", a:"Gophers Finance'i MREA hesap planı mantığıyla kâr-zarar tablosuna; iş bilançosu", o:"Gophers Realty kâr-zarar tablosu (MREA formatı) + bilanço"},
  {mon:"2027-06-21", t:"30 hafta değerlendirme", p:"Hafta_30_Okuma.pdf (sadece özet)", a:"Başlangıç fotoğrafı, pazar payı tabanı, tek şey cümlesi ve Economic Model v1'i bugünle karşılaştır; Tracker oturum oranı", o:"Kalıcı rutin: al · bırak kararları"}
];
function shiftWeek(iso){ const m = mondayOf(iso), i = SHIFT_PLAN.findIndex(x => x.mon === m); return i < 0 ? null : Object.assign({w:i+1, n:SHIFT_PLAN.length}, SHIFT_PLAN[i]); }
const TASK_COLS = ["TaskID","CreatedDate","Title","Bucket","DueDate","Priority","Source","Notes","PlannerSynced","PlannerTaskID","Status","CompletedDate","PlannerUpdate"];

const pad2 = n => String(n).padStart(2, "0");
function isoOf(d){ return d.getFullYear()+"-"+pad2(d.getMonth()+1)+"-"+pad2(d.getDate()); }
function parseISO(s){ const [y,m,d] = s.split("-").map(Number); return new Date(y, m-1, d); }
function addDaysISO(s, n){ const d = parseISO(s); d.setDate(d.getDate()+n); return isoOf(d); }
function serial(iso){ const [y,m,d] = iso.split("-").map(Number); return Math.round((Date.UTC(y,m-1,d) - Date.UTC(1899,11,30)) / 864e5); }
function fromSerial(n){ const d = new Date(Date.UTC(1899,11,30) + Number(n)*864e5); return d.getUTCFullYear()+"-"+pad2(d.getUTCMonth()+1)+"-"+pad2(d.getUTCDate()); }
function mondayOf(iso){ const d = parseISO(iso); const w = (d.getDay()+6)%7; d.setDate(d.getDate()-w); return isoOf(d); }
const DOW_EN = ["Sun","Mon","Tue","Wed","Thu","Fri","Sat"];

function dayScore(r, touchTarget){
  if(!r) return "";
  let any = false, s = 0;
  for(const i of ITEMS){ const v = r[i.k]; if(v !== undefined && v !== null && v !== "") any = true; }
  if(!any) return "";
  for(const k of YN_KEYS){ if(r[k] === "Y" || r[k] === "N/A") s++; }
  if(Number(r.touch||0) >= touchTarget) s++;
  if(Number(r.appt||0) >= 1) s++;
  if(r.energy !== undefined && r.energy !== "" && r.energy !== null && r.mood !== undefined && r.mood !== "" && r.mood !== null) s++;
  return s;
}

