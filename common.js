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
  {k:"i18", col:"W", n:"18", l:"MREA + SHIFT (30 dk)", h:"Sal · Cum · Cmt 20:00–20:30 okuma + uygulama", g:"zihin"},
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

// ---- MREA + SHIFT (Gary Keller) birleşik 25 haftalık program (2026-12-02, eski 16 haftalık SHIFT planının yerine): Mon of each week → reading + adaptation + output ----
const SHIFT_PLAN = [
  {mon:"2026-11-30", t:"MREA · Önsöz, Giriş, Genel Bakış", p:"MREA s. 21–46", a:"Bugünkü fotoğrafını çek: 2026 işlem sayısı, ortalama satış fiyatı, ortalama komisyon, GCI, gider, net. KW SHIFT 6 Strateji (1–2/6) AHA'larını not et", o:"Başlangıç fotoğrafı (1 sayfa): 2026 GCI, işlem, ort. fiyat, net"},
  {mon:"2026-12-07", t:"MREA · Altı Yanılgı + SHIFT · Giriş (Denge Yasası)", p:"MREA s. 47–64 · SHIFT s. 1–20", a:"Seni sınırlayan varsayımları yaz (ör. \"premium Ankara'da hacim sınırlı\"); Çankaya, Gölbaşı, İncek, Oran için pazar payı tabanı. SHIFT 6 Strateji (3–4/6) AHA'ları", o:"6 yanılgı öz değerlendirmesi + Ankara pazar payı tabanı ve 2027 hedef payı"},
  {mon:"2026-12-14", t:"MREA · Milyon Gibi Düşün: 9 düşünce", p:"MREA s. 67–96", a:"Büyük Neden'ini yaz; 9 düşünce biçimine 1–10 puan ver, en düşük ikisi için bir alışkanlık seç. SHIFT 6 Strateji (5–6/6) AHA'ları", o:"Büyük Neden (1 paragraf) + 9 düşünce karnesi"},
  {mon:"2026-12-21", t:"MREA · Üç L + Sekiz Hedef Kategorisi", p:"MREA s. 97–118", a:"Leads, Listings, Leverage için bugünkü durumun; 2027 hedeflerini 8 kategoride yaz", o:"2027 hedef sayfası (8 kategori)"},
  {mon:"2026-12-28", t:"MREA · Milyon Kazan + Economic Model · SHIFT · #1 Get Real", p:"MREA s. 119–132 · SHIFT s. 21–28", a:"Hedef netten geriye hesapla: GCI → işlem → listeleme → randevu → lead. Dönüşüm oranlarını son 8 haftanın Tracker gerçeklerinden al", o:"Economic Model v1 + gerçeklik raporu (temas, randevu, skor ortalaması)"},
  {mon:"2027-01-04", t:"MREA · Lead Generation Model", p:"MREA s. 133–151", a:"Veritabanını Met / Haven't Met olarak ayır; 8x8, 33 Touch ve 12 Direct programlarını ESKİ / YENİ / YABANCI dokunuş planına eşle", o:"2027 lead üretim takvimi: kime 8x8, kime 33 Touch, kime 12 Direct"},
  {mon:"2027-01-11", t:"SHIFT · #4 Find the Motivated (mesaj + time block)", p:"SHIFT s. 49–82", a:"ESKİ / YENİ / YABANCI ve süresi dolan, sahibinden satan ilanlar için mesaj + teklif; 09–12 bloğu: hazırlık 30 dk, aksiyon 2 sa, bakım 30 dk", o:"Hedef kitle × mesaj × teklif matrisi + 2027 takvimi (önce izinler ve Minneapolis dönemi)"},
  {mon:"2027-01-18", t:"SHIFT · #6 Catch People in Your Web", p:"SHIFT s. 109–134", a:"Web sitesi, Instagram, LinkedIn; ince yem teklifi; formdan CRM'e akış", o:"2 ince yem (bölge raporu, Golden Visa rehberi) + yakalama akışı"},
  {mon:"2027-01-25", t:"MREA · Budget Model + SHIFT · #2 Re-Margin", p:"MREA s. 152–157, 192–195 · SHIFT s. 29–36", a:"Gophers Finance giderlerini MREA'nın 9 gider kategorisine dağıt (\"çeşitli\" yok); her kalem için getiri; kırmızı ışık / yeşil ışık", o:"Bütçe modeli + gider getiri listesi: kes · koru · büyüt"},
  {mon:"2027-02-01", t:"MREA · Organizational Model + SHIFT · #3 Do More with Less", p:"MREA s. 158–171 · SHIFT s. 37–48", a:"6 temel yetkinlik × kim en iyi yapar: sen, Selin, KW Borsa, dış hizmet; ilk yardım nereden gelmeli", o:"Kaldıraç haritası + devredilecek 3 iş"},
  {mon:"2027-02-08", t:"MREA · Milyoner Modelleri: Economic + Lead Gen", p:"MREA s. 172–191", a:"Kitabın ABD rakamlarını kendi ortalama fiyat ve komisyonunla değiştir; önce satıcı listelemesi stratejisi", o:"Economic Model v2 (Ankara ve Minnesota ayrı satır)"},
  {mon:"2027-02-15", t:"MREA · Organizational Model: işe alım yolu ve ücret", p:"MREA s. 196–216", a:"İşe alım sırası (önce idari asistan); yedi işe alım kaynağı; ücret seçenekleri. Türkiye'de sigorta ve ücret yapısını muhasebeciyle teyit et", o:"İlk kaldıraç işe alım profili + iş tanımı (1 sayfa)"},
  {mon:"2027-02-22", t:"SHIFT · #5 Get to the Table: lead dönüşümü", p:"SHIFT s. 83–108", a:"EKM 5 Soru + itiraz kütüphanesiyle birleştir; haftada 3 rol provası", o:"3 telefon senaryosu (alıcı, satıcı, yabancı) + 10 kapanış cümlesi"},
  {mon:"2027-03-01", t:"SHIFT · #7 Price Ahead of the Market", p:"SHIFT s. 135–156", a:"KRB sunumuna fırsat penceresi + enflasyondan arındırılmış bekleme kaybı", o:"Güncellenmiş KRB şablonu, bir aktif ilanda test"},
  {mon:"2027-03-08", t:"SHIFT · #8 Stand Out + MREA · Net a Million: Leads", p:"SHIFT s. 157–166 · MREA s. 217–227", a:"Satıcıya hazırlık listesi ve çekim standardı; lead takibini başkası üzerinden izleme ve lead bloğunu koruma", o:"Satıcı hazırlık listesi + çekim standardı + korunan lead bloğu kuralları"},
  {mon:"2027-03-15", t:"SHIFT · #9 Create Urgency", p:"SHIFT s. 167–196", a:"İstekli / isteksiz alıcı ayrımı CRM'de; isteksizler yetiştirme programına (33 Touch)", o:"Alıcı aciliyet sunumu + CRM etiketi"},
  {mon:"2027-03-22", t:"MREA · Net a Million: Listings + Leverage", p:"MREA s. 228–248", a:"Ayda alman gereken minimum listeleme sayısı; R/T/C/K (işe al, eğit, danış, tut); doğru standartlara hesap verebilirlik", o:"Aylık minimum listeleme sayısı + standartlar ve hesap verebilirlik tablosu"},
  {mon:"2027-03-29", t:"SHIFT · #10 Expand the Options", p:"SHIFT s. 197–222", a:"Türkiye'de uygulanabilir finansman seçenekleri; banka ve avukatla teyit", o:"Teyitli 6 finansman seçeneği listesi"},
  {mon:"2027-04-05", t:"SHIFT · #11 Market of the Moment + MREA · Net: Money", p:"SHIFT s. 223–240 · MREA s. 249–252", a:"İcralık, bankadan satılık, kamu ihaleleri; yatırımcı alıcı segmenti; bütçeye bağlı kal", o:"Yatırımcı listesi (CRM) + ihale / icra takip rutini + aylık bütçe kontrolü"},
  {mon:"2027-04-12", t:"SHIFT · #12 Bulletproof the Transaction", p:"SHIFT s. 241–270", a:"Tapuya kadar risk noktaları; işlem iletişim şablonu", o:"İşlem kontrol listesi + haftalık \"ne oldu, sırada ne var\" mesajı"},
  {mon:"2027-04-19", t:"MREA · Net a Million: Sen (yüzde 20 + denge)", p:"MREA s. 253–262", a:"Sonucun yüzde 80'ini getiren yüzde 20'lik işlerin; enerjini yüksek tutan denge planı", o:"Benim yüzde 20 listem + enerji planı"},
  {mon:"2027-04-26", t:"MREA · Milyon Al: pasif gelir", p:"MREA s. 263–288", a:"Aktif ve pasif gelir ayrımı; 7. seviye; işin sensiz çalışması için üç kilit işe alım", o:"Pasif gelir haritası (Lizbon, Riga, Minnesota portföyü, KW kâr paylaşımı ve yönlendirme ağacı)"},
  {mon:"2027-05-03", t:"MREA · Odakla Birleştir + SHIFT · The Gift of Shift", p:"MREA s. 289–312 · SHIFT s. 271–283", a:"Kişisel plan, time block, hesap verebilirlik, ortam ve enerji; 25 haftanın çıktılarından hangisi kalıcı oldu", o:"Benim MREA + SHIFT planım (1 sayfa)"},
  {mon:"2027-05-10", t:"MREA · Ekler: kâr-zarar ve bilanço", p:"MREA s. 349–360 (isteğe bağlı: s. 313–348 gerçek hikâyeler)", a:"Gophers Finance'i MREA hesap planı mantığıyla kâr-zarar tablosuna; iş bilançosu", o:"Gophers Realty kâr-zarar tablosu (MREA formatı) + bilanço"},
  {mon:"2027-05-17", t:"25 hafta değerlendirme", p:"Tekrar", a:"Başlangıç fotoğrafı, pazar payı tabanı ve Economic Model v1'i bugünle karşılaştır; Tracker oturum oranı", o:"Kalıcı rutin: al · bırak kararları"}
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

