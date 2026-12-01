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
  {k:"i18", col:"W", n:"18", l:"SHIFT (30 dk)", h:"Sal · Cum · Cmt 20:00–20:30 okuma + uygulama", g:"zihin"},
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

// ---- SHIFT (Gary Keller) 16-week application program: Mon of each week → reading + adaptation + output ----
const SHIFT_PLAN = [
  {mon:"2026-11-30", t:"Giriş + Piyasa Değişir (Denge Yasası)", p:"s. 1–20", a:"Ankara bölgelerin için pazar payı tabanını çıkar; KW SHIFT 6 Strateji (1–2/6) AHA'larını not et", o:"Pazar payı tabanı + 2027 hedef payı (1 sayfa)"},
  {mon:"2026-12-07", t:"#1 Get Real, Get Right: zihniyet ve aksiyon", p:"s. 21–28", a:"Lead üretimi ve dönüşümü sende kalır; son 8 haftanın Tracker gerçekleri", o:"Gerçeklik raporu: temas, randevu, skor ortalaması"},
  {mon:"2026-12-14", t:"#2 Re-Margin: gider yönetimi", p:"s. 29–36", a:"Gophers Finance giderlerini getiri tablosuna koy; kırmızı ışık / yeşil ışık", o:"Gider getiri listesi: kes · koru · büyüt (1 Ocak Economic Model'e)"},
  {mon:"2026-12-21", t:"#3 Do More with Less: kaldıraç", p:"s. 37–48", a:"6 temel yetkinlik × kim en iyi yapar: sen, Selin, KW Borsa, dış hizmet", o:"Kaldıraç haritası + devredilecek 3 iş"},
  {mon:"2026-12-28", t:"#4 Find the Motivated (1): mesaj pazara uymalı", p:"s. 49–65", a:"ESKİ / YENİ / YABANCI ve süresi dolan, sahibinden satan ilanlar için mesaj + teklif", o:"Hedef kitle × mesaj × teklif matrisi"},
  {mon:"2027-01-04", t:"#4 Find the Motivated (2): time block", p:"s. 66–82", a:"09–12 bloğu: hazırlık 30 dk, aksiyon 2 sa, bakım 30 dk; yıllık time block", o:"2027 takvimi: izinler + lead blokları + Minneapolis dönemi"},
  {mon:"2027-01-11", t:"#5 Get to the Table: lead dönüşümü", p:"s. 83–108", a:"EKM 5 Soru + itiraz kütüphanesiyle birleştir; haftada 3 rol provası", o:"3 telefon senaryosu (alıcı, satıcı, yabancı) + 10 kapanış cümlesi"},
  {mon:"2027-01-18", t:"#6 Catch People in Your Web: internet lead'i", p:"s. 109–134", a:"Web sitesi, Instagram, LinkedIn; ince yem teklifi; formdan CRM'e akış", o:"2 ince yem (bölge raporu, Golden Visa rehberi) + yakalama akışı"},
  {mon:"2027-01-25", t:"#7 Price Ahead of the Market: fiyatlama", p:"s. 135–156", a:"KRB sunumuna fırsat penceresi + enflasyondan arındırılmış bekleme kaybı", o:"Güncellenmiş KRB şablonu, bir aktif ilanda test"},
  {mon:"2027-02-01", t:"#8 Stand Out: hazırlama ve sunum", p:"s. 157–166", a:"Satıcıya hazırlık listesi; fotoğraf ve video standardı", o:"Satıcı hazırlık listesi (1 sayfa) + çekim standardı"},
  {mon:"2027-02-08", t:"#9 Create Urgency: isteksiz alıcı", p:"s. 167–196", a:"İstekli / isteksiz ayrımı CRM'de; isteksizler yetiştirme programına", o:"Alıcı aciliyet sunumu + CRM etiketi"},
  {mon:"2027-02-15", t:"#10 Expand the Options: yaratıcı finansman", p:"s. 197–222", a:"Türkiye'de uygulanabilir seçenekler; banka ve avukatla teyit", o:"Teyitli 6 finansman seçeneği listesi"},
  {mon:"2027-02-22", t:"#11 Master the Market of the Moment", p:"s. 223–240", a:"İcralık, bankadan satılık, kamu ihaleleri; yatırımcı alıcı segmenti", o:"Yatırımcı listesi (CRM) + ihale / icra takip rutini"},
  {mon:"2027-03-01", t:"#12 Bulletproof the Transaction", p:"s. 241–270", a:"Tapuya kadar risk noktaları; işlem iletişim şablonu", o:"İşlem kontrol listesi + haftalık 'ne oldu, sırada ne var' mesajı"},
  {mon:"2027-03-08", t:"The Gift of Shift + genel tekrar", p:"s. 271–283", a:"12 taktikten hangisi kalıcı rutine girdi", o:"Benim SHIFT planım (1 sayfa)"},
  {mon:"2027-03-15", t:"90 gün değerlendirme", p:"Tekrar", a:"Pazar payı ve Economic Model'i başlangıçla karşılaştır", o:"Kalıcı rutin: al · bırak kararları"}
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

