import fs from 'node:fs/promises';
import path from 'node:path';
import { pathToFileURL } from 'node:url';
const ROOT = process.cwd();
const WORKSPACE = path.join(ROOT, 'ProyekABD');
const BUILD = path.join(WORKSPACE, '.pptx-build');
const OUT = path.join(WORKSPACE, 'presentasi', 'Presentasi_EDA_KKBox.pptx');
const RUNTIME = 'C:/Program Files/WindowsApps/OpenAI.CodexPrimaryRuntime.v26-1209-891-0_26.1209.891.0_x64__3k8sg7r9htsxt/dependencies/node/node_modules';
const SKILL = 'C:/Users/HYPE R Series/.codex/plugins/cache/openai-primary-runtime/presentations/26.1209.11451/skills/presentations';
const { Presentation, PresentationFile } = await import(pathToFileURL(path.join(RUNTIME,'@oai/artifact-tool/dist/artifact_tool.mjs')).href);
const { defineLayoutSlot, fillLayoutSlot } = await import(pathToFileURL(path.join(SKILL,'container_tools/native_layout_slots.mjs')).href);
const { resolvePresentationFont, finalizePresentation } = await import(pathToFileURL(path.join(SKILL,'container_tools/artifact_tool_utils.mjs')).href);
const FONT = resolvePresentationFont();
const W=1280,H=720;
const C={navy:'#14283F',navy2:'#203A56',teal:'#27A6A1',tealLight:'#DDF3F1',orange:'#E88955',orangeLight:'#FCE9DE',ink:'#1C2B3A',muted:'#657487',line:'#D7DFE7',paper:'#F5F7FA',white:'#FFFFFF',red:'#BD3B3B',redLight:'#F9E5E3',blue:'#547FA8',blueLight:'#E5EEF7',green:'#2E806B'};
const pres=Presentation.create({slideSize:{width:W,height:H}});
const bodyLayout=pres.layouts.add('Konten');
const titleSlot=defineLayoutSlot(bodyLayout,{name:'Title',type:'title',index:0,position:{left:64,top:38,width:1152,height:54},style:{fontSize:'31pt',bold:true,color:C.navy,typeface:FONT,insets:0,verticalAlignment:'middle'}});
function rect(slide,x,y,w,h,fill,opts={}){return slide.shapes.add({name:opts.name,geometry:opts.geometry||'rect',position:{left:x,top:y,width:w,height:h},fill,line:{style:'solid',fill:opts.stroke||'none',width:opts.sw||0}})}
function text(slide,str,x,y,w,h,opts={}){const s=slide.shapes.add({name:opts.name,geometry:'textbox',position:{left:x,top:y,width:w,height:h},fill:'none',line:{style:'solid',fill:'none',width:0}});s.text=String(str);s.text.style={fontSize:opts.size||'18pt',color:opts.color||C.ink,bold:!!opts.bold,typeface:FONT,alignment:opts.align||'left',verticalAlignment:opts.valign||'top',insets:0,wrap:true,...(opts.italic?{italic:true}:{})};return s}
function line(slide,x,y,w,h,color=C.line){rect(slide,x,y,w,h,color)}
function bullet(slide,str,x,y,w,opts={}){rect(slide,x,y+8,8,8,opts.dot||C.teal,{geometry:'ellipse'});text(slide,str,x+22,y,w-22,opts.h||48,{size:opts.size||'17pt',color:opts.color||C.ink})}
function body(title,sub=''){const s=pres.slides.add({layout:'Konten'});fillLayoutSlot(s,titleSlot,title);rect(s,64,101,54,4,C.teal);if(sub)text(s,sub,64,118,1140,44,{size:'15pt',color:C.muted});text(s,String(pres.slides.items.length).padStart(2,'0'),1186,676,38,20,{size:'11.5pt',color:C.muted,align:'right'});text(s,'PROYEK ANALISIS BIG DATA  /  KKBOX CHURN',64,676,700,20,{size:'11.5pt',color:C.muted});return s}
function panel(slide,x,y,w,h,title,sub=''){rect(slide,x,y,w,h,C.white,{stroke:C.line,sw:1});text(slide,title,x+20,y+16,w-40,28,{size:'17pt',bold:true,color:C.navy});if(sub)text(slide,sub,x+20,y+49,w-40,35,{size:'12.5pt',color:C.muted})}
function note(slide,s){slide.speakerNotes.text=s;}
// 1 Cover — a simple editable visual motif about observed activity becoming a churn signal.
{
 const s=pres.slides.add();s.background.fill=C.navy;
 rect(s,0,0,16,H,C.teal);
 text(s,'ANALISIS DATA  •  KKBOX',74,76,700,28,{size:'14pt',bold:true,color:'#8DD8D3'});
 text(s,'Dari data aktivitas\nke prediksi churn',74,152,740,150,{size:'38pt',bold:true,color:C.white});
 text(s,'Exploratory data analysis, preprocessing, dan baseline machine learning',78,332,650,68,{size:'19pt',color:'#D7E1EA'});
 text(s,'Proyek Analisis Big Data',78,548,520,30,{size:'17pt',bold:true,color:C.white});
 text(s,'Reynard  •  Marco  •  Josh',78,585,520,28,{size:'15pt',color:'#B8C7D6'});
 text(s,'2026',78,634,120,20,{size:'12pt',color:'#8FA3B8'});
 // Editable abstract activity bars and threshold line.
 const xs=[860,916,972,1028,1084,1140], hs=[130,205,158,282,222,325];
 xs.forEach((x,i)=>{rect(s,x,580-hs[i],30,hs[i],i===5?C.orange:C.teal,{geometry:'roundRect'});});
 line(s,835,332,375,3,'#A9B9C8');
 text(s,'aktivitas',836,600,120,20,{size:'11.5pt',color:'#A9B9C8'});
 rect(s,1085,300,11,11,C.orange,{geometry:'ellipse'});text(s,'sinyal churn',1105,294,150,25,{size:'11.5pt',color:'#E7B99E'});
 note(s,'Pembuka: Presentasi ini menjelaskan bagaimana dataset KKBox disiapkan dan dipakai untuk membuat model awal prediksi churn. Tujuannya menunjukkan proses yang sudah dilakukan, bukan mengklaim model produksi.');
}
// 2 Coverage
{
 const s=body('Notebook mencakup tiga tahap tugas','Isi yang dinilai pada notebook terbaru mencakup analisis, transformasi data, dan baseline prediksi.');
 const items=[['01','Exploratory data analysis','Skema, ukuran tabel, kelengkapan data, distribusi target, statistik fitur, dan grafik ringkas.'],['02','Data preprocessing','Pembersihan nilai tidak valid, imputasi median, capping outlier, standardisasi, serta pembentukan fitur.'],['03','Early ML model creation','Regresi logistik Spark ML, sampel latih 99.960 pengguna, dan evaluasi pada holdout.']];
 items.forEach((it,i)=>{const y=190+i*135;rect(s,68,y,68,68,i===0?C.teal:i===1?C.blue:C.orange,{geometry:'roundRect'});text(s,it[0],68,y+18,68,34,{size:'20pt',bold:true,color:C.white,align:'center'});text(s,it[1],164,y,400,35,{size:'21pt',bold:true,color:C.navy});text(s,it[2],164,y+42,1000,57,{size:'16pt',color:C.muted});});
 note(s,'Jelaskan bahwa penilaian ini berdasarkan kode dan output yang tersimpan di file notebook yang diberikan. Semua tahap sudah memiliki sel kode; hasil utama juga sudah terekam. Preprocessing menggunakan winsorization/capping, bukan menghapus baris outlier secara keseluruhan.');
}
// 3 Data scale
{
 const s=body('Data KKBox mencakup 4 tabel utama','Notebook membaca tabel gabungan untuk transaksi dan log, serta tabel label dan profil anggota.');
 const vals=[['410,5 juta','baris user logs','Aktivitas streaming pengguna'],['23,0 juta','baris transaksi','Pembayaran dan masa langganan'],['6,77 juta','profil anggota','Demografi dan registrasi'],['1,08 juta','label pengguna','Gabungan train_v2 dan train']];
 vals.forEach((v,i)=>{const x=66+i*296;panel(s,x,212,270,155,v[1]);text(s,v[0],x+20,262,230,42,{size:'25pt',bold:true,color:i===0?C.teal:C.navy});text(s,v[2],x+20,316,230,40,{size:'13.5pt',color:C.muted});});
 text(s,'Sumber: output pembacaan Spark pada notebook. Ukuran log sangat besar, sehingga agregasi dilakukan per pengguna sebelum pemodelan.',68,409,1080,48,{size:'14pt',color:C.muted});
 // Flow editable
 const flow=[['members','profil'],['transactions','riwayat bayar'],['user logs','aktivitas'],['train','label']];
 flow.forEach((a,i)=>{let x=82+i*286;rect(s,x,505,210,66,i===3?C.navy:C.blueLight,{geometry:'roundRect'});text(s,a[0],x+12,512,186,25,{size:'16pt',bold:true,color:i===3?C.white:C.navy,align:'center'});text(s,a[1],x+12,540,186,20,{size:'12pt',color:i===3?'#D7E1EA':C.muted,align:'center'});if(i<3){text(s,'→',x+224,519,48,34,{size:'22pt',bold:true,color:C.teal,align:'center'});}});
 note(s,'Data dibaca oleh Spark sebagai teks, kemudian kolom yang dipakai dikonversi secara eksplisit. Dua file transaksi digabung, dua file user logs digabung. Label dari train_v2 menjadi prioritas; anggota yang hanya ada di train ditambahkan. User logs berjumlah 410.502.905 baris, sementara feature table menyusut ke tingkat pengguna.');
}
// 4 label distribution
{
 const s=body('Churn mencakup 12,43% label pengguna','Dari 1.082.190 pengguna, 12,43% berlabel churn dan 87,57% tidak churn.');
 panel(s,68,190,680,410,'Komposisi target','Proporsi label pada gabungan train_v2 dan train');
 const x0=118,y0=300,barW=560,barH=72;rect(s,x0,y0,barW*.8757,barH,C.blue);rect(s,x0+barW*.8757,y0,barW*.1243,barH,C.orange);
 text(s,'Tidak churn  87,57%',x0,y0+94,barW*.80,35,{size:'18pt',bold:true,color:C.blue});text(s,'Churn  12,43%',x0+318,y0+147,240,35,{size:'18pt',bold:true,color:C.orange});
 text(s,'947.710 pengguna',x0,y0+49,330,25,{size:'14pt',bold:true,color:C.white});text(s,'134.480',x0+barW*.8757,y0+25,100,25,{size:'12pt',bold:true,color:C.white,align:'center'});
 panel(s,788,190,420,410,'Implikasi untuk evaluasi');
 bullet(s,'Akurasi dapat tinggi meski banyak pelanggan churn terlewat.',812,262,370,{h:70});
 bullet(s,'Periksa recall dan PR-AUC, bukan akurasi saja.',812,355,370,{h:65});
 bullet(s,'Pertimbangkan penyeimbangan kelas atau perubahan threshold.',812,445,370,{h:80});
 note(s,'Kelas churn berjumlah 134.480 dari total 1.082.190 atau 12,43%. Kelas tidak churn berjumlah 947.710 atau 87,57%. Imbalance ini menjelaskan mengapa akurasi tidak cukup untuk menilai kegunaan model churn.');
}
// 5 data quality
{
 const s=body('Kualitas data perlu dibersihkan','Missing value dan rentang usia yang tidak masuk akal memengaruhi kualitas fitur profil.');
 panel(s,68,193,532,370,'Kelengkapan members_v3');
 text(s,'gender',92,265,180,28,{size:'17pt',bold:true,color:C.navy});rect(s,92,307,440,24,C.line);rect(s,92,307,440*.6543,24,C.orange);text(s,'65,43% missing',92,345,310,34,{size:'22pt',bold:true,color:C.orange});text(s,'4.429.505 dari 6.769.473 profil',92,389,430,28,{size:'14pt',color:C.muted});
 text(s,'gender tidak dimasukkan ke matriks 19 fitur model.',92,459,430,50,{size:'15pt',color:C.ink});
 panel(s,630,193,578,370,'Kualitas usia (bd)');
 text(s,'Minimum mentah',658,265,245,25,{size:'14pt',color:C.muted});text(s,'−3.152',658,292,220,45,{size:'25pt',bold:true,color:C.red});text(s,'Maksimum mentah',932,265,220,25,{size:'14pt',color:C.muted});text(s,'2.016',932,292,220,45,{size:'25pt',bold:true,color:C.red});
 line(s,658,354,515,1);text(s,'Rentang wajar yang dipakai',658,378,280,25,{size:'14pt',color:C.muted});text(s,'0–100 tahun',658,411,300,36,{size:'22pt',bold:true,color:C.teal});text(s,'Di luar rentang ditandai sebagai missing sebelum imputasi.',658,467,500,48,{size:'15pt',color:C.ink});
 text(s,'Label train_v2: tidak ada nilai target atau ID yang missing.',70,592,1090,30,{size:'14pt',color:C.muted});
 note(s,'Output missing report menunjukkan gender missing pada 4.429.505 baris dari 6.769.473 anggota, setara 65,43%. Kode fitur memilih city, bd, registered_via, dan umur registrasi; gender tidak masuk. Statistik mentah usia memperlihatkan nilai -3152 hingga 2016, sehingga kode hanya mempertahankan 0–100 dan menjadikan sisanya null. Nilai null kemudian diimputasi median.');
}
// 6 Features
{
 const s=body('19 fitur merangkum profil dan riwayat','Agregasi mereduksi transaksi dan log ke satu baris per pengguna sebelum join dengan profil.');
 const groups=[{x:70,w:350,color:C.teal,title:'Profil anggota · 4',items:['City','Umur (bd)','Metode registrasi','Lama sejak registrasi']},{x:465,w:350,color:C.blue,title:'Transaksi · 8',items:['Jumlah transaksi','Rata-rata hari paket','Rata-rata harga dan bayar','Total pembayaran','Rasio pembatalan','Variasi metode bayar','Jarak dari transaksi terakhir']},{x:860,w:350,color:C.orange,title:'Aktivitas · 7',items:['Jumlah hari log','Total dan rata-rata durasi','Lagu unik','Pemutaran penuh','Pemutaran singkat','Jarak dari log terakhir']}];
 groups.forEach(g=>{panel(s,g.x,200,g.w,390,g.title);g.items.forEach((it,i)=>bullet(s,it,g.x+22,260+i*43,g.w-36,{size:'14.5pt',h:34,dot:g.color}));});
 text(s,'Output feature table: 1.082.190 pengguna × 19 fitur prediktor.',72,613,1100,28,{size:'15pt',bold:true,color:C.navy});
 note(s,'Ceritakan proses rekayasa fitur: transaksi memberi indikator frekuensi, nominal, pembatalan, variasi metode, dan recency; user logs memberi intensitas dan pola mendengarkan; members memberi profil dan umur akun. Tanggal terakhir pada transaksi/log diringkas menjadi selisih hari dari tanggal maksimum yang ada pada masing-masing file. Perlu diingat bahwa tanggal acuan global ini belum membuktikan fitur bebas kebocoran terhadap masa label.');
}
// 7 preprocessing
{
 const s=body('Preprocessing belajar dari data train','Statistik untuk capping, imputasi, dan normalisasi dipelajari dari sampel latih.');
 const steps=[['1','Pembersihan','ID unik; nilai NaN/inf menjadi null; bd di luar 0–100 menjadi null.'],['2','Split dan sampel','Random split 80:20; train sampel 99.960 pengguna; holdout 216.191.'],['3','Outlier','Winsorization: nilai numerik dicap pada persentil 1 dan 99 dari sampel latih.'],['4','Missing value','Spark Imputer mengisi fitur numerik dengan median hasil fit pada train.'],['5','Skala fitur','StandardScaler dengan mean dan standar deviasi dari sampel train.']];
 steps.forEach((a,i)=>{const y=188+i*87;rect(s,74,y,44,44,i===2?C.orange:C.teal,{geometry:'ellipse'});text(s,a[0],74,y+7,44,30,{size:'17pt',bold:true,color:C.white,align:'center'});text(s,a[1],142,y,245,30,{size:'18pt',bold:true,color:C.navy});text(s,a[2],394,y,792,54,{size:'15pt',color:C.ink});if(i<steps.length-1)line(s,95,y+49,2,36,C.line);});
 text(s,'Catatan: outlier tidak dihapus sebagai baris; pengaruh ekstrem dibatasi dengan capping.',76,634,1080,25,{size:'13.5pt',bold:true,color:C.orange});
 note(s,'Urutan preprocessing penting untuk menghindari leakage dari holdout. Notebook membuat random split, sampel latih maksimal 100.000 lalu aktual 99.960. ApproxQuantile menghitung persentil 1% dan 99% dari sampel train, nilai di luarnya dicap. Median imputer di-fit pada train_cap, dan scaler juga fit pada data train. Teknik yang dipakai untuk outlier adalah winsorization/capping, jadi tidak benar jika dikatakan baris outlier dihapus.');
}
// 8 model setup
{
 const s=body('Regresi logistik menjadi baseline awal','Model Spark ML dilatih pada sebagian data dan dievaluasi pada holdout terpisah.');
 const x=[90,355,620,885]; const labels=[['80%','porsi split train'],['99.960','pengguna sampel train'],['19','fitur prediktor'],['50 iterasi','batas optimisasi']];
 labels.forEach((a,i)=>{rect(s,x[i],206,225,122,i===1?C.navy:C.white,{stroke:i===1?C.navy:C.line,sw:1});text(s,a[0],x[i]+14,227,197,43,{size:'25pt',bold:true,color:i===1?C.white:C.teal,align:'center'});text(s,a[1],x[i]+16,278,193,32,{size:'14pt',color:i===1?'#D8E3ED':C.muted,align:'center'});});
 panel(s,90,376,505,200,'Konfigurasi');bullet(s,'LogisticRegression Spark ML',116,439,440,{size:'16pt',h:35});bullet(s,'regParam = 0,05; elasticNetParam = 0',116,490,440,{size:'15pt',h:35});
 panel(s,650,376,535,200,'Data evaluasi');text(s,'Holdout 216.191 pengguna',676,441,470,33,{size:'19pt',bold:true,color:C.navy});text(s,'Threshold prediksi default 0,5',676,488,470,28,{size:'16pt',color:C.muted});
 note(s,'Ini model awal, bukan hasil tuning. Kode menggunakan LogisticRegression dengan maxIter 50, regParam 0,05, tanpa elastic net. Random split memakai seed 42. Sampel train aktual 99.960 pengguna; holdout memiliki 216.191. Penanganan label imbalance belum dimasukkan ke model.');
}
// 9 metrics
{
 const s=body('ROC-AUC 0,887 dan PR-AUC 0,641','AUC menunjukkan pemeringkatan yang menjanjikan, tetapi recall churn tetap rendah pada threshold default.');
 panel(s,68,194,735,402,'Skor evaluasi yang tersimpan','Precision, recall, dan F1 pada notebook adalah weighted average.');
 const ms=[['ROC-AUC',.8873,C.teal],['PR-AUC',.6407,C.orange],['Accuracy',.8980,C.blue],['Weighted precision',.8914,C.teal],['Weighted recall',.8980,C.blue],['Weighted F1',.8713,C.orange]];
 ms.forEach((m,i)=>{let y=268+i*48;text(s,m[0],96,y,220,25,{size:'14.5pt',color:C.ink});rect(s,325,y+2,390,18,C.line);rect(s,325,y+2,390*m[1],18,m[2]);text(s,(m[1]*100).toFixed(2)+'%',728,y-4,58,28,{size:'13pt',bold:true,color:C.navy,align:'right'});});
 panel(s,842,194,366,402,'Cara membaca');
 bullet(s,'ROC-AUC mengukur pemeringkatan seluruh threshold.',866,267,320,{size:'14pt',h:75});
 bullet(s,'PR-AUC lebih informatif saat churn jarang.',866,368,320,{size:'14pt',h:75});
 bullet(s,'Weighted scores dipengaruhi kelas mayoritas.',866,469,320,{size:'14pt',h:75});
 note(s,'Semua nilai diambil langsung dari output. Akurasi 89,80%; ROC-AUC 0,8873; PR-AUC 0,6407; weighted precision 0,8914; weighted recall 0,8980; weighted F1 0,8713. Precision/recall/F1 berasal dari MulticlassClassificationEvaluator metric weighted. Jangan mengartikan sebagai metrik kelas churn. AUC-PR 0,6407 memberi perspektif ranking yang berbeda.');
}
// 10 confusion
{
 const s=body('Recall churn hanya 22,5%','Confusion matrix memperlihatkan recall churn 22,5% meski precision churn 82,7%.');
 panel(s,68,194,650,410,'Confusion matrix','Aktual pada baris, prediksi pada kolom');
 text(s,'Prediksi tidak churn',385,257,180,28,{size:'13pt',bold:true,color:C.muted,align:'center'});text(s,'Prediksi churn',566,257,130,28,{size:'13pt',bold:true,color:C.muted,align:'center'});
 text(s,'Aktual tidak churn',92,327,220,30,{size:'14pt',bold:true,color:C.navy});rect(s,322,302,210,93,C.blueLight,{stroke:C.white,sw:3});text(s,'188.085',322,322,210,38,{size:'24pt',bold:true,color:C.navy,align:'center'});text(s,'benar tidak churn',322,363,210,24,{size:'12pt',color:C.muted,align:'center'});rect(s,535,302,160,93,C.orangeLight,{stroke:C.white,sw:3});text(s,'1.263',535,322,160,38,{size:'22pt',bold:true,color:C.navy,align:'center'});text(s,'false alarm',535,363,160,24,{size:'12pt',color:C.muted,align:'center'});
 text(s,'Aktual churn',92,441,220,30,{size:'14pt',bold:true,color:C.navy});rect(s,322,410,210,93,C.redLight,{stroke:C.white,sw:3});text(s,'20.792',322,430,210,38,{size:'24pt',bold:true,color:C.red,align:'center'});text(s,'churn terlewat',322,471,210,24,{size:'12pt',color:C.red,align:'center'});rect(s,535,410,160,93,C.tealLight,{stroke:C.white,sw:3});text(s,'6.051',535,430,160,38,{size:'22pt',bold:true,color:C.navy,align:'center'});text(s,'churn tertangkap',535,471,160,24,{size:'12pt',color:C.muted,align:'center'});
 panel(s,755,194,453,410,'Metrik kelas churn');text(s,'Precision',782,268,180,30,{size:'16pt',color:C.muted});text(s,'82,7%',1001,261,170,44,{size:'25pt',bold:true,color:C.teal,align:'right'});text(s,'Recall',782,336,180,30,{size:'16pt',color:C.muted});text(s,'22,5%',1001,329,170,44,{size:'25pt',bold:true,color:C.orange,align:'right'});text(s,'F1 kelas churn',782,404,200,30,{size:'16pt',color:C.muted});text(s,'35,4%',1001,397,170,44,{size:'25pt',bold:true,color:C.orange,align:'right'});line(s,782,458,388,1);text(s,'Threshold default 0,5',782,482,350,28,{size:'15pt',bold:true,color:C.navy});
 note(s,'Confusion matrix dari notebook: true negative 188.085; false positive 1.263; false negative 20.792; true positive 6.051. Precision churn = 6.051/(6.051+1.263)=82,7%; recall churn = 6.051/(6.051+20.792)=22,5%; F1 churn sekitar 35,4%. Jadi model yang memprediksi churn cenderung benar, tetapi melewatkan sekitar 77,5% pelanggan churn. Inilah alasan akurasi tidak cukup.');
}
// 11 limitations
{
 const s=body('Model ini masih perlu validasi temporal','Dua hal perlu diperiksa sebelum angka performa dipakai untuk klaim lebih kuat.');
 panel(s,70,188,540,380,'Perlu diperbaiki berikutnya');
 bullet(s,'Tetapkan cutoff observasi fitur yang cocok dengan masa label.',96,254,490,{size:'15.5pt',h:65,dot:C.orange});
 bullet(s,'Validasi dengan split temporal, bukan hanya random split.',96,336,490,{size:'15.5pt',h:65,dot:C.orange});
 bullet(s,'Tangani imbalance dan uji threshold / class weight.',96,418,490,{size:'15.5pt',h:65,dot:C.orange});
 bullet(s,'Bandingkan baseline dengan model alternatif.',96,500,490,{size:'15.5pt',h:55,dot:C.orange});
 panel(s,652,188,556,380,'Interpretasi saat ini');
 text(s,'Yang sudah didukung output',680,254,480,28,{size:'17pt',bold:true,color:C.teal});
 text(s,'AUC menunjukkan model dapat memeringkat risiko churn lebih baik daripada tebakan acak.',680,292,476,65,{size:'15pt',color:C.ink});
 text(s,'Yang belum dapat disimpulkan',680,382,480,28,{size:'17pt',bold:true,color:C.orange});
 text(s,'Recall churn masih rendah; cutoff waktu fitur dan label perlu diselaraskan agar kebocoran temporal dapat dikesampingkan.',680,420,476,88,{size:'15pt',color:C.ink});
 text(s,'[Perlu verifikasi: fitur agregat memakai riwayat penuh yang disediakan, belum dibatasi ke cutoff label.]',72,594,1138,36,{size:'12.5pt',color:C.red});
 note(s,'Catatan kritis: file transactions dan user_logs digabung lalu agregat terakhir/recency dihitung menggunakan tanggal maksimum global di seluruh file. Karena dua training label bisa mewakili periode berbeda, perlu memastikan semua transaksi/log terjadi sebelum tanggal prediksi. Random split tidak menguji generalisasi ke periode mendatang. Jangan menyebut model siap produksi.');
}
// 12 close
{
 const s=body('Tiga tahap tugas sudah selesai','Notebook memiliki kode dan output untuk EDA, preprocessing, dan pembuatan model awal.');
 const cs=[['EDA','Data besar, target churn 12,43%, gender sangat banyak missing, dan rentang usia mentah tidak wajar.'],['Preprocessing','Nilai tidak valid dibersihkan; outlier dicap; missing diimputasi median; fitur distandardisasi.'],['Early ML','Regresi logistik Spark pada sampel 99.960 pengguna; ROC-AUC 0,887 dan PR-AUC 0,641.']];
 cs.forEach((a,i)=>{let y=203+i*112;rect(s,78,y,174,72,i===0?C.teal:i===1?C.blue:C.navy,{geometry:'roundRect'});text(s,a[0],88,y+17,154,38,{size:'20pt',bold:true,color:C.white,align:'center'});text(s,a[1],284,y+4,880,64,{size:'16pt',color:C.ink});});
 rect(s,78,559,1105,54,C.navy,{geometry:'roundRect'});text(s,'Prioritas lanjutan: batasi fitur pada cutoff observasi, lalu tingkatkan recall churn.',98,571,1066,34,{size:'17pt',bold:true,color:C.white,align:'center'});
 text(s,'Sumber: notebook “EDA Proyek.ipynb”, output eksekusi tersimpan.',80,633,1040,24,{size:'12pt',color:C.muted});
 note(s,'Penutup: tugas sudah memenuhi tiga komponen. Sebutkan bahwa preprocessing menggunakan capping, bukan row deletion. Hasil model menjanjikan sebagai baseline pada AUC tetapi recall kelas churn 22,5% membatasi penggunaannya. Usulan utama untuk pekerjaan berikutnya: evaluasi temporal dengan cutoff observasi yang eksplisit dan perbaikan sensitivitas terhadap churn. Sumber angka: output notebook terbaru.');
}

await fs.mkdir(BUILD,{recursive:true});
await fs.mkdir(path.dirname(OUT),{recursive:true});
const renderDir=path.join(BUILD,'render');await fs.mkdir(renderDir,{recursive:true});
for(let i=0;i<pres.slides.items.length;i++){
 const blob=await pres.export({slide:pres.slides.items[i],format:'png',scale:1});
 await fs.writeFile(path.join(renderDir,`slide-${String(i+1).padStart(2,'0')}.png`),new Uint8Array(await blob.arrayBuffer()));
}
const montage=await pres.export({format:'webp',montage:true});await fs.writeFile(path.join(BUILD,'montage.webp'),new Uint8Array(await montage.arrayBuffer()));
const draft=path.join(BUILD,'candidate.pptx');
await (await PresentationFile.exportPptx(pres)).save(draft);
const expected='12192000,6858000'; // 1280x720 at 9525 EMU/px
const requirements={requestedContentSlideCount:11,requiredNativeChartOwnerSlides:[],requiredNativeTableOwnerSlides:[],layoutArgs:['--expected-slide-size-emu',expected,'--validate-bullet-geometry','--require-data-issue-slide','11']};
const result=await finalizePresentation({
 ...requirements,workspaceDir:ROOT,candidatePath:draft,finalPath:OUT,
 pythonExecutable:'C:/Program Files/WindowsApps/OpenAI.CodexPrimaryRuntime.v26-1209-891-0_26.1209.891.0_x64__3k8sg7r9htsxt/dependencies/python/python.exe',
 integrityValidatorPath:path.join(SKILL,'container_tools/inspect_presentation_package_integrity.py'),
 layoutValidatorPath:path.join(SKILL,'container_tools/inspect_presentation_layout_geometry.py'),
 fontPolicy:{basis:'default'},verifyArtifactToolImport:true,
 receiptPath:path.join(BUILD,'validation.json')
});
console.log(JSON.stringify({font:FONT,slideCount:pres.slides.items.length,out:OUT,result},null,2));









