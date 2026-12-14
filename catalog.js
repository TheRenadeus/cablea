'use strict';
/* Catálogos de Cablea: sistemas eléctricos, cables, puntos del plano, protecciones de tablero,
   equipos de rack y síntomas para el diagnóstico. Se carga antes de app.js.
   Las capacidades de corriente y los límites son referenciales: el instalador debe verificarlos
   con la norma vigente (en Chile, Pliegos Técnicos RIC de la SEC) y con la ficha del fabricante. */

/* ---------- sistemas ---------- */
const SYS={
 mono:{n:'Monofásico 220 V',s:'1F + N + T',v:220,ph:1,neu:1,ac:1},
 bi:{n:'Bifásico 380 V',s:'2F + N + T',v:380,ph:2,neu:1,ac:1},
 tri:{n:'Trifásico 380 V',s:'3F + N + T',v:380,ph:3,neu:1,ac:1},
 tri3:{n:'Trifásico 380 V sin neutro',s:'3F + T',v:380,ph:3,neu:0,ac:1},
 dc:{n:'Corriente continua',s:'+ / −',v:48,ph:0,neu:0,ac:0}
};
const DCV=[12,24,48,96,120,400,600,800,1000,1500];
const PF=.9; // factor de potencia supuesto para cargas de corriente alterna
// Conductores de cada sistema, con colores según IEC 60445 (los que adoptó el RIC en Chile).
const COND={
 mono:[['f','Fase','Café','#8b5a2b'],['n','Neutro','Azul','#1d4ed8'],['t','Tierra','Verde/amarillo','#16a34a']],
 bi:[['f','Fase L1','Café','#8b5a2b'],['f2','Fase L2','Negro','#1c1f23'],['n','Neutro','Azul','#1d4ed8'],['t','Tierra','Verde/amarillo','#16a34a']],
 tri:[['f','Fase L1','Café','#8b5a2b'],['f2','Fase L2','Negro','#1c1f23'],['f3','Fase L3','Gris','#8d949b'],['n','Neutro','Azul','#1d4ed8'],['t','Tierra','Verde/amarillo','#16a34a']],
 tri3:[['f','Fase L1','Café','#8b5a2b'],['f2','Fase L2','Negro','#1c1f23'],['f3','Fase L3','Gris','#8d949b'],['t','Tierra','Verde/amarillo','#16a34a']],
 dc:[['p','Positivo (+)','Rojo','#d62828'],['m','Negativo (−)','Negro','#1c1f23']]
};

/* ---------- secciones y capacidad de corriente ---------- */
const SECS=[0.75,1,1.5,2.5,4,6,10,16,25,35,50,70,95,120,150,185,240];
const AWG={0.75:'18',1:'17',1.5:'16',2.5:'14',4:'12',6:'10',10:'8',16:'6',25:'4',35:'2',50:'1/0',70:'2/0',95:'3/0',120:'4/0',150:'300 MCM',185:'350 MCM',240:'500 MCM'};
// Cobre, aislación 70 °C, en ducto, dos conductores cargados (A). Referencial.
const IZ={0.75:6,1:10,1.5:15,2.5:20,4:25,6:33,10:45,16:61,25:83,35:103,50:132,70:164,95:197,120:235,150:263,185:300,240:351};
const RHO_CU=.021,RHO_AL=.034; // Ω·mm²/m a temperatura de trabajo
// Conductor de protección en cobre, anexo 6.7 del RIC 06.
const tierraDe=s=>s<=25?s:s<=50?25:SECS.find(x=>x>=s/2)||s;

/* ---------- tipos de cable ---------- */
const CE={ // energía (corriente alterna y continua)
 nya:{n:'NYA (H07V-U) unipolar',d:'Cobre rígido 450/750 V, 70 °C',uni:1,t:70},
 thhn:{n:'THHN/THWN-2 unipolar',d:'Cobre 600 V, 90 °C',uni:1,t:90},
 h07vk:{n:'H07V-K flexible unipolar',d:'Cobre extraflexible 450/750 V, 70 °C',uni:1,t:70},
 eva:{n:'Libre de halógenos (H07Z1-K)',d:'Baja emisión de humo: hospitales, colegios, locales públicos',uni:1,t:90},
 nym:{n:'NYM multiconductor',d:'300/500 V, interior, a la vista',uni:0,t:70},
 rvk:{n:'RV-K 0,6/1 kV multiconductor',d:'Exterior y subterráneo, 90 °C',uni:0,t:90},
 xtu:{n:'XTU / XLPE subterráneo',d:'0,6/1 kV, enterrado o en ducto',uni:0,t:90},
 cord:{n:'Cordón flexible H05VV-F',d:'Artefactos móviles, hasta 2,5 mm²',uni:0,t:70,max:2.5},
 pv:{n:'Cable solar H1Z2Z2-K (PV1-F)',d:'Corriente continua hasta 1.500 V, resistente a UV',uni:1,t:90,dc:1},
 bat:{n:'Cable de batería extraflexible',d:'Bancos de baterías e inversores',uni:1,t:90,dc:1},
 alu:{n:'Aluminio (instalación antigua)',d:'Solo para registrar instalaciones existentes',uni:1,t:70,al:1}
};
const CU={ // datos de cobre
 c6:{n:'UTP Cat6',d:'1 Gb/s (10 Gb/s hasta 55 m)',max:90,cat:'Cat6'},
 c5e:{n:'UTP Cat5e',d:'1 Gb/s hasta 100 m',max:90,cat:'Cat5e'},
 c6f:{n:'F/UTP Cat6 apantallado',d:'Para zonas con interferencia eléctrica',max:90,cat:'Cat6'},
 c6x:{n:'UTP Cat6 exterior',d:'Doble chaqueta, resistente a UV y humedad',max:90,cat:'Cat6'},
 c6l:{n:'UTP Cat6 LSZH',d:'Libre de halógenos, edificios públicos',max:90,cat:'Cat6'},
 c6a:{n:'U/FTP Cat6A',d:'10 Gb/s hasta 100 m',max:90,cat:'Cat6A'},
 c6as:{n:'S/FTP Cat6A',d:'10 Gb/s, doble pantalla',max:90,cat:'Cat6A'},
 c7:{n:'S/FTP Cat7',d:'10 Gb/s, 600 MHz',max:90,cat:'Cat7'},
 c8:{n:'S/FTP Cat8',d:'25/40 Gb/s, solo hasta 30 m',max:30,cat:'Cat8'}
};
const CF={ // fibra óptica
 drop1:{n:'Fibra drop plana 1 hilo',d:'Monomodo G.657A, acometida',h:1,con:'SC/APC'},
 drop2:{n:'Fibra drop plana 2 hilos',d:'Monomodo G.657A',h:2,con:'SC/APC'},
 sm4:{n:'Fibra monomodo OS2 4 hilos',d:'G.652D, interior/exterior',h:4,con:'LC/UPC'},
 sm6:{n:'Fibra monomodo OS2 6 hilos',d:'G.652D, interior/exterior',h:6,con:'LC/UPC'},
 sm12:{n:'Fibra monomodo OS2 12 hilos',d:'G.652D, troncal',h:12,con:'LC/UPC'},
 sm24:{n:'Fibra monomodo OS2 24 hilos',d:'G.652D, troncal',h:24,con:'LC/UPC'},
 sm48:{n:'Fibra monomodo OS2 48 hilos',d:'G.652D, troncal',h:48,con:'LC/UPC'},
 om3_2:{n:'Fibra multimodo OM3 2 hilos',d:'10 Gb/s hasta 300 m',h:2,con:'LC/UPC',max:300},
 om3_12:{n:'Fibra multimodo OM3 12 hilos',d:'10 Gb/s hasta 300 m',h:12,con:'LC/UPC',max:300},
 om4_2:{n:'Fibra multimodo OM4 2 hilos',d:'10 Gb/s hasta 400 m',h:2,con:'LC/UPC',max:400},
 om4_12:{n:'Fibra multimodo OM4 12 hilos',d:'10 Gb/s hasta 400 m',h:12,con:'LC/UPC',max:400},
 adss12:{n:'Fibra ADSS aérea 12 hilos',d:'Autosoportada entre postes',h:12,con:'SC/APC'}
};
const CX={ // coaxial
 rg6:{n:'Coaxial RG6',d:'TV y satélite',max:100},
 rg59:{n:'Coaxial RG59',d:'CCTV análogo, tramos cortos',max:60},
 rg11:{n:'Coaxial RG11',d:'Tramos largos, baja pérdida',max:200}
};
const CAB={e:CE,utp:CU,fo:CF,cx:CX};
const CABDEF={e:'nya',utp:'c6',fo:'drop1',cx:'rg6'};
const KIND={e:'Circuito eléctrico',utp:'Cable de red',fo:'Fibra óptica',cx:'Cable coaxial'};

/* ---------- puntos del plano ----------
 g: e energía, d datos. z:'r' renovable. ab: sigla del símbolo. w: potencia típica (W).
 sec: sección sugerida (mm²). sy: sistema sugerido. poe: consumo PoE (W). lv: clase PoE (3 = 802.3bt).
 pt: puertos RJ45. m: material que suma a la cubicación. */
const NT={
 med:{n:'Empalme monofásico y medidor',s:'Empalme',g:'e',sec:6,src:1,m:'Empalme monofásico con medidor'},
 med3:{n:'Empalme trifásico y medidor',s:'Empalme 3F',g:'e',ab:'3F',sec:10,sy:'tri',src:1,m:'Empalme trifásico con medidor'},
 tab:{n:'Tablero eléctrico',s:'Tablero',g:'e',src:1},
 tsec:{n:'Tablero secundario',s:'Subtablero',g:'e',ab:'TD',sec:6,m:'Caja para tablero secundario'},
 caja:{n:'Caja de derivación',s:'Caja',g:'e',ab:'CD',m:'Caja de derivación con regleta'},
 pat:{n:'Puesta a tierra',s:'Tierra',g:'e',ab:'PT',sec:6,m:'Barra Copperweld 5/8" × 1,5 m con cámara de registro'},
 gen:{n:'Grupo electrógeno',s:'Generador',g:'e',ab:'GE',sec:6,src:1,m:'Conexión de grupo electrógeno'},
 enc1:{n:'Enchufe simple 10 A',s:'Enchufe 1',g:'e',ab:'E1',w:200,sec:2.5,m:'Enchufe simple 10 A con caja'},
 enc:{n:'Enchufe doble 10 A',s:'Enchufe',g:'e',w:300,sec:2.5,m:'Enchufe doble 10 A con caja'},
 enc3:{n:'Enchufe triple 10 A',s:'Enchufe 3',g:'e',ab:'E3',w:450,sec:2.5,m:'Enchufe triple 10 A con caja'},
 encu:{n:'Enchufe con cargador USB',s:'Enchufe USB',g:'e',ab:'USB',w:200,sec:2.5,m:'Enchufe con cargador USB-A/C'},
 enc16:{n:'Enchufe 16 A para electrodomésticos',s:'Enchufe 16 A',g:'e',ab:'16A',w:2000,sec:2.5,m:'Enchufe 16 A con caja'},
 encx:{n:'Enchufe exterior IP44/IP66',s:'Enchufe ext.',g:'e',ab:'IP',w:500,sec:2.5,m:'Enchufe exterior IP66 con tapa'},
 enc32:{n:'Enchufe industrial 32 A monofásico',s:'Enchufe 32 A',g:'e',ab:'32A',w:3500,sec:6,m:'Enchufe industrial CEE 32 A 2P+T'},
 enc3f:{n:'Enchufe industrial trifásico 16 A',s:'Enchufe 3F',g:'e',ab:'3F',w:6000,sec:2.5,sy:'tri',m:'Enchufe industrial CEE 16 A 3P+N+T'},
 luz:{n:'Punto de luz',s:'Luz',g:'e',w:60,sec:1.5,m:'Punto de luz con caja y portalámpara'},
 luzd:{n:'Foco empotrado LED',s:'Foco LED',g:'e',ab:'LED',w:12,sec:1.5,m:'Foco LED empotrado 12 W'},
 luzp:{n:'Panel LED 60 × 60',s:'Panel LED',g:'e',ab:'PL',w:40,sec:1.5,m:'Panel LED 60×60 40 W'},
 luzt:{n:'Equipo de tubo LED',s:'Tubo LED',g:'e',ab:'TL',w:36,sec:1.5,m:'Equipo hermético con tubo LED'},
 apl:{n:'Aplique de muro',s:'Aplique',g:'e',ab:'AM',w:20,sec:1.5,m:'Aplique de muro'},
 luzx:{n:'Proyector exterior',s:'Proyector',g:'e',ab:'PX',w:50,sec:1.5,m:'Proyector LED exterior IP65'},
 cint:{n:'Cinta LED con fuente',s:'Cinta LED',g:'e',ab:'CL',w:30,sec:1.5,m:'Cinta LED con fuente 12 V'},
 emer:{n:'Luz de emergencia',s:'Emergencia',g:'e',ab:'EM',w:5,sec:1.5,m:'Luz de emergencia LED autónoma'},
 int:{n:'Interruptor 9/12 (un efecto)',s:'Interruptor',g:'e',sec:1.5,m:'Interruptor 9/12 con caja'},
 int2:{n:'Interruptor 9/15 (dos efectos)',s:'Interr. doble',g:'e',ab:'9/15',sec:1.5,m:'Interruptor 9/15 con caja'},
 int3:{n:'Interruptor 9/24 (combinación)',s:'Combinación',g:'e',ab:'9/24',sec:1.5,m:'Interruptor 9/24 de combinación con caja'},
 dim:{n:'Atenuador (dimmer)',s:'Dimmer',g:'e',ab:'DIM',sec:1.5,m:'Atenuador LED con caja'},
 sen:{n:'Sensor de movimiento',s:'Sensor',g:'e',ab:'SM',w:1,sec:1.5,m:'Sensor de movimiento 360°'},
 tim:{n:'Timbre y pulsador',s:'Timbre',g:'e',ab:'TB',w:5,sec:1.5,m:'Timbre con pulsador'},
 ter:{n:'Termo eléctrico',s:'Termo',g:'e',ab:'TR',w:2000,sec:2.5,m:'Conexión de termo eléctrico'},
 coc:{n:'Cocina o encimera eléctrica',s:'Cocina',g:'e',ab:'CC',w:6000,sec:6,m:'Conexión de cocina eléctrica'},
 hor:{n:'Horno eléctrico',s:'Horno',g:'e',ab:'HO',w:2500,sec:2.5,m:'Conexión de horno eléctrico'},
 lav:{n:'Lavadora o secadora',s:'Lavadora',g:'e',ab:'LV',w:2200,sec:2.5,m:'Enchufe 16 A para lavadora'},
 ac:{n:'Aire acondicionado',s:'Aire',g:'e',ab:'AC',w:1500,sec:2.5,m:'Conexión de aire acondicionado'},
 est:{n:'Calefactor o estufa eléctrica',s:'Estufa',g:'e',ab:'ES',w:2000,sec:2.5,m:'Conexión de calefactor'},
 ext:{n:'Extractor de aire',s:'Extractor',g:'e',ab:'EX',w:60,sec:1.5,m:'Conexión de extractor'},
 bom:{n:'Bomba de agua',s:'Bomba',g:'e',ab:'BB',w:750,sec:2.5,m:'Conexión de bomba con protección'},
 ev:{n:'Cargador de vehículo eléctrico',s:'Cargador EV',g:'e',ab:'EV',w:7400,sec:10,m:'Cargador de vehículo eléctrico 7,4 kW'},
 mot:{n:'Motor trifásico',s:'Motor',g:'e',ab:'M',w:4000,sec:2.5,sy:'tri3',m:'Conexión de motor trifásico'},
 pv:{n:'Paneles solares (string)',s:'Paneles FV',g:'e',z:'r',ab:'FV',w:3000,sec:6,sy:'dc',dcv:600,m:'Estructura y conexión de paneles fotovoltaicos'},
 cdc:{n:'Caja de strings DC',s:'Caja DC',g:'e',z:'r',ab:'CB',sec:6,sy:'dc',dcv:600,m:'Caja de combinación DC con fusibles gPV'},
 mppt:{n:'Regulador de carga MPPT',s:'MPPT',g:'e',z:'r',ab:'MP',sec:10,sy:'dc',dcv:48,m:'Regulador de carga MPPT'},
 bat:{n:'Banco de baterías',s:'Baterías',g:'e',z:'r',ab:'BAT',w:3000,sec:25,sy:'dc',dcv:48,m:'Banco de baterías de litio 48 V'},
 inv:{n:'Inversor',s:'Inversor',g:'e',z:'r',ab:'INV',sec:6,m:'Inversor solar'},
 eol:{n:'Aerogenerador',s:'Eólico',g:'e',z:'r',ab:'EO',w:1000,sec:6,sy:'tri3',m:'Aerogenerador con controlador'},
 medb:{n:'Medidor bidireccional (net billing)',s:'Medidor NB',g:'e',z:'r',ab:'NB',sec:6,m:'Medidor bidireccional'},
 rack:{n:'Rack de red',s:'Rack',g:'d',dist:1,w:300},
 swd:{n:'Switch de piso o gabinete',s:'Switch',g:'d',ab:'SW',dist:1,w:80,m:'Gabinete mural con switch'},
 fib:{n:'Acometida de fibra',s:'Fibra',g:'d'},
 ant:{n:'Antena de TV o satelital',s:'Antena',g:'d',ab:'ANT',m:'Antena con mástil'},
 rj:{n:'Punto de red RJ45',s:'Red RJ45',g:'d',pt:1},
 rj2:{n:'Punto de red doble',s:'Red doble',g:'d',ab:'RJ2',pt:2},
 tv:{n:'Toma de TV coaxial',s:'TV',g:'d',ab:'TV',m:'Toma de TV con caja'},
 pc:{n:'Computador o estación',s:'PC',g:'d',ab:'PC',pt:1},
 imp:{n:'Impresora de red',s:'Impresora',g:'d',ab:'IMP',pt:1},
 tel:{n:'Teléfono IP',s:'Teléfono',g:'d',ab:'TEL',poe:6,lv:1,pt:1,dev:'Teléfono IP PoE'},
 ap:{n:'Access point WiFi interior (PoE)',s:'WiFi',g:'d',poe:13,lv:1,dev:'Access point WiFi 6 PoE'},
 apx:{n:'Access point WiFi exterior (PoE+)',s:'WiFi ext.',g:'d',ab:'APX',poe:25,lv:2,dev:'Access point WiFi exterior PoE+'},
 cam:{n:'Cámara IP domo (PoE)',s:'Cámara',g:'d',poe:7,lv:1,dev:'Cámara IP domo PoE'},
 camb:{n:'Cámara IP bala exterior (PoE)',s:'Cámara bala',g:'d',ab:'BAL',poe:8,lv:1,dev:'Cámara IP bala exterior PoE'},
 ptz:{n:'Cámara PTZ (PoE++)',s:'Cámara PTZ',g:'d',ab:'PTZ',poe:60,lv:3,dev:'Cámara PTZ PoE++'},
 cit:{n:'Videoportero IP',s:'Videoportero',g:'d',ab:'VP',poe:10,lv:1,dev:'Videoportero IP PoE'},
 acc:{n:'Control de acceso',s:'Acceso',g:'d',ab:'ACC',poe:8,lv:1,dev:'Lector de control de acceso PoE'},
 alm:{n:'Central de alarma IP',s:'Alarma',g:'d',ab:'ALM',pt:1,dev:'Central de alarma con módulo IP'}
};
// Grupos de la barra de herramientas del plano.
const TG=[
 {k:'ali',n:'Empalme y tableros',t:['med','med3','tab','tsec','caja','pat','gen']},
 {k:'enc',n:'Enchufes',t:['enc','enc1','enc3','encu','enc16','encx','enc32','enc3f']},
 {k:'luz',n:'Iluminación',t:['luz','luzd','luzp','luzt','apl','luzx','cint','emer']},
 {k:'int',n:'Interruptores',t:['int','int2','int3','dim','sen','tim']},
 {k:'eq',n:'Equipos',t:['ter','coc','hor','lav','ac','est','ext','bom','ev','mot']},
 {k:'ren',n:'Renovables',t:['pv','cdc','mppt','bat','inv','eol','medb']},
 {k:'rack',n:'Rack y fibra',t:['rack','swd','fib','ant']},
 {k:'red',n:'Red y TV',t:['rj','rj2','tv','pc','imp','tel']},
 {k:'wifi',n:'WiFi',t:['ap','apx']},
 {k:'seg',n:'Seguridad',t:['cam','camb','ptz','cit','acc','alm']}
];

/* ---------- protecciones y equipos de tablero ----------
 Cada módulo se guarda como {t: familia, p: polos, a: amperes, ...}. */
const FAM={
 mcb:{n:'Interruptor automático',v:'mcb',p:['1P','1P+N','2P','3P','4P'],a:[0.5,1,2,3,4,6,10,13,16,20,25,32,40,50,63,80,100,125],c:['B','C','D'],ka:[3,4.5,6,10,15,25],def:{p:'1P',a:16,c:'C',ka:6}},
 rcd:{n:'Interruptor diferencial',v:'rcd',p:['2P','4P'],a:[25,40,63,80,100],ma:[10,30,100,300,500],cl:['AC','A','A-SI','F','B'],def:{p:'2P',a:25,ma:30,cl:'AC'}},
 rcbo:{n:'Automático con diferencial (RCBO)',v:'rcd',p:['1P+N','2P','4P'],a:[6,10,16,20,25,32,40],c:['B','C'],ma:[10,30,300],cl:['AC','A'],def:{p:'1P+N',a:16,c:'C',ma:30,cl:'A'}},
 spd:{n:'Supresor de transientes',v:'spd',p:['1P+N','2P','3P+N','4P','DC'],tp:['1','1+2','2','3'],ka:[10,20,40,60,100],def:{p:'2P',tp:'2',ka:20}},
 pvp:{n:'Protector de sobre y baja tensión',v:'pvp',p:['1P+N','3P+N'],a:[32,40,63],def:{p:'1P+N',a:40}},
 pil:{n:'Luz piloto',v:'pil',p:['1P','3P'],def:{p:'1P'}},
 sec:{n:'Interruptor de corte (seccionador)',v:'iso',p:['1P','2P','3P','4P'],a:[20,32,40,63,80,100,125],def:{p:'2P',a:63}},
 con:{n:'Contactor modular',v:'con',p:['2P','4P'],a:[16,25,40,63],def:{p:'2P',a:25}},
 tele:{n:'Telerruptor',v:'con',p:['1P','2P'],a:[16],def:{p:'1P',a:16}},
 rel:{n:'Reloj programador horario',v:'rel',p:['1P'],tp:['Análogo','Digital'],def:{p:'1P',tp:'Digital'}},
 kwh:{n:'Medidor de energía modular',v:'med',p:['1P+N','3P+N'],a:[45,63,80,100],def:{p:'1P+N',a:63}},
 gm:{n:'Guardamotor',v:'gm',p:['3P'],a:[1,1.6,2.5,4,6.3,10,16,25,32],def:{p:'3P',a:10}},
 fus:{n:'Portafusible 10 × 38',v:'fus',p:['1P','1P+N','2P','3P','3P+N'],a:[2,4,6,10,16,20,25,32],tp:['gG','aM','gPV'],def:{p:'1P',a:16,tp:'gG'}},
 dcb:{n:'Interruptor automático DC',v:'mcb',p:['1P','2P','4P'],a:[6,10,16,20,25,32,40,63],vdc:[250,500,1000],def:{p:'2P',a:16,vdc:1000}},
 dcs:{n:'Seccionador DC fotovoltaico',v:'iso',p:['2P','4P'],a:[16,25,32,40],vdc:[600,1000,1200,1500],def:{p:'2P',a:32,vdc:1000}},
 ats:{n:'Conmutador red / generador',v:'iso',p:['2P','4P'],a:[40,63,100],tp:['Manual','Automático'],def:{p:'2P',a:63,tp:'Manual'}},
 tom:{n:'Enchufe para riel DIN',v:'tom',p:['1P+N'],a:[16],def:{p:'1P+N',a:16}},
 bor:{n:'Bornera repartidora',v:'bor',p:['1P+N','3P+N'],a:[63,100,125],def:{p:'1P+N',a:63}},
 fte:{n:'Fuente o transformador DIN',v:'med',p:['1P'],tp:['12 V AC timbre','12 V DC','24 V DC'],def:{p:'1P',tp:'24 V DC'}}
};
const FPARAM={p:'Polos',a:'Corriente nominal',c:'Curva',ka:'Poder de corte',ma:'Sensibilidad',cl:'Clase',tp:'Tipo',vdc:'Tensión DC'};
const FUNIT={a:' A',ka:' kA',ma:' mA',vdc:' V DC'};
// Módulos del formato anterior → formato nuevo.
const OLDMOD={main:{t:'mcb',p:'2P',a:25,c:'C',ka:6,g:1},m10:{t:'mcb',p:'1P',a:10,c:'C',ka:6},m16:{t:'mcb',p:'1P',a:16,c:'C',ka:6},m20:{t:'mcb',p:'1P',a:20,c:'C',ka:6},mn16:{t:'mcb',p:'1P+N',a:16,c:'C',ka:6},rcd25:{t:'rcd',p:'2P',a:25,ma:30,cl:'AC'},rcd40:{t:'rcd',p:'2P',a:40,ma:30,cl:'AC'},pvp:{t:'pvp',p:'1P+N',a:40},spd:{t:'spd',p:'2P',tp:'2',ka:20},pil:{t:'pil',p:'1P'}};
const PERS=[4,6,8,12,18,24,36],RAILS=[1,2,3,4,5,6];

/* ---------- equipos de rack ---------- */
const RKC=['Cableado','Switches','Routers y seguridad','Fibra óptica','Energía','Video','Servidores','Accesorios'];
const RKI={
 pp24:{n:'Patch panel 24 puertos Cat6',c:'Cableado',h:1,ports:24,v:'pp',lb:'Cat6'},
 pp12:{n:'Patch panel 12 puertos Cat6',c:'Cableado',h:1,ports:12,v:'pp',lb:'Cat6'},
 pp48:{n:'Patch panel 48 puertos Cat6',c:'Cableado',h:2,ports:48,v:'pp',lb:'Cat6'},
 pp24e:{n:'Patch panel 24 puertos Cat5e',c:'Cableado',h:1,ports:24,v:'pp',lb:'Cat5e'},
 pp24a:{n:'Patch panel 24 puertos Cat6A blindado',c:'Cableado',h:1,ports:24,v:'pp',lb:'Cat6A'},
 ppk24:{n:'Patch panel modular 24 keystone',c:'Cableado',h:1,ports:24,v:'pp',lb:'KEY'},
 sw8:{n:'Switch 8 puertos Gigabit',c:'Switches',h:1,sw:8,v:'sw',lb:'GbE'},
 sw8p:{n:'Switch 8 puertos PoE',c:'Switches',h:1,sw:8,poe:1,pb:120,lv:2,v:'sw',lb:'PoE'},
 sw16:{n:'Switch 16 puertos Gigabit',c:'Switches',h:1,sw:16,v:'sw',lb:'GbE'},
 sw16p:{n:'Switch 16 puertos PoE+',c:'Switches',h:1,sw:16,poe:1,pb:250,lv:2,v:'sw',lb:'PoE+'},
 sw24:{n:'Switch 24 puertos Gigabit',c:'Switches',h:1,sw:24,v:'sw',lb:'GbE'},
 sw24p:{n:'Switch 24 puertos PoE+ gestionable',c:'Switches',h:1,sw:24,poe:1,pb:370,lv:2,v:'sw',lb:'PoE+'},
 sw24bt:{n:'Switch 24 puertos PoE++ (802.3bt)',c:'Switches',h:1,sw:24,poe:1,pb:720,lv:3,v:'sw',lb:'PoE++'},
 sw48:{n:'Switch 48 puertos Gigabit',c:'Switches',h:1,sw:48,v:'sw',lb:'GbE'},
 sw48p:{n:'Switch 48 puertos PoE+ gestionable',c:'Switches',h:1,sw:48,poe:1,pb:740,lv:2,v:'sw',lb:'PoE+'},
 swl3:{n:'Switch capa 3 con 4 SFP+',c:'Switches',h:1,sw:24,v:'sw',lb:'L3'},
 swsfp:{n:'Switch 8 puertos SFP+ (10G fibra)',c:'Switches',h:1,v:'odf',lb:'SFP+'},
 rtr:{n:'Router / firewall',c:'Routers y seguridad',h:1,rtr:1,v:'rtr',lb:'Router'},
 fw:{n:'Firewall UTM',c:'Routers y seguridad',h:1,rtr:1,v:'rtr',lb:'UTM'},
 rtrb:{n:'Router balanceador multi-WAN',c:'Routers y seguridad',h:1,rtr:1,v:'rtr',lb:'WAN'},
 wlc:{n:'Controlador WiFi',c:'Routers y seguridad',h:1,v:'gen',lb:'WLC'},
 ont:{n:'ONT de fibra en bandeja',c:'Fibra óptica',h:1,v:'ont',lb:'ONT'},
 odf:{n:'Bandeja de empalme de fibra (ODF) 12',c:'Fibra óptica',h:1,v:'odf',lb:'ODF'},
 odf24:{n:'Bandeja de fibra (ODF) 24 LC',c:'Fibra óptica',h:1,v:'odf',lb:'ODF 24'},
 mc:{n:'Chasis de conversores de medio',c:'Fibra óptica',h:2,v:'gen',lb:'MC'},
 pdu:{n:'Regleta PDU 8 tomas',c:'Energía',h:1,pdu:1,v:'pdu',lb:'PDU'},
 pdu12:{n:'Regleta PDU 12 tomas con supresor',c:'Energía',h:1,pdu:1,v:'pdu',lb:'PDU'},
 ups1k:{n:'UPS 1000 VA para rack',c:'Energía',h:2,v:'ups',lb:'UPS 1000'},
 ups:{n:'UPS 1500 VA para rack',c:'Energía',h:2,v:'ups',lb:'UPS 1500'},
 ups3k:{n:'UPS 3000 VA para rack',c:'Energía',h:3,v:'ups',lb:'UPS 3000'},
 nvr4:{n:'Grabador NVR 4 canales',c:'Video',h:1,v:'nvr',lb:'NVR 4'},
 nvr:{n:'Grabador NVR 8 canales',c:'Video',h:1,v:'nvr',lb:'NVR 8'},
 nvr16:{n:'Grabador NVR 16 canales',c:'Video',h:1,v:'nvr',lb:'NVR 16'},
 nvr32:{n:'Grabador NVR 32 canales',c:'Video',h:2,v:'nvr',lb:'NVR 32'},
 dvr8:{n:'Grabador DVR análogo 8 canales',c:'Video',h:1,v:'nvr',lb:'DVR 8'},
 srv1:{n:'Servidor 1U',c:'Servidores',h:1,v:'gen',lb:'SRV'},
 srv2:{n:'Servidor 2U',c:'Servidores',h:2,v:'gen',lb:'SRV'},
 nas:{n:'NAS 4 bahías',c:'Servidores',h:2,v:'gen',lb:'NAS'},
 kvm:{n:'Consola KVM 8 puertos',c:'Servidores',h:1,v:'gen',lb:'KVM'},
 pbx:{n:'Central telefónica IP',c:'Servidores',h:1,v:'gen',lb:'PBX'},
 org:{n:'Organizador horizontal',c:'Accesorios',h:1,v:'org'},
 org2:{n:'Organizador horizontal 2U',c:'Accesorios',h:2,v:'org'},
 brush:{n:'Panel de cepillo pasacables',c:'Accesorios',h:1,v:'blank',lb:'≡'},
 shelf:{n:'Bandeja fija',c:'Accesorios',h:1,v:'shelf'},
 shelfs:{n:'Bandeja deslizante',c:'Accesorios',h:1,v:'shelf'},
 fan:{n:'Bandeja de ventilación 4 ventiladores',c:'Accesorios',h:1,v:'fan'},
 blank1:{n:'Panel ciego 1U',c:'Accesorios',h:1,v:'blank'},
 blank2:{n:'Panel ciego 2U',c:'Accesorios',h:2,v:'blank'}
};
const RSIZES=[4,6,9,12,15,18,22,24,27,32,36,42,45,47];

/* ---------- diagnóstico de instalaciones existentes ----------
 o: dónde aplica (n punto eléctrico, d punto de datos, r cable, p tablero).
 s: gravedad (3 crítico, 2 alto, 1 medio). f: qué hacer. x: repuesto que se sugiere. */
const DSY={
 calor:{o:'n',n:'Se calienta al usarlo',s:3,f:'Desconectar y reemplazar el artefacto; apretar bornes y revisar que el cable soporte la carga.',x:'Artefacto de reemplazo'},
 quem:{o:'npr',n:'Marcas de quemado u olor a quemado',s:3,f:'Cortar el circuito y reemplazar la pieza dañada y el tramo de cable afectado.',x:'Reemplazo de pieza quemada'},
 chispa:{o:'np',n:'Chispea al enchufar o al accionar',s:3,f:'Reemplazar el artefacto: contactos gastados o bornes sueltos.',x:'Artefacto de reemplazo'},
 descarga:{o:'npr',n:'Da la corriente al tocarlo',s:3,f:'Cortar el circuito de inmediato: hay una fuga a masa. Revisar aislación y tierra.',x:'Revisión de fuga a tierra'},
 roto:{o:'np',n:'Tapa o carcasa rota, partes vivas a la vista',s:3,f:'Reemplazar la tapa o el artefacto completo.',x:'Tapa o artefacto de reemplazo'},
 suelto:{o:'n',n:'Suelto o mal fijado a la caja',s:2,f:'Fijar a la caja y revisar las conexiones.',x:'Caja de empotrar'},
 sint:{o:'n',n:'Sin tierra (2 patas o tierra sin conectar)',s:2,f:'Instalar conductor de tierra y enchufe con tierra.',x:'Enchufe con tierra y conductor verde/amarillo'},
 humedo:{o:'n',n:'En zona húmeda sin protección IP',s:2,f:'Cambiar por artefacto IP44 o superior y proteger con diferencial.',x:'Artefacto IP44/IP66'},
 parpadea:{o:'n',n:'Las luces parpadean',s:1,f:'Revisar conexiones y neutro del circuito; puede ser un borne suelto.',x:''},
 zumba:{o:'np',n:'Zumba o hace ruido',s:2,f:'Revisar apriete de bornes y estado del artefacto o del automático.',x:''},
 aisl:{o:'r',n:'Aislación dañada, reseca o agrietada',s:3,f:'Reemplazar el tramo completo de cable.',x:'Tramo de cable nuevo'},
 tela:{o:'r',n:'Cable antiguo con aislación de tela o goma',s:3,f:'Recablear el circuito con conductor actual.',x:'Recableado del circuito'},
 alum:{o:'r',n:'Conductores de aluminio o uniones cobre-aluminio',s:2,f:'Reemplazar por cobre o usar conectores bimetálicos certificados.',x:'Conectores bimetálicos'},
 cinta:{o:'r',n:'Uniones con cinta, sin caja de derivación',s:2,f:'Hacer las uniones con conectores dentro de una caja de derivación.',x:'Caja de derivación con conectores'},
 vista:{o:'r',n:'Cable a la vista sin canalización',s:2,f:'Canalizar en tubo o canaleta.',x:'Tubo o canaleta'},
 calcab:{o:'r',n:'Cable o ducto caliente',s:3,f:'Sobrecarga: bajar la carga o aumentar la sección del conductor.',x:'Cable de mayor sección'},
 alarg:{o:'rn',n:'Alargadores o zapatillas usados como instalación fija',s:1,f:'Agregar enchufes fijos donde se necesitan.',x:'Enchufe adicional'},
 fusible:{o:'p',n:'Usa fusibles tapón o de porcelana',s:2,f:'Cambiar por interruptores automáticos y diferencial.',x:'Interruptores automáticos'},
 salta:{o:'p',n:'Salta el automático o el diferencial seguido',s:2,f:'Buscar la fuga o la sobrecarga antes de reponer; no subir el amperaje.',x:''},
 calpan:{o:'p',n:'Automáticos calientes o con olor',s:3,f:'Reemplazar los automáticos dañados y reapretar bornes.',x:'Interruptor automático'},
 sintapa:{o:'p',n:'Tablero sin tapa, partes vivas accesibles',s:3,f:'Instalar tapa cubre-equipos y puerta.',x:'Tapa cubre-equipos'},
 sinpt:{o:'p',n:'Sin barra de tierra o sin puesta a tierra',s:3,f:'Instalar puesta a tierra y barra de tierra en el tablero.',x:'Puesta a tierra completa'},
 dobleborne:{o:'p',n:'Más de un cable por borne',s:2,f:'Usar peines o borneras repartidoras.',x:'Peine de conexión'},
 madera:{o:'p',n:'Tablero de madera o material combustible',s:3,f:'Reemplazar por tablero metálico o de material autoextinguible.',x:'Tablero nuevo'},
 rotulo:{o:'p',n:'Circuitos sin rotular',s:1,f:'Rotular cada automático con el circuito que protege.',x:'Rotulado de tablero'},
 mc4:{o:'r',n:'Conectores MC4 dañados o de marcas distintas',s:2,f:'Reemplazar por pares de conectores MC4 de la misma marca.',x:'Par de conectores MC4'},
 batinf:{o:'n',n:'Baterías hinchadas, con fugas o sin ventilación',s:3,f:'Aislar el banco y reemplazar las baterías dañadas; asegurar ventilación.',x:'Batería de reemplazo'},
 invalarma:{o:'n',n:'Inversor con alarma o sobretemperatura',s:2,f:'Revisar ventilación, aislación DC y registro de fallas del inversor.',x:''},
 nodc:{o:'p',n:'Sin seccionador ni protección en el lado DC',s:2,f:'Instalar seccionador DC y fusibles gPV por string.',x:'Seccionador DC fotovoltaico'},
 conector:{o:'d',n:'Conector o jack dañado',s:1,f:'Reponchar o reemplazar el jack y el patch cord.',x:'Jack keystone'},
 senal:{o:'d',n:'Sin señal o enlace intermitente',s:1,f:'Certificar el enlace con tester y reemplazar el tramo si falla.',x:'Certificación del enlace'}
};
// Mediciones que se pueden registrar y cómo se evalúan.
const DM={
 riso:{n:'Resistencia de aislación',u:'MΩ',o:'rp'},
 rpt:{n:'Resistencia de puesta a tierra',u:'Ω',o:'pn'},
 trcd:{n:'Tiempo de disparo del diferencial',u:'ms',o:'p'},
 vm:{n:'Tensión medida',u:'V',o:'n'},
 im:{n:'Corriente medida',u:'A',o:'r'},
 tc:{n:'Temperatura medida',u:'°C',o:'nrp'}
};
const DST={'':'Sin revisar',ok:'Bueno',reg:'Regular',mal:'Malo'};

/* ---------- empalmes, demanda y puesta a tierra (pliegos RIC de la SEC) ---------- */
// Empalmes normalizados, anexo 1.3 del RIC 01: [automático A, potencia a contratar kW, potencia máxima kVA].
const EMPM=[[6,1,1.3],[10,2,2.2],[16,3,3.5],[20,4,4.4],[25,5,5.5],[30,6,6.6],[32,6.5,7],[35,7,7.7],[40,8,8.8],[50,10,11],[63,13,13.8]];
const EMPT=[[6,3.6,3.95],[10,6,6.58],[16,9.7,10.53],[20,12,13.16],[25,15,16.45],[30,18,19.75],[32,19,21.06],[35,21,23.04],[40,24,26.33],[50,30,32.91],[63,38,41.47],[80,48,52.65],[90,55,59.24],[100,61,65.82],[125,76,82.27],[150,91,98.7],[160,97,105.31],[200,122,131.64],[225,137,148.1],[250,153,164.54],[320,195,210.62],[350,214,230.4],[400,244,263.27],[450,275,296.2],[500,306,329.09],[630,385,414.65],[800,489,526.54],[1000,612,658.18]];
// Código del empalme hasta a amperes: r aéreo, s subterráneo.
const ETM=[{a:25,r:'A-6',s:'S-6'},{a:40,r:'A-9',s:'S-9'},{a:63,r:'A-16',s:'S-16'}];
const ETT=[{a:40,r:'A-16, AR-18, A-27 o AR-27',s:'S-18, SR-18, S-27 o SR-27'},{a:63,r:'AR-48',s:'SR-48'},{a:100,r:'AR-75',s:'SR-75'},{a:125,r:'AR-100',s:'SR-100'},{a:450,r:'AR-150 a AR-350',s:'SR-150 a SR-350'},{a:1000,r:'AR-750',s:'SR-750'}];
// Factores de demanda de alumbrado, tabla 3.1 del RIC 03: [hasta kW, factor].
const FDEM={casa:{n:'Casa habitación',f:[[3,1],[120,.35],[1e9,.25]]},com:{n:'Local comercial u oficina',f:[[50,1],[1e9,.8]]},bod:{n:'Bodega',f:[[12.5,1],[1e9,.5]]},hot:{n:'Hotel o motel',f:[[20,.5],[100,.4],[1e9,.3]]},hos:{n:'Hospital',f:[[50,.4],[1e9,.2]]},sc:{n:'Servicios comunes',f:[[1e9,1]]},otro:{n:'Otro tipo',f:[[1e9,1]]}};
const ENCG=['enc1','enc','enc3','encu','encx']; // enchufes de uso general: se suman al alumbrado
// Resistividad en Ω·m: valores medios (tabla 6.3 del RIC 06) o el extremo alto del rango (tabla 6.2), para no subestimar.
const SUELO={fer:{n:'Cultivable, fértil y húmedo',r:50},limo:{n:'Limo',r:100},hum:{n:'Humus',r:150},arcc:{n:'Arcilla compacta',r:200},piz:{n:'Pizarra o caliza blanda',r:300},aarc:{n:'Arena arcillosa',r:500},ter:{n:'Terraplén poco fértil',r:500},gra:{n:'Granito muy alterado',r:600},are:{n:'Arena silícea o suelo pedregoso',r:3000},med:{n:'Medida en terreno'}};
const SUPD={dst:'casa',fv:'',acm:'A',fd:100,el:'pica',ter:'arcc',rho:200,L:1.5,dia:'58',n:null,ma:4,mb:4,md:1,hl:10,mej:0,esq:'tn',hum:0,e:0,t:0};
// Límites de cada dato numérico del cálculo.
const SUPN={fd:[10,100],rho:[1,20000],n:[1,20],ma:[1,200],mb:[1,200],md:[.5,20],hl:[1,500],mej:[0,80]};
function supClean(o){if(!o||typeof o!='object')return;const r={},pick=(k,L)=>{if(L.includes(o[k]))r[k]=o[k]};
 pick('dst',Object.keys(FDEM));pick('fv',['','mono','tri']);pick('acm',['A','S']);pick('el',['pica','malla','hor']);pick('ter',Object.keys(SUELO));pick('esq',['tn','tt']);pick('dia',['58','34']);
 if([1.5,2.4,3].includes(+o.L))r.L=+o.L;for(const k of['hum','e','t'])if(+o[k])r[k]=1;
 for(const[k,[a,b]]of Object.entries(SUPN))if(o[k]!=null&&o[k]!==''&&Number.isFinite(+o[k])){const v=Math.min(b,Math.max(a,+o[k]));r[k]=k=='n'?Math.round(v):v}
 return Object.keys(r).length?r:undefined}
