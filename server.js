const express = require("express");
const path = require("path");
const fs = require("fs");
const crypto = require("crypto");
const bcrypt = require("bcryptjs");
const jwt = require("jsonwebtoken");
const { v4: uuid } = require("uuid");
const ExcelJS = require("exceljs");
const PDFDocument = require("pdfkit");

const app = express();
app.use(express.json({limit:"2mb"}));
app.use(express.urlencoded({extended:true}));
app.use(express.text({type:["text/plain","text/*"],limit:"200kb"}));

const PORT = Number(process.env.PORT || 3000);
// SECURITY: no hardcoded fallback secret. If JWT_SECRET isn't set, generate a
// random one at boot instead — sessions won't survive a restart, but a weak,
// guessable, hardcoded secret never ships. Set JWT_SECRET in your environment
// to keep sessions alive across restarts.
const JWT_SECRET = process.env.JWT_SECRET || crypto.randomBytes(32).toString("hex");
const USING_DEFAULT_ADMIN_PASSWORD = !process.env.ADMIN_PASSWORD;
if(!process.env.JWT_SECRET){
  console.warn("WARNING: JWT_SECRET is not set — using a random one-time secret. All sessions will be invalidated on restart. Set JWT_SECRET in your environment to avoid this.");
}
if(USING_DEFAULT_ADMIN_PASSWORD){
  console.warn("WARNING: ADMIN_PASSWORD is not set — using the built-in default. Set ADMIN_PASSWORD in your environment before giving this URL to real clients.");
}
const DATA_DIR = path.join(__dirname, "data");
const DB_FILE = path.join(DATA_DIR, "db.json");
const EMAIL_RE = /^[^\s@]+@[^\s@]+\.[^\s@]+$/;
const PHONE_RE = /^[+0-9][0-9\s-]{6,19}$/;

// Be defensive about where the "public" folder actually lands on the host
// (different upload/deploy paths sometimes nest folders unexpectedly).
const PUBLIC_CANDIDATES = [
  path.join(__dirname, "public"),
  path.join(process.cwd(), "public"),
  path.join(__dirname, "..", "public"),
  path.join(__dirname, "Barshe_Cost_Estimator_App", "public")
];
const PUBLIC_DIR = PUBLIC_CANDIDATES.find(p => fs.existsSync(path.join(p, "index.html")));

if (!PUBLIC_DIR) {
  console.error("=".repeat(70));
  console.error("STARTUP ERROR: could not find public/index.html in any of:");
  PUBLIC_CANDIDATES.forEach(p => console.error("  - " + p));
  console.error("Checked __dirname = " + __dirname);
  console.error("Checked cwd       = " + process.cwd());
  console.error("Fix: make sure the 'public' folder (with index.html, app.js,");
  console.error("app.css inside it) sits in the SAME directory as server.js");
  console.error("in your Git repo, not nested inside an extra folder.");
  console.error("=".repeat(70));
}

const QUICK_ACTIVITIES = [
["Substructure","Site clearance & setting out","m²",440,120],
["Substructure","Excavation for foundations","m³",145,650],
["Substructure","Backfilling and compaction","m³",95,420],
["Substructure","Plain concrete blinding","m³",22,6800],
["Substructure","Reinforced concrete foundation","m³",55,9800],
["Substructure","Foundation reinforcement steel","kg",6200,175],
["Substructure","Foundation formwork","m²",280,520],
["Superstructure","Reinforced concrete columns","m³",32,10500],
["Superstructure","Reinforced concrete beams","m³",48,10800],
["Superstructure","Reinforced concrete slabs","m³",96,10200],
["Superstructure","Superstructure reinforcement steel","kg",17500,185],
["Superstructure","Formwork to columns/beams/slabs","m²",1150,540],
["Superstructure","HCB 20cm external walls","m²",520,1250],
["Superstructure","HCB 15cm internal partitions","m²",680,1080],
["Roof","Roof covering / CIS G-28","m²",440,1150],
["Roof","Steel roof truss","kg",8200,220],
["Finishing","Internal plaster","m²",2100,260],
["Finishing","External plaster","m²",1350,290],
["Finishing","Floor ceramic tiles","m²",440,1250],
["Finishing","Ceiling works","m²",440,620],
["Finishing","External paint","m²",1350,180],
["Finishing","Internal paint","m²",2100,165],
["Finishing","Doors and windows","m²",180,6200],
["Finishing","Miscellaneous finishing works","LS",1,180000],
["Electrical","Electrical conduit & wiring","m²",440,850],
["Electrical","Distribution board & accessories","LS",1,95000],
["Electrical","Lighting fixtures","point",55,1450],
["Electrical","Sockets & switches","point",85,980],
["Electrical","Earthing & lightning protection","LS",1,65000],
["Sanitary","Water supply plumbing","m²",440,420],
["Sanitary","Sanitary fixtures","room",3,42000],
["Sanitary","Drainage plumbing","m²",440,390],
["Sanitary","Septic tank & soakpit","LS",1,125000]
];

const FULL_ACTIVITIES = [
["Excavation and Earth Work","Site clearing and removing of the top 20 cm thick soil","m2",1540,19.72],
["Excavation and Earth Work","Bulk excavation in ordinary soil to up to a depth of 1500 mm from reduced level.","m3",390.57,138.42],
["Excavation and Earth Work","Ditto, but in soft rock","m3",0,302.97],
["Excavation and Earth Work","Ditto but in hardrock","m3",0,545.34],
["Excavation and Earth Work","Bulk excavation in ordinary soil 1500mm but not exceeding 3000mm.","m3",0,167.78],
["Excavation and Earth Work","Ditto, but in soft rock","m3",0,340.84],
["Excavation and Earth Work","Ditto but in hardrock","m3",0,637.02],
["Excavation and Earth Work","Pit excavation in ordinary soil to depth of 1500mm from reduced level","m3",0,164.05],
["Excavation and Earth Work","Ditto , but in soft rock","m3",0,363.56],
["Excavation and Earth Work","Ditto , but in hardrock","m3",0,605.93],
["Excavation and Earth Work","Pit excavation in ordinary soil over 1500mm but not exceeding 3000mm.","m3",0,201.34],
["Excavation and Earth Work","Ditto, but in soft rock.","m3",0,454.45],
["Excavation and Earth Work","Ditto ,but in hardrock .","m3",0,717.14],
["Excavation and Earth Work","Trench excavation for masonry foundation wall to an average depth of 1000mm from reduced level in ordinary soil","m3",122.4745,194.92],
["Excavation and Earth Work","Ditto, but in soft rock .","m3",0,363.56],
["Excavation and Earth Work","Ditto, but in hardrock .","m3",0,699.15],
["Excavation and Earth Work","Fill around foundation from granular material imported from outside( from quarry) and compact in layers not exceeding 20cm thick.","m3",200,476.28],
["Excavation and Earth Work","Fill around masonry from granular material imported from outside( from quarry) and compact in layers not exceeding 20cm thick.","m3",200,476.28],
["Excavation and Earth Work","Ditto, but under hard core by sprinkling water insure 95% modified AASHTO dry density.","m3",0,476.28],
["Excavation and Earth Work","Load and cart away excavated material as per engineers direction.","m3",1471.871,35.09],
["Excavation and Earth Work","25cm thick basaltic or equivalent stone hardcore, well rolled, consolidated and blinded with crushed stone.","m3",400,298.43],
["Sub-structural Concrete Works","5cm thick C-5 of lean concrete with 150kg cement/m3 : \"type of cement to be PPC\" to lay Under. - Foundation","m2",67.7282,489.1],
["Sub-structural Concrete Works","5cm thick C-5 of lean concrete with 150kg cement/m3 : \"type of cement to be PPC\" to lay Under. - Stone Masonry Foundation","m2",73.4847,489.1],
["Sub-structural Concrete Works","5cm thick C-5 of lean concrete with 150kg cement/m3 : \"type of cement to be PPC\" to lay Under. - Grade beam","m2",94.9177,489.1],
["Sub-structural Concrete Works","10cm thick mass concrete slab in concrete class c-15 with minimum cement content of 280kg.m3","m2",276,1200],
["Sub-structural Concrete Works","C-25 concrete casts into Formwork and vibrated around Rod Reinforcement with 420 kg cement/m3 : \"type of cement to be PPC\" - To Footing pad or/and mat foundation","m3",27.817,11300],
["Sub-structural Concrete Works","C-25 concrete casts into Formwork and vibrated around Rod Reinforcement with 420 kg cement/m3 : \"type of cement to be PPC\" - To Foundation Columns","m3",10.2583,11300],
["Sub-structural Concrete Works","C-25 concrete casts into Formwork and vibrated around Rod Reinforcement with 420 kg cement/m3 : \"type of cement to be PPC\" - To grade beams, suspended basement beams and slabs","m3",24,11300],
["Sub-structural Concrete Works","C-25 concrete casts into Formwork and vibrated around Rod Reinforcement with 420 kg cement/m3 : \"type of cement to be PPC\" - To shear wall and In lift shaft","m3",0,11300],
["Sub-structural Concrete Works","C-25 concrete casts into Formwork and vibrated around Rod Reinforcement with 420 kg cement/m3 : \"type of cement to be PPC\" - To Shoring pile, bracing beam and shotcrete","m3",0,13452.31],
["Sub-structural Concrete Works","Provide and Fix 2.5cm thick wood/Metal Formwork - To Footing pad or/and mat foundation","m2",103.9964,760],
["Sub-structural Concrete Works","Provide and Fix 2.5cm thick wood/Metal Formwork - To Foundation Columns","m2",135.886,760],
["Sub-structural Concrete Works","Provide and Fix 2.5cm thick wood/Metal Formwork - To grade beams, suspended basement beams and slabs","m2",212,760],
["Sub-structural Concrete Works","Provide and Fix 2.5cm thick wood/Metal Formwork - To shear wall and In lift shaft","m2",0,842.86],
["Sub-structural Concrete Works","Provide and Fix 2.5cm thick wood/Metal Formwork - To Shoring beam","m2",0,842.86],
["Sub-structural Concrete Works","Supply and Fix in position according to ST Drawing price. Include cutting, bending placing and Tying. - 8mm def bars","Kg",2220,175],
["Sub-structural Concrete Works","Supply and Fix in position according to ST Drawing price. Include cutting, bending placing and Tying. - 10mm def bars","Kg",0,175],
["Sub-structural Concrete Works","Supply and Fix in position according to ST Drawing price. Include cutting, bending placing and Tying. - 12mm def bars","Kg",1444.6162,175],
["Sub-structural Concrete Works","Supply and Fix in position according to ST Drawing price. Include cutting, bending placing and Tying. - 14mm def bars","Kg",1783.782,175],
["Sub-structural Concrete Works","Supply and Fix in position according to ST Drawing price. Include cutting, bending placing and Tying. - 16mm def bars","Kg",0,245.19],
["Sub-structural Concrete Works","Supply and Fix in position according to ST Drawing price. Include cutting, bending placing and Tying. - 20mm def bars","Kg",0,245.19],
["Sub-structural Concrete Works","Supply and Fix in position according to ST Drawing price. Include cutting, bending placing and Tying. - 24mm def bars","Kg",0,245.19],
["Sub-structural Concrete Works","Supply and install 0.5cm thick and 10cm high styrofoam or chipwood for the expansion joint in between the grade beam and the ground floor slab.","lm",396.8173,56.38],
["Masonry Works","Basaltic or equivalent stone masonry foundation bedded in cement sand mortar (1:4) - Below N.G.L.","m3",67.361,4644.56],
["Masonry Works","Basaltic or equivalent stone masonry foundation bedded in cement sand mortar (1:4) - To steps and Riser","m3",13.4722,4644.56],
["Masonry Works","Fair faced chiseled or dressed natural stone masonry foundation bedded in cement same mortar (1:4), The price includes pointing work - above N.G.L.","m3",36.7423,4830.66],
["Masonry Works","Fair faced chiseled or dressed natural stone masonry foundation bedded in cement same mortar (1:4), The price includes pointing work - To steps and riser","m3",20.2083,4830.66],
["Super-structural Concrete Works","C-25 concrete casts into Formwork and vibrated around Rod Reinforcement with 420 kg cement/m3 : \"type of cement to be PPC\" - In Elevation Columns","m3",10.8123,9200],
["Super-structural Concrete Works","C-25 concrete casts into Formwork and vibrated around Rod Reinforcement with 420 kg cement/m3 : \"type of cement to be PPC\" - In Beams","m3",34,9200],
["Super-structural Concrete Works","C-25 concrete casts into Formwork and vibrated around Rod Reinforcement with 420 kg cement/m3 : \"type of cement to be PPC\" - In Top Tie Beams","m3",34,9200],
["Super-structural Concrete Works","C-25 concrete casts into Formwork and vibrated around Rod Reinforcement with 420 kg cement/m3 : \"type of cement to be PPC\" - In stair case & Landing","m3",34,9200],
["Super-structural Concrete Works","C-25 concrete casts into Formwork and vibrated around Rod Reinforcement with 420 kg cement/m3 : \"type of cement to be PPC\" - In Floor slab 150-200mm thick","m3",50,9200],
["Super-structural Concrete Works","C-25 concrete casts into Formwork and vibrated around Rod Reinforcement with 420 kg cement/m3 : \"type of cement to be PPC\" - In Roof slab 150mm thick","m3",0,13409.13],
["Super-structural Concrete Works","C-25 concrete casts into Formwork and vibrated around Rod Reinforcement with 420 kg cement/m3 : \"type of cement to be PPC\" - In shear wall and lift shaft","m3",0,13935.54],
["Super-structural Concrete Works","Provide and fix 25mm thick wood/Metal Formwork to - Elevation columns","m2",120,842.86],
["Super-structural Concrete Works","Provide and fix 25mm thick wood/Metal Formwork to - Beams","m2",150,842.86],
["Super-structural Concrete Works","Provide and fix 25mm thick wood/Metal Formwork to - Top Tie beams & lintels","m2",120,842.86],
["Super-structural Concrete Works","Provide and fix 25mm thick wood/Metal Formwork to - In stair case & landing","m2",29.4,842.86],
["Super-structural Concrete Works","Provide and fix 25mm thick wood/Metal Formwork to - In Floor slab 150mm thick","m2",190,842.86],
["Super-structural Concrete Works","Provide and fix 25mm thick wood/Metal Formwork to - In Roof slab 150mm thick","m2",0,842.86],
["Super-structural Concrete Works","Provide and fix 25mm thick wood/Metal Formwork to - In shear wall and lift shaft","m2",0,842.86],
["Super-structural Concrete Works","Steel Reinforcement bars according to structural drawing. Prices shall include cutting, bending, Tying wires and placing in position - 8mm def bars","Kg",2500,175],
["Super-structural Concrete Works","Steel Reinforcement bars according to structural drawing. Prices shall include cutting, bending, Tying wires and placing in position - 10mm def bars","Kg",1200,175],
["Super-structural Concrete Works","Steel Reinforcement bars according to structural drawing. Prices shall include cutting, bending, Tying wires and placing in position - 12mm def bars","Kg",0,248.83],
["Super-structural Concrete Works","Steel Reinforcement bars according to structural drawing. Prices shall include cutting, bending, Tying wires and placing in position - 14mm def bars","Kg",1200,248.83],
["Super-structural Concrete Works","Steel Reinforcement bars according to structural drawing. Prices shall include cutting, bending, Tying wires and placing in position - 16mm def bars","Kg",0,248.83],
["Super-structural Concrete Works","Steel Reinforcement bars according to structural drawing. Prices shall include cutting, bending, Tying wires and placing in position - 20mm def bars","Kg",0,248.83],
["Super-structural Concrete Works","Steel Reinforcement bars according to structural drawing. Prices shall include cutting, bending, Tying wires and placing in position - 24mm def bars","Kg",0,248.83],
["Block Work","20 cm thick Class \"C\" HCB wall bedded in cement mortar (1:3)","m2",313.17,998.5],
["Block Work","Ditto but 15cm thick","m2",230,974.5],
["Roofing","Corrugated galvanized iron sheet Roof covers including Ridge covers fixed to purl in at c/c90cm. (roof cover measured in horizontal projection) - G-28 C.I.S","m2",237.1023,1200],
["Roofing","Roof cover in EGA, Steel sheet including Roof Ridge covers fixed to purlins . Use asphalted washers (Roof cover measured in Horizontal projection) - EGA-600 with 4mm thickness","m2",0,2394.44],
["Roofing","Crafted from aluminum-zinc coated steel (Grade G300 & AZ 150), the Decra steel roof tile complies with the AS 1397:2001 standard, ensuring exceptional corrosion resistance. Its surface is adorned with a lightweight, UV-resistant, and weather-resistant coating, all encapsulated in a sleek design with a thickness below 0.6mm.","m2",0,2394.44],
["Roofing","G-28 galvanized Flat metal sheet flashing fixed as shown on drawing. Development length - 900mm","ml",91.8559,1087.2],
["Roofing","Supply and fix G-28 galvanized flat metal sheet gutter spliced and welded at joints with two coats of rust resisting paint. - 90cm development length","ml",91.8559,894.37],
["Roofing","Average 12cm thick light weight concrete spread and leveled over R.C. roof (cement pumice and sand mix in the proportion of (1:4:3) slopes to wards down pipe to be 2%.","m2",0,1392.68],
["Roofing","Supply and lay cement-sand screed over the cured light-weight concrete area of item 3.6 above with cement sand mix 1:3 and 1:1 with an average thickness of 30mm.","m2",0,544.59],
["Roofing","Apply water proofing bituminious membrane by 5 % slope and approved mix by the engineer as per the manufacturer instruction","m2",0,1452.84],
["Roofing","Costruct concrete gutter as per the drawing. The price includes all re-bars, forwork,C-25 concrete and all other necessary acessories","lm",25,2500],
["Roofing","Supply & fix diam 110mm PVC dawn pipe all according the drawings, price shall include metal strap placed at c/c min 70 cm & two coats of plastic paint.","lm",76.5466,886.73],
["Steel Structure","Supply and fix steel rafter as per detail drawing. Price shall include one coat of primer and two coats of synthetic enamel paint and all the necessary accessories. - RHS size 80x80x3mm","kg",0,268.03],
["Steel Structure","Supply and fix steel rafter as per detail drawing. Price shall include one coat of primer and two coats of synthetic enamel paint and all the necessary accessories. - RHS size 60x60x3mm","kg",0,268.03],
["Steel Structure","RHS purlin - 60 x 40 x 3mm","kg",0,268.03],
["Steel Structure","Fixing accessories - Plates with different thicknesses","No",0,285.21],
["Steel Structure","Fixing accessories - Bolts M16 with nuts, 1=450mm","kg",0,226.59],
["Steel Structure","All metal doors and windows shall be fabricated using locally manufactured LTZ profile with a width of 38mm profile. The fabrication shall include ironmonger accessories and three coats of synthetic enamel paint for enhanced durability. Glazing will be measured separately. Steel doors of SDI type shall be covered on one side with 0.8mm thick corrugated sheet metal. The price shall encompass all necessary ironmongery including cylindrical locks for the doors, along with other high-quality accessories selected and approved by the consultant.","m2",37.8636,2019.13],
["Steel Structure","All metal doors and windows shall be fabricated from locally manufactured 1 mm metal sheet imitation profile, with the necessary iron mongers accessories and three coats of synthetics enamel paint. Glazing is measured separately. SDI Type , steel doors covered on one side with 0.8mm thick corrugated sheet metal. Price shall include all the necessary iron mongory & cylindrical lock in the doors, and all other necessary accessories of high quality to be chosen and approved by the consultant.","m2",0,6524.87],
["Steel Structure","Main gate of size sized at 4m x 3m, with striking blend of functionality and elegance. Intricate metalwork, including decorative scrolls and motifs, adorns the gate, enhancing its timeless appeal.","No",1,123432.72],
["Steel Structure","Steel guard rail consisting of two rows of Ø 50 mm CHS and 1.5mm thickness c\\c 30 cm handrail fixed to wall . Ø 40 mm CHS balustrade vertical member Of 70 cm length extending from the second raw with c\\c 60 cm. Price includes one coat of primer and two coats of oil paint","m2",40.5,2677.92],
["Steel Structure","Steel Staircase rails and balustrade fabricated from CHS balustrade and handrail - Vertical balustrade post shall be Ø 30 mm & 62.5 mm height from step at every tread extending from intermediate horizontal member to steps. - Horizontal raw shall be 50 x30 mm 30 cm from handrail . - Handrail shall be 100 x60 mm. Colour to be chosen and approved by the consultant. price shall includes welding and all necessary accessories.","m2",9.9,2677],
["Steel Structure","The standard spiral emergency exit steel staircases typically consist of four main components: a center tube, railing, platform, and steps. The minimum width should be 660 mm, with each tread having a minimum depth of 190 mm, measured 300 mm from the narrower edge. All treads must be identical, and the rise should not exceed 241 mm.","ml",0,10000],
["Steel Structure","The standard two flight emergency exit steel staircases typically consist of four main components: a center tube, railing, platform, and steps. The minimum width should be 660 mm, with each tread having a minimum depth of 190 mm, measured 300 mm from the narrower edge. All treads must be identical, and the rise should not exceed 241 mm.","ml",0,20000],
["Carpentry and Joinery","Supply and fix flush type of internal wooden doors, 40mm thick with semi solid cord frames and covered with best quality 4mm kerero plywood, with solid frames according to AR drawing openings. Detail drawings of framing will be provided as shop drawings. Provide 60mm wide, 8mm thick kerero wood door list free from defects and shaped. Door frames 40mm thick in solid kerero wood, width of frame shall be as per wall thickness. provide cylindrical lock of Yale,Gege,or other types to be approved by the consultant. Price includes all other necessary iron mongery, rubber door stoppers and three coats of varnish paint. Sample door has to be inspected by the consultant before mass production.","m2",135,6156.52],
["Carpentry and Joinery","Supply and fix flush type of internal wooden doors, 40mm thick with semi solid cord frames and covered with best quality MDF, with solid frames according to AR drawing openings. Detail drawings of framing will be provided as shop drawings. Provide 60mm wide, 8mm thick kerero wood door list free from defects and shaped. Door frames 40mm thick in solid kerero wood, width of frame shall be as per wall thickness. provide cylindrical lock of Yale,Gege,or other types to be approved by the consultant. Price includes all other necessary iron mongery, rubber door stoppers and three coats of varnish paint. Sample door has to be inspected by the consultant before mass production.","m2",0,8452.17],
["Carpentry and Joinery","Supply & fix 3ELLE brand, ALOE Porto SSF or equivalent model 44mm thick interior single leaf flush doors with leaf resins-bonded honey comb core in hard board raised plans on upper and lower part of the door in MDF. The frame shall be solid wood strips trims in plywood with L-shape to allow adjustment of frames to wall thickness by at least 5mm fitted with noise reduction gasket. The door finished with veneer and coated in Italian walnut finish. Assa or equivalent type lock, key and strike plate in brass-coated steel, three brass coated pin hinges with at least 14mm diameter handle in solid brass accessories should be incorporated. The model of the accessories shall all be approved by the engineer.","m2",0,15026.09],
["Carpentry and Joinery","Supply and erect wooden truss and structural timber members shall be well seasoned and free from harmful defects. Each truss shall be fixed with ¯6 mm plain bars to concrete beams and metal straps shall be used for stiffening members and treated with anti termite solution - ¯ 10-12 cm eucalyptus upper and lower cord","ml",2048.9898,193.25],
["Carpentry and Joinery","Supply and erect wooden truss and structural timber members shall be well seasoned and free from harmful defects. Each truss shall be fixed with ¯6 mm plain bars to concrete beams and metal straps shall be used for stiffening members and treated with anti termite solution - ¯ 8-10 cm eucalyptus vert. and diag. member","ml",2048.9898,182.82],
["Carpentry and Joinery","Supply and fix 7x5cm wood purlins fixed to wooden truss by nail. The quality should be approved by the engineer","ml",1073.4847,332.04],
["Carpentry and Joinery","Providing, fabricating and fixing in position kitchen cabinets and cupboards of 60cm deep, as per design, out of 18 mm thick commercial grade plywood. The price includes necessary hinges, handles, locks and all necessary materials.","m2",75,5739.13],
["Carpentry and Joinery","Providing, fabricating and fixing in position kitchen cabinets and cupboards of 60cm deep, as per design, out of 18 mm thick commercial grade laminated MDF. The price includes necessary hinges, handles, locks and all necessary materials.","m2",0,8149.57],
["Carpentry and Joinery","Providing, fabricating and fixing in position kitchen cabinets and cupboards of 60cm deep, as per design, out of 18 mm thick high quality laminated UV. The price includes necessary hinges, handles, locks and all necessary materials.","m2",0,14921.74],
["Aluminium Works","Cut and assemble to size and shape doors and windows made of Aluminum profile in alloy 60 x 60 T5 according to norm UN1 9006/1, suitable for anodizations and painting, sealing system with a rigid central weather stripe on frame. Tubular dimensions of reversible base profiles 20x45 mm for windows 40x50 mm for doors and window doors. Price shall include all the necessary 5 mm thick glazing, Silicon fillant, iron mongory & cylindrical lock in the doors, and all other necessary accessories of high quality to be chosen and approved by the consultant. - Windows","m2",0,10643.48],
["Aluminium Works","Cut and assemble to size and shape doors and windows made of Aluminum profile in alloy 60 x 60 T5 according to norm UN1 9006/1, suitable for anodizations and painting, sealing system with a rigid central weather stripe on frame. Tubular dimensions of reversible base profiles 20x45 mm for windows 40x50 mm for doors and window doors. Price shall include all the necessary 5 mm thick glazing, Silicon fillant, iron mongory & cylindrical lock in the doors, and all other necessary accessories of high quality to be chosen and approved by the consultant. - Doors","m2",0,10643.48],
["Aluminium Works","Cut and assemble to size and shape doors and windows made of Aluminum profile in alloy 60 x 60 T5 according to norm UN1 9006/1, suitable for anodizations and painting, sealing system with a rigid central weather stripe on frame. Tubular dimensions of reversible base profiles 20x45 mm for windows 40x50 mm for doors and window doors. Price shall include all the necessary 5 mm thick glazing, Silicon fillant, iron mongory & cylindrical lock in the doors, and all other necessary accessories of high quality to be chosen and approved by the consultant. - Supply and fix partition walls with the same aluminium profile specified for the door above. The price includes all necessary accessories","m2",0,12772.17],
["Aluminium Works","Cut and assemble to size and shape of Curtain wall made of Aluminum profile in alloy 60 x 60 T5 according to norm UN1 9006/1, suitable for anodizations and painting, sealing system with a rigid central weather stripe on frame. Tubular dimensions of reversible base profiles 40x50 mm for doors a. Price shall include all the necessary 5 mm thick glazing, Silicon fillant and all other necessary accessories of high quality to be chosen and approved by the consultant.","m2",0,13836.52],
["Aluminium Works","Guard rail fabricated from Aluminum anodized balustrade and handrail consisting of - Vertical balustrade post shall be Ø 30 mm & 90 cm height from floor finish level c/c 50 cm extending from intermediate horizontal member to floor finish level . - Horizontal raw shall be 50 x30 mm 30 cm from handrail . - Handrail shall be 100 x60 mm. Co lour to be chosen and approved by the consultant. Price shall include the necessary Aluminum pieces for connecting joints & corner rivet & bolts.","m2",40.5,12772.17],
["Aluminium Works","Staircase rails and balustrade fabricated from Aluminum anodized balustrade and handrail - Vertical balustrade post shall be Ø 30 mm & 62.5 mm height from step at every tread extending from intermediate horizontal member to steps. - Horizontal raw shall be 50 x30 mm 30 cm from handrail . - Handrail shall be 100 x60 mm. Colour to be chosen and approved by the consultant. price shall includes the necessary Aluminum pieces for connecting joints & corner rivet & bolts.","m2",9.9,12772.17],
["Aluminium Works","Supply and fix corner protection on every vertical edge that can be chipped due to exposure to knocks. Corner protection shall be (30x30x2)mm & 2m high. It shall be produced from aluminum profile, and shall be fixed to angles of walls.","No",0,1250],
["Plastering and Finishing","Apply two coats of plastering with cement mortar (1:3) Mortar for grooves recessed by 5 mm between beams and walls, columns and walls. - to internal wall surface","m2",0,522.92],
["Plastering and Finishing","Apply two coats of plastering with cement mortar (1:3) Mortar for grooves recessed by 5 mm between beams and walls, columns and walls. - to external wall surface","m2",514.3928,542.24],
["Plastering and Finishing","Apply two coats of plastering with cement mortar (1:3) Mortar for grooves recessed by 5 mm between beams and walls, columns and walls. - to exposed beams, columns, stairs","m2",0,542.24],
["Plastering and Finishing","Apply two coats of plastering with cement mortar (1:3) Mortar for grooves recessed by 5 mm between beams and walls, columns and walls. - to suspended slab","m2",0,662.91],
["Plastering and Finishing","Supply and apply 12mm to 15mm thick gypsum prime coat plaster (Anbessa Gold or equivalent) to internal masonry walls and concrete surfaces. Work includes surface cleaning, leveling, and steel-troweling to a smooth, flat, paint-ready finish. Rate includes all materials, labor, scaffolding, tools, cleaning, and waist management - to internal wall surface","m2",892.0072,529.2],
["Plastering and Finishing","Supply and apply 12mm to 15mm thick gypsum prime coat plaster (Anbessa Gold or equivalent) to internal masonry walls and concrete surfaces. Work includes surface cleaning, leveling, and steel-troweling to a smooth, flat, paint-ready finish. Rate includes all materials, labor, scaffolding, tools, cleaning, and waist management - to external wall surface","m2",0,529.2],
["Plastering and Finishing","Supply and apply 12mm to 15mm thick gypsum prime coat plaster (Anbessa Gold or equivalent) to internal masonry walls and concrete surfaces. Work includes surface cleaning, leveling, and steel-troweling to a smooth, flat, paint-ready finish. Rate includes all materials, labor, scaffolding, tools, cleaning, and waist management - to exposed beams, columns, stairs","m2",895.6714,532.43],
["Plastering and Finishing","Supply and apply 12mm to 15mm thick gypsum prime coat plaster (Anbessa Gold or equivalent) to internal masonry walls and concrete surfaces. Work includes surface cleaning, leveling, and steel-troweling to a smooth, flat, paint-ready finish. Rate includes all materials, labor, scaffolding, tools, cleaning, and waist management - to suspended slab","m2",765,552.6],
["Plastering and Finishing","Apply Final coat of gypsum finish - to internal wall surface","m2",3892.0072,239.71],
["Plastering and Finishing","Apply Final coat of gypsum finish - to exposed beams, columns","m2",895.6714,239.71],
["Plastering and Finishing","Apply Final coat of gypsum finish - to suspended slab","m2",765,274],
["Plastering and Finishing","Apply pointing to - external exposed stone masonry wall in cement mortar (1:3)","m2",55.1135,143.07],
["Plastering and Finishing","Apply 50mm tick trawled finished cement screed floor finish (1:3). Price shall include smoothing adhesive","m2",0,544.59],
["Plastering and Finishing","Apply cementitious waterproofing material to the upper floor wet areas (toilet rooms) up to a height of 300mm on walls and columns, following the manufacturer's instructions. The cost should cover the cleaning of all dirt, traces of grease, oil, and loose particles. This work will be subcontracted to the supplier of the material, who will provide both the material and construction guarantee to the client.","m²",157.5,750],
["Plastering and Finishing","2mm thick PVC flooring with adhesive glue.","m²",0,1128.33],
["Plastering and Finishing","Parquet flooring","m²",0,4000],
["Plastering and Finishing","Carpet( Mat) placed on a cement screed flooring, color and design of the carpet shall be provided as per the drawing","m²",0,5000],
["Plastering and Finishing","300x300x10mm non slippery ceramic floor tiles bedded on cement mortar(1:3) price shall include 3cm thick cement mortar bed, grouting.","m2",270,3514.62],
["Plastering and Finishing","600 x600 x10 mm ceramic tile, including 48 mm cement screed (1:3) and approved type of adhesive.","m2",1440,4412.02],
["Plastering and Finishing","2 cm thick Marble tiles bedded on cement mortar(1:3) price shall include 3cm thick cement mortar bed, grouting.","m2",0,5351.15],
["Plastering and Finishing","2 cm thick Granite tiles bedded on cement mortar(1:3) price shall include 3cm thick cement mortar bed, grouting.","m2",0,5664.19],
["Plastering and Finishing","Supply and fix 3 cm thick Marble stair thread, riser and landing bedded on cement mortar (1:3 ). Price shall include 2 cm thick cement mortar (1:3) bed , grinding and polishing of the floor. Colour has to be approved by the engineer.","m2",25.08,7937.26],
["Plastering and Finishing","Supply and fix 3 cm thick Granite stair thread, riser and landing bedded on cement mortar (1:3 ). Price shall include 2 cm thick cement mortar (1:3) bed , grinding and polishing of the floor. Colour has to be approved by the engineer.","m2",0,8145.96],
["Plastering and Finishing","Supply and fix 3 cm thick Terrazo stair thread, riser and landing bedded on cement mortar (1:3 ). Price shall include 2 cm thick cement mortar (1:3) bed , grinding and polishing of the floor. Colour has to be approved by the engineer.","m2",0,2473.61],
["Plastering and Finishing","10cm high Marble skirting stuck to wall and including cement mortar","ml",20.8,793.73],
["Plastering and Finishing","10cm high Granite skirting stuck to wall and including cement mortar","ml",0,814.6],
["Plastering and Finishing","10cm high Terrazo skirting stuck to wall and including cement mortar","ml",0,247.36],
["Plastering and Finishing","10cm high and 4mm thick porcyline skirting","ml",1037.8686,351.46],
["Plastering and Finishing","Supply and fix 6mm thick and 30x20cm white glazed ceramic wall tiles with cement mortar backing with 2mm joints to be grouted with white cement.","m2",303.9853,1351.09],
["Plastering and Finishing","Ditto but 3x25cm Marble window sill","ml",126.8606,2381.18],
["Plastering and Finishing","Ditto but 3x25cm Granite window sill","ml",0,2443.79],
["Plastering and Finishing","Ditto but 3x25cm Terrazo window sill","ml",0,742.08],
["Plastering and Finishing","Supply gypsum board ceiling . The price shall include all necessary acessories.","m2",412,2300],
["Plastering and Finishing","Providing and fixing in true horizontal level 600 mm x 600 mm. False ceiling system manufactured by M/s. Armstrong world industries using hot dipped galvanized steel section, exposed surface with pre-coated capping, main tee of size 24 x 32 mm, having 0.27 mm gauge at every 1200 mm. center to center maximum and rotary stitched cross tee 24 27 mm, having 0.27 mm gauge at 1200 mm c/c and wall angle of size 19 x 19 mm, having 0.35 mm gauge fixed to the periphery wall. The above grid is suspended at every 1200 mm c/c in both direction using 2.0 mm thick pre-straightned GI wire laying fine fissured butt edge ceiling tiles manufactured by M/s. Armstrong world industries, of size 600mmx600mmx15mm having NRC 0.55, light reflectance of >84% (WT), thermal conductivity k = 0.052-0.057 W/mok, humidity resistance of 99%, having free performance CLASS 0/CLASS 1(BS 476), surface having three coats of white paint with fine fine fissured, back of the tile duly sanded and finished with a coat of protective paint over the formd grid complete","m2",180,855.65],
["Plastering and Finishing","5x30x30cm Checkered tile(bazola) in cement sand mortar (1:3).Price shall include 10 cm thick red ash.","m2",158.8235,2370.14],
["Plastering and Finishing","concrete curb in C-20 concrete laied over and including 100 mm thick lean concrete bed. size 150X350 mm. Price shall include formwork.","ml",11.0227,1469.32],
["Plastering and Finishing","Construct f40cm half open channel around the building on 10 cm red ash base.","Ml",11.0227,2276.61],
["Plastering and Finishing","Supply and installation of WPS (Wood Plastic Composite) or equivalent aluminum composite wall and ceiling cladding: Provide high-quality WPS panels in Color/Texture be specified by the architect . Ensure proper surface preparation, secure fixing, and alignment. Adhere to manufacturer's guidelines for installation. Collaboration with the client for design preferences may be necessary. Deliver a durable, aesthetically pleasing WPS wall cladding, enhancing the specified space with a modern and visually appealing finish.","m2",0,7500],
["Plastering and Finishing","supply and professional installation of wallpaper for semi-finished walls Provide high-quality wallpaper. Ensure proper surface preparation, adhesive application, and precise installation. Deliver an aesthetically pleasing wallpaper installation within [Specify Timeframe].","m2",0,970],
["Glazing","Supply and fix 5mm thick clear sheet glass to metal beads and puttied with approved quality of putty","m2",142,1095.91],
["Painting","Prepare the surface and apply three coats of plastic emulsion paint to all internal plastered wall surface nifas silk or equivalent paint.","m2",3892.0072,127.68],
["Painting","Ditto item 9.1 but to plastered beams and columns, stair case soffit","m2",895.6714,127.68],
["Painting","Ditto item 9.1 but to plastered ceilings","m2",765,143.35],
["Painting","quartizite painting to all external surfaces","m2",514.3928,803.84],
["Painting","Apply three coats juton or equivalent emulsion paint to internal plastered wall surface.beam & column surfaces.","m2",0,127.68],
["Painting","Ditto item 9.1 but to plastered beams and columns, stair case soffit","m2",0,127.68],
["Painting","Ditto item 9.1 but to plastered ceilings","m2",0,143.35],
["Painting","Prepare the surface and apply Contextra (Texura Sparol) paint to plastered HCB wall surface. The price shall include premium acrylic wall putty, two coats of wall primer, two coats of perfex acrylic emulsion color subject to engineer's approval, and two coats of clear weather guard. The product must be sourced from an ISO 9001, 14001, and 45001 certified company, and confirmation from the engineer is required.","m2",0,803.84],
["Sanitary Installation","Supply, lay and connect threaded PPR pipe- PN20-NWT-8.6mm) for cold & hot water supply system as per the drawing shown, Complete with all the necessary connecting pieces such as bends, Ys, Ts, reducers, nipples, unions, galvanized clips, the interval shall be as per manufacturer's recommendation & supports (if any) etc… Unit price shall include ,disinfection of the pipes with Chlorine and all the necessary assistance to the installation works .The installation shall be tested at a pressure of 10kg/cm². The Pipes and fittings shall conform to BS3505/DIN8062 or equivalent institution. - outer diameter 40mm, Minimum wall thickness 5.5mm","Ml",81,1839.28],
["Sanitary Installation","Supply, lay and connect threaded PPR pipe- PN20-NWT-8.6mm) for cold & hot water supply system as per the drawing shown, Complete with all the necessary connecting pieces such as bends, Ys, Ts, reducers, nipples, unions, galvanized clips, the interval shall be as per manufacturer's recommendation & supports (if any) etc… Unit price shall include ,disinfection of the pipes with Chlorine and all the necessary assistance to the installation works .The installation shall be tested at a pressure of 10kg/cm². The Pipes and fittings shall conform to BS3505/DIN8062 or equivalent institution. - diameter 32mm, Minimum wall thickness 4.4mm","Ml",135,1290.09],
["Sanitary Installation","Supply, lay and connect threaded PPR pipe- PN20-NWT-8.6mm) for cold & hot water supply system as per the drawing shown, Complete with all the necessary connecting pieces such as bends, Ys, Ts, reducers, nipples, unions, galvanized clips, the interval shall be as per manufacturer's recommendation & supports (if any) etc… Unit price shall include ,disinfection of the pipes with Chlorine and all the necessary assistance to the installation works .The installation shall be tested at a pressure of 10kg/cm². The Pipes and fittings shall conform to BS3505/DIN8062 or equivalent institution. - diameter 25mm, Minimum wall thickness 3.5mm","Ml",270,745.28],
["Sanitary Installation","Supply, lay and connect threaded PPR pipe- PN20-NWT-8.6mm) for cold & hot water supply system as per the drawing shown, Complete with all the necessary connecting pieces such as bends, Ys, Ts, reducers, nipples, unions, galvanized clips, the interval shall be as per manufacturer's recommendation & supports (if any) etc… Unit price shall include ,disinfection of the pipes with Chlorine and all the necessary assistance to the installation works .The installation shall be tested at a pressure of 10kg/cm². The Pipes and fittings shall conform to BS3505/DIN8062 or equivalent institution. - diameter 20mm, Minimum wall thickness 2.8mm","Ml",135,653.24],
["Sanitary Installation","Supply and fix bronze gate valves (PN 25), of approved standards compatible with Threadedb PP-R pipe/HDPE on internal & external branch water pipes, pipe inlet to buildings, complete with all the necessary accessories . - f20mm","No",115,1909.21],
["Sanitary Installation","Supply and fix bronze gate valves (PN 25), of approved standards compatible with Threadedb PP-R pipe/HDPE on internal & external branch water pipes, pipe inlet to buildings, complete with all the necessary accessories . - f22.5mm","No",57.5,2112.68],
["Sanitary Installation","Supply and fix bronze gate valves (PN 25), of approved standards compatible with Threadedb PP-R pipe/HDPE on internal & external branch water pipes, pipe inlet to buildings, complete with all the necessary accessories . - f32mm","No",7,2947.47],
["Sanitary Installation","Supply and fix bronze gate valves (PN 25), of approved standards compatible with Threadedb PP-R pipe/HDPE on internal & external branch water pipes, pipe inlet to buildings, complete with all the necessary accessories . - f40mm","No",8,2217.03],
["Sanitary Installation","Supply and fix hand wash basins of Tabor ceramic or equivalent equipped with concealed brackets made of grey malleable cast iron white painted, complete with all the necessary accessories such as chains, traps, and etc....... size 500x400m","No",23,10462.65],
["Sanitary Installation","Supply and fix hand wash basins of AQUA or equivalent white vitreous china equipped with concealed brackets made of grey malleable cast iron white painted, complete with all the necessary accessories such as chains, traps, and etc....... size 500x400m","No",0,15693.98],
["Sanitary Installation","Supply and fix hand wash basins of Gold Dragon or equivalent white vitreous china equipped with concealed brackets made of grey malleable cast iron white painted, complete with all the necessary accessories such as chains, traps, and etc....... size 500x400m","No",0,20925.31],
["Sanitary Installation","Provide and install a single-basin hand wash basins, European standard configuration with a marble countertop, featuring an under-counter basin crafted from white vitreous China of an approved quality, inclusive of all essential accessories. Dimensions: * Basin: L520 x W400 x H233mm * Marble Countertop: L800 x W600 x H290mm * Wall-hung Cabinet: 250 x 170 x 750mm * Mirror: 530 x 128 x 750mm","No",0,62775.92],
["Sanitary Installation","Supply and install hand wash basins crafted from white vitreous China, complete with a brass sequential thermostatic basin mixer. The mixer will be affixed to the wall at a height of 200mm from the wash basin, featuring a tap center arrangement. The basin will lack an outlet aerator for easy maintenance, and it will incorporate BioGuard Anti-Pseudomonas technology at the outlet. Operating with wrist blades, the single long lever allows for elbow (closed fist) operation. Waste water will be drained via a back outlet drain hole, concealed smell trap, and without overflow provision. The basin will be supported by concealed angle iron or similar reinforcement as necessary. Price includes all requisite accessories and assistance with civil works. External dimensions: 600 x 480 x 195mm (depth).","No",0,125551.85],
["Sanitary Installation","Supply and fix Urinials of white vitreous china equipped with concealed brackets made of grey malleable cast iron white painted, complete with all the necessary accessories such as chains, traps, and etc","No",0,16949.24],
["Sanitary Installation","Supply and install low-level water closet suite comprising white glazed Tabor ceramic or equivalent W.C pan with horizontal 102mm outlet, 9 liters capacity white vitreous china flushing cistern with cover siphon fitting with overflow post smooth ball valve in brass body and a solderless copper float of 115mm diameter chrome plated fitment, close coupled fitment, plastic straps, fixing screws, high impact resistant solid plastic seat and cover with chrome plated brass hinges, rod and spacers.","No",23,28368.44],
["Sanitary Installation","Supply and install low-level water closet suite comprising white glazed AQUA or equivalent vitreous china W.C pan with horizontal 102mm outlet, 9 liters capacity white vitreous china flushing cistern with cover siphon fitting with overflow post smooth ball valve in brass body and a solderless copper float of 115mm diameter chrome plated fitment, close coupled fitment, plastic straps, fixing screws, high impact resistant solid plastic seat and cover with chrome plated brass hinges, rod and spacers.","No",0,34042.13],
["Sanitary Installation","Supply and install low-level water closet suite comprising white glazed Gold Dragon or equivalent vitreous china W.C pan with horizontal 102mm outlet, 9 liters capacity white vitreous china flushing cistern with cover siphon fitting with overflow post smooth ball valve in brass body and a solderless copper float of 115mm diameter chrome plated fitment, close coupled fitment, plastic straps, fixing screws, high impact resistant solid plastic seat and cover with chrome plated brass hinges, rod and spacers.","No",0,39715.81],
["Sanitary Installation","Supply and install a European standard vertical outlet, wash-down action, close-coupled WC. The unit, including the cistern and seat, is monolithically casted and made of white vitreous China (BS3402). It shall conform to BS5503-2 or equivalent standards. All drain pipes, fittings, connecting pieces, fixing and supporting elements, and other accessories, including angle valves, required to complete the set, must comply with relevant clauses of BS standards or equivalent institutions.","No",0,51063.19],
["Sanitary Installation","Supply and install close-coupled washdown action water closets made of rimless white vitreous China, featuring a front-open plastic seat and cover. The installation includes a low-flush cistern, with the WC floor-mounted to a height of 46cm. The price encompasses all necessary accessories. Cistern: Constructed of vitreous China, with a capacity of 6 liters and a maximum filling time of 2 minutes. Equipped with a heavy-duty float valve capable of resisting 4-bar water pressure. Includes a chrome-plated steel flush valve and heavy-duty flexible pipes suitable for a working pressure of 4 bars. Seats: Hard cover anti-microbial seats and covers, characterized by a smooth and non-absorbent surface. Seats and covers are securely fixed to the WC pan using brass or stainless steel hinges, with protective washers placed between the hinge fixings and on both sides of the ceramicware.","No",0,70921.1],
["Sanitary Installation","Supply and install a comprehensive set of sanitary wares tailored for physically challenged toilet room fixtures and accessories, including: * 4 pieces of stainless steel grab rails measuring 600 x 35mm each, featuring slip-resistant grips and concealed fixings. * Folding arm support rails measuring 850mm, with dimensions of 760 x 305mm, equipped with flush bends. * An automatic hand dryer for hygienic drying. * A soap dispenser for convenient handwashing. * A toilet tissue paper dispenser for ease of access. * A stainless steel mirror measuring 700 x 1000mm (width x height) to aid in personal grooming. Additionally, all necessary materials to ensure the toilet's functionality will be provided as part of the installation.","No",0,68084.25],
["Sanitary Installation","Supply and fix toilet paper holder with metal roller. Complete with fastening screws.","No",23,4906.23],
["Sanitary Installation","Supply and fix approved quality crystal glass mirrors for hand wash basins with copper back protection, size 500/400mm including chrome plated brass mirror clips with chrome plated screws and etc. Price shall also include approved quality shelves.","No",23,7049.57],
["Sanitary Installation","Supply and fix chromium plated towel hanger, including fastening screws","No",23,3708.54],
["Sanitary Installation","supply and fix vitreous china white soap tray, screwed to wall for hand wash basins and complete with all accessories.","No",23,4906.23],
["Sanitary Installation","Supply, install, test, and commission a Chromium Plated Brass Soap Dispenser. The dispenser will feature a replaceable 1-liter polyethylene container designed for use with liquid soap, and it will come complete with all requisite accessories.","No",0,1650],
["Sanitary Installation","Provide, install, verify, and activate a VORTICE or comparable hand dryer featuring a motor with thermal protection and an indicator for overheating safety, including a thermal fuse. The hand dryer must effectively dry hands within 20 to 30 seconds and have a discharge capacity of 41.7 liters per second. It must adhere to CEI EN 60335-2-23/1997 standards. The price should cover wall mounting, any necessary civil works, and all accompanying accessories to ensure the system's completion, with the color customizable to the architect's preference.","No",0,10000],
["Sanitary Installation","Supply and install soil waste pipe in horizontal branches and vertical stacks, made of rigid PVC pipes of approved standard including the necessary fittings such as bends, Y,T, increasing and reducing pieces with tight joints. All horizontal branch pipes shall be laid with 2% slope and shall be covered with chip wood or equivalent material false beam or ceiling as per the architectural detail drawing and vertical stacks shall be covered with chip wood false columns, Unit price shall include all the necessary assistance civil works. - f50mm","Ml",270,349.56],
["Sanitary Installation","Supply and install soil waste pipe in horizontal branches and vertical stacks, made of rigid PVC pipes of approved standard including the necessary fittings such as bends, Y,T, increasing and reducing pieces with tight joints. All horizontal branch pipes shall be laid with 2% slope and shall be covered with chip wood or equivalent material false beam or ceiling as per the architectural detail drawing and vertical stacks shall be covered with chip wood false columns, Unit price shall include all the necessary assistance civil works. - f80mm","Ml",90,484.18],
["Sanitary Installation","Supply and install soil waste pipe in horizontal branches and vertical stacks, made of rigid PVC pipes of approved standard including the necessary fittings such as bends, Y,T, increasing and reducing pieces with tight joints. All horizontal branch pipes shall be laid with 2% slope and shall be covered with chip wood or equivalent material false beam or ceiling as per the architectural detail drawing and vertical stacks shall be covered with chip wood false columns, Unit price shall include all the necessary assistance civil works. - f110mm","Ml",216,807.89],
["Sanitary Installation","Supply and install soil waste pipe in horizontal branches and vertical stacks, made of rigid PVC pipes of approved standard including the necessary fittings such as bends, Y,T, increasing and reducing pieces with tight joints. All horizontal branch pipes shall be laid with 2% slope and shall be covered with chip wood or equivalent material false beam or ceiling as per the architectural detail drawing and vertical stacks shall be covered with chip wood false columns, Unit price shall include all the necessary assistance civil works. - f150mm","Ml",45,1458.53],
["Sanitary Installation","Supply and install vent pipe & caps made of PVC, connected to the roof terminal of vent pipe - f65mm","No",0,384.52],
["Sanitary Installation","Supply and install vent pipe & caps made of PVC, connected to the roof terminal of vent pipe - f80mm","Ml",90,484.18],
["Sanitary Installation","Supply and install vent pipe & caps made of PVC, connected to the roof terminal of vent pipe - f110mm","No",0,807.89],
["Sanitary Installation","Supply and fix floor drains made of enameled cast iron with small trap, complete with all the accessories f 50 mm.","No",23,1042.98],
["Sanitary Installation","Supply, install, test, and commission heavy-duty cast iron floor drains with sand traps and lifting covers specifically designed for car park applications. The drains should measure 300 by 300mm.","No",0,2085.96],
["Sanitary Installation","Supply and fix shower unit made of enameled cast iron plate ,white painted, Complete with all necessary accessories such as shower head,chrome plated valves, mixing faucet, minimum f 40mm small trap and etc. size 700x700mm.","No",23,14382.91],
["Sanitary Installation","Provide and install a shower booth comprising 10mm thick glass doors and walls, covering an area of 900mm x 1400mm. The installation includes a shower arm and head, chrome valves, drainage system equipped with a 2\" PVC outlet featuring a smell trap, and all additional essential accessories.","No",0,43148.72],
["Sanitary Installation","Supply and fix approved quality 124x190 Jacuzzi made of enameled cast iron complete with water and air jets, suitable for personnel use with all the accessories pump. Controller, water controls, with drainage and over flow drains complete set color as per interior designer preference.","No",0,86297.45],
["Sanitary Installation","Provide and install an approved quality bidet shower, equipped with an adjustable chrome-plated pressure shut-off valve, a wall attachment bracket, and a stainless steel hose, inclusive of all essential accessories. The set shall adhere to the pertinent clauses of BS standards or equivalent institution, with a minimum hose length of 1.2 meters.","No",23,2100],
["Sanitary Installation","Supply and fix stainless steel kitchen sink of double bowl where shown on the plans complete with diameter 15 faucet appropriate for laboratory purposes, smell trap chain and plug Size: - 1600x600mm.","No",10,6649.69],
["Sanitary Installation","Supply and fix electrical water heaters of approved quality with a capacity given below complete with all water proofing mounting and fastening kits, safety and one way valves including gate valves, price shall include all other necessary accessories capacity 80L.","No",18,40290.25],
["Sanitary Installation","Provide a 50mm water meter suitable for horizontal installation, in compliance with municipal requirements. Include gate valves both before and after the water meter to facilitate maintenance and control of water flow.","No",1,5000],
["Sanitary Installation","Supply and mount 5 m3 capacity Roto water tank as shown on sanitary drawing","No",3,45573.29],
["Sanitary Installation","Supply, install, test, and commission air source heat pumps for hot water generation, meeting the following specifications as per the manufacturer's requirements: * Heating Capacity: 378 kW * Hot water generation at 10°C ambient: 18 m3/hr. (at 60°C) * Electricity Consumption: 14.2 kW * Electrical control system * All necessary valves and accessories essential for the proper functioning of the system.","No",0,2600000],
["Sanitary Installation","Supply, mount, test, and commission insulated stainless steel hot water storage tanks with a capacity of 6000 liters and a 10-bar capacity rating. The installation will include piping, valves, temperature gauges, and all essential accessories to ensure proper operation.","No",0,250000],
["Sanitary Installation","Supply and install two recirculating pumps, one duty and one standby, for the hot water recirculating system. These feeder pumps will be equipped with a thermostat, automatic control switch, one-way valve, and all necessary accessories for automatic operation of the system. Feeder Pump Specifications: * Capacity: Discharge = 5 liters/second * Total Head: 10 meters","No",0,52000],
["Sanitary Installation","Supply, install, and commission booster pumps from an internationally accepted brand, complete with all necessary accessories including pressure gauge, non-return valve, bronze gate valves, and IP54 protection in accordance with ICE 60034 standards. The pump will feature a construction of stainless/tempered steel impeller and shaft with Bus-chrome plated steel feet. The price will include the provision of gate valves, non-return valves, and all required assistance works. Each pump will have the following specifications: * Discharge (Q): 35 l/min * Head (H): 35 m *Efficiency (η): ≥65%","No",1,6825],
["Sanitary Installation","Supply, install, and commission booster pumps from an internationally accepted brand, complete with all necessary accessories including pressure gauge, non-return valve, bronze gate valves, and IP54 protection in accordance with ICE 60034 standards. The pump will feature a construction of stainless/tempered steel impeller and shaft with Bus-chrome plated steel feet. The price will include the provision of gate valves, non-return valves, and all required assistance works. Each pump will have the following specifications: * Discharge (Q): 1 m3/h * Head (H): 35 m *Efficiency (η): ≥65%","No",0,13634],
["Sanitary Installation","Supply, install, and commission booster pumps from an internationally accepted brand, complete with all necessary accessories including pressure gauge, non-return valve, bronze gate valves, and IP54 protection in accordance with ICE 60034 standards. The pump will feature a construction of stainless/tempered steel impeller and shaft with Bus-chrome plated steel feet. The price will include the provision of gate valves, non-return valves, and all required assistance works. Each pump will have the following specifications: * Discharge (Q): 20 m3/sec * Head (H): 55 m *Efficiency (η): ≥65%","No",0,75000],
["Sanitary Installation","Construct a rectangular manhole using 250mm thick C-25 Concrete walls, with internal dimensions of 600mm x 600mm x 600mm (average depth). The interior should be plastered with three coats of cement/sand mix ratio 1:3. The base will be a reinforced concrete (R.C) slab sized at 1700mm x 1700mm x 250mm, complete with benching and bottom channeling using mass concrete C-15. Additionally, provide a 150mm layer of granular material beneath the base slab, compacted on a layer of earth. The manhole shall feature a non-ventilated, municipal cast iron cover of Class E600, meeting the European standard EN124. The cost estimate should encompass excavation, cartaway to a distance of no less than 5km, backfilling, formwork, reinforcing bars, and all related incidental works as depicted in the detailed drawing.","No",9,38900],
["Sanitary Installation","Fill and spread coarse gravel (20-30mm) to an average depth of 1 meter and average width of 1.0 meter.","m³",0,4180.95],
["Sanitary Installation","Install woven geotextile membrane (400gm/m2) around the gravel pack.","m²",0,40],
["Sanitary Installation","Apply waterproofing membrane made from premium grade heavily modified bitumen, reinforced with a core of non-woven polyester fabric. The membrane should have a slated surface finish, be 4mm thick, and cover the shear wall according to the provided detail.","m²",0,1452.84],
["Sanitary Installation","Install diameter 200mm; PN10 (DIN 8062) solid uPVC pipe with a minimum wall thickness of 9.6mm. Include all necessary connecting pieces such as bends, Ys, reducers, and cleanouts. Ensure that the pipes, accessories, fittings, and welding methods comply with BS5255 standards or equivalent institution. The price will encompass all necessary assistance for the installation works.","ml",0,1797.16],
["Sanitary Installation","Construct a circular reinforced concrete sump chamber for a submersible electric-driven dewatering pump. The sump chamber will feature the following specifications: * Reinforced concrete wall: 100mm thick (C-30 grade), reinforced with minimum ERA specification requirements using diameter 8mm and 6mm reinforcement bars. * Internal diameter: 1000mm * Depth: 1200mm * Well-finished internally * Base: Precast reinforced concrete slab, 150mm thick, diameter 1400mm * Precast R.C cover slab: Diameter 1100mm, 150mm thick, reinforced with diameter 8mm reinforcement bars spaced at 140mm intervals both ways * Provide 150mm thick granular materials beneath the slab, on a compacted earth base, as per detailed drawing specifications. * Manhole cover: Cast iron, diameter 600mm, thickness 27mm, with a frame of 720mm diameter, resting on beams of size 250x150mm. The unit price will include excavation of the pit to a maximum depth of 1200mm, cart away of excavated soil, and installation of the dewatering pump on a holding damp.","No",0,22580],
["Sanitary Installation","Supply, install, and commission a submersible pump for subsurface water, complete with all necessary accessories. The price will include the provision of all required accessories and all necessary assistance works. Specifications: * Discharge (Q): 4.5 liters per second * Head (H): 16 meters * Efficiency (η): ≥65%","No",0,55000],
["Sanitary Installation","Construct a septic tank with an effective volume of 15m3 using masonery walls. The internal dimensions of the tank will be 2500mm x 2500mm x 2500mm (depth). The construction will be executed in accordance with provided sanitary and structural drawings and instructions. The price will encompass excavation to the required depth, backfilling, cart away of excavated material, and all necessary assistance works.","No",1,213012.56],
["Sanitary Installation","Construct a septic tank with an effective volume of 25m3 using masonery walls. The internal dimensions of the tank will be 3000mm x 3000mm x 3000mm (depth). The construction will be executed in accordance with provided sanitary and structural drawings and instructions. The price will encompass excavation to the required depth, backfilling, cart away of excavated material, and all necessary assistance works.","No",0,290054.09],
["Sanitary Installation","Construct a septic tank with an effective volume of 50m3 using reinforced concrete (RC) walls. The internal dimensions of the tank will be 35000mm x 3500mm x 3500mm (depth). The construction will be executed in accordance with provided sanitary and structural drawings and instructions. The price will encompass excavation to the required depth, backfilling, cart away of excavated material, and all necessary assistance works.","No",0,567965.23],
["Sanitary Installation","Construct a septic tank with an effective volume of 75m3 using reinforced concrete (RC) walls. The internal dimensions of the tank will be 6800mm x 3950mm x 3100mm (depth). The construction will be executed in accordance with provided sanitary and structural drawings and instructions. The price will encompass excavation to the required depth, backfilling, cart away of excavated material, and all necessary assistance works.","No",0,1138241.59],
["Sanitary Installation","Supply, lay, test, and commission UL listed & FM approved galvanized steel pipe, schedule 40, conforming to the latest standard specification for welded steel pipe of ASTM A-53. This pipe will supply water for all fire precaution systems. Fittings shall be threaded type made of malleable iron in conformance to ANSI B 16.3 for diameters smaller than 40mm, and for larger diameters, rubber gasketed groove end pipe and fittings shall be installed. All fittings must be UL listed and FM approved, and the system will be equipped with all necessary accessories to ensure functionality. The unit price will include painting of the complete pipeline and fittings, as well as all necessary assistance for installation works. The installation will be tested twice the working pressure to ensure its reliability. - Dia. 25mm","ml",0,1149.04],
["Sanitary Installation","Supply, lay, test, and commission UL listed & FM approved galvanized steel pipe, schedule 40, conforming to the latest standard specification for welded steel pipe of ASTM A-53. This pipe will supply water for all fire precaution systems. Fittings shall be threaded type made of malleable iron in conformance to ANSI B 16.3 for diameters smaller than 40mm, and for larger diameters, rubber gasketed groove end pipe and fittings shall be installed. All fittings must be UL listed and FM approved, and the system will be equipped with all necessary accessories to ensure functionality. The unit price will include painting of the complete pipeline and fittings, as well as all necessary assistance for installation works. The installation will be tested twice the working pressure to ensure its reliability. - Dia. 32 mm","ml",0,1302.7],
["Sanitary Installation","Supply, lay, test, and commission UL listed & FM approved galvanized steel pipe, schedule 40, conforming to the latest standard specification for welded steel pipe of ASTM A-53. This pipe will supply water for all fire precaution systems. Fittings shall be threaded type made of malleable iron in conformance to ANSI B 16.3 for diameters smaller than 40mm, and for larger diameters, rubber gasketed groove end pipe and fittings shall be installed. All fittings must be UL listed and FM approved, and the system will be equipped with all necessary accessories to ensure functionality. The unit price will include painting of the complete pipeline and fittings, as well as all necessary assistance for installation works. The installation will be tested twice the working pressure to ensure its reliability. - Dia. 40 mm","ml",0,1456.37],
["Sanitary Installation","Supply, lay, test, and commission UL listed & FM approved galvanized steel pipe, schedule 40, conforming to the latest standard specification for welded steel pipe of ASTM A-53. This pipe will supply water for all fire precaution systems. Fittings shall be threaded type made of malleable iron in conformance to ANSI B 16.3 for diameters smaller than 40mm, and for larger diameters, rubber gasketed groove end pipe and fittings shall be installed. All fittings must be UL listed and FM approved, and the system will be equipped with all necessary accessories to ensure functionality. The unit price will include painting of the complete pipeline and fittings, as well as all necessary assistance for installation works. The installation will be tested twice the working pressure to ensure its reliability. - Dia. 50 mm","ml",0,2365.21],
["Sanitary Installation","Supply, lay, test, and commission UL listed & FM approved galvanized steel pipe, schedule 40, conforming to the latest standard specification for welded steel pipe of ASTM A-53. This pipe will supply water for all fire precaution systems. Fittings shall be threaded type made of malleable iron in conformance to ANSI B 16.3 for diameters smaller than 40mm, and for larger diameters, rubber gasketed groove end pipe and fittings shall be installed. All fittings must be UL listed and FM approved, and the system will be equipped with all necessary accessories to ensure functionality. The unit price will include painting of the complete pipeline and fittings, as well as all necessary assistance for installation works. The installation will be tested twice the working pressure to ensure its reliability. - Dia. 65 mm","ml",0,3071.23],
["Sanitary Installation","Supply, lay, test, and commission UL listed & FM approved galvanized steel pipe, schedule 40, conforming to the latest standard specification for welded steel pipe of ASTM A-53. This pipe will supply water for all fire precaution systems. Fittings shall be threaded type made of malleable iron in conformance to ANSI B 16.3 for diameters smaller than 40mm, and for larger diameters, rubber gasketed groove end pipe and fittings shall be installed. All fittings must be UL listed and FM approved, and the system will be equipped with all necessary accessories to ensure functionality. The unit price will include painting of the complete pipeline and fittings, as well as all necessary assistance for installation works. The installation will be tested twice the working pressure to ensure its reliability. - Dia. 80 mm","ml",0,3741.77],
["Sanitary Installation","Supply, lay, test, and commission UL listed & FM approved galvanized steel pipe, schedule 40, conforming to the latest standard specification for welded steel pipe of ASTM A-53. This pipe will supply water for all fire precaution systems. Fittings shall be threaded type made of malleable iron in conformance to ANSI B 16.3 for diameters smaller than 40mm, and for larger diameters, rubber gasketed groove end pipe and fittings shall be installed. All fittings must be UL listed and FM approved, and the system will be equipped with all necessary accessories to ensure functionality. The unit price will include painting of the complete pipeline and fittings, as well as all necessary assistance for installation works. The installation will be tested twice the working pressure to ensure its reliability. - Dia. 100 mm","ml",0,4657.62],
["Sanitary Installation","Supply, lay, test, and commission UL listed & FM approved galvanized steel pipe, schedule 40, conforming to the latest standard specification for welded steel pipe of ASTM A-53. This pipe will supply water for all fire precaution systems. Fittings shall be threaded type made of malleable iron in conformance to ANSI B 16.3 for diameters smaller than 40mm, and for larger diameters, rubber gasketed groove end pipe and fittings shall be installed. All fittings must be UL listed and FM approved, and the system will be equipped with all necessary accessories to ensure functionality. The unit price will include painting of the complete pipeline and fittings, as well as all necessary assistance for installation works. The installation will be tested twice the working pressure to ensure its reliability. - Dia. 150 mm","ml",0,6892.75],
["Sanitary Installation","Supply, lay, test, and commission UL listed & FM approved galvanized steel pipe, schedule 40, conforming to the latest standard specification for welded steel pipe of ASTM A-53. This pipe will supply water for all fire precaution systems. Fittings shall be threaded type made of malleable iron in conformance to ANSI B 16.3 for diameters smaller than 40mm, and for larger diameters, rubber gasketed groove end pipe and fittings shall be installed. All fittings must be UL listed and FM approved, and the system will be equipped with all necessary accessories to ensure functionality. The unit price will include painting of the complete pipeline and fittings, as well as all necessary assistance for installation works. The installation will be tested twice the working pressure to ensure its reliability. - Dia. 200 mm","ml",0,9127.88],
["Sanitary Installation","Fire Extinguisher : Supply and install a 6kg Dry Powder fire extinguisher suitable for ABCE class fires. The material will comply with certification and approval from TUV, BSI, NFPA, or equivalent institution. Additionally, it will come complete with approved standard hanging and fixing materials for proper installation.","No",0,5850],
["Sanitary Installation","Fire Hydrant: Supply and install UL listed/FM approved recessed wall-mounted drum-type fire hydrant hose reels, capable of swiveling 180 degrees, in accordance with BS EN671-1 standards. The installation will include a diameter 25mm and 30 meters long hose with a minimum working pressure of 16 bars, a spray jet nozzle, bronze gate valve, swinging guide arm, and all other necessary accessories. The cabinet will be factory-made from 1.2mm thick pretreated electro-galvanized sheet, painted with electrostatic powder steel coating and oven baked at a minimum of 180 degrees Celsius. The cabinet will feature an easily openable glass door, approximately sized 900 x 600 x 250mm. The price will include an angle valve, pressure reducer, and a 6kg ABC Chemical powder fire extinguisher housed inside the cabinet.","No",0,29350.14],
["Sanitary Installation","Supplying and installing an Automatic Air Release Valve with a diameter of 25mm. This includes providing and fixing a cut-off valve and drain valve, making necessary inlet/outlet connections, and securing it with M.S. brackets. All necessary assistance for the installation works will be provided.","No",0,1750],
["Sanitary Installation","Providing and installing heavy-duty Pressure Reducing Valves of approved make at the sprinkler and hose branches to regulate the pressure at remote nozzles to 1 to 1.4 bar on each floor. The valves will be - Diameter 80 mm","No",0,1950],
["Sanitary Installation","Providing and installing heavy-duty Pressure Reducing Valves of approved make at the sprinkler and hose branches to regulate the pressure at remote nozzles to 1 to 1.4 bar on each floor. The valves will be - Diameter 100 mm","No",0,2450],
["Sanitary Installation","Supplying and installing a high-quality Pressure Gauge capable of measuring pressure up to 20 bar (300 PSI). This includes providing necessary fittings such as a three-way valve, nut, nipple, etc. The diameter of the pressure gauge will be 100 mm","No",0,2580],
["Sanitary Installation","Supplying and installing a Cast Iron horizontal/vertical type non-return valve (dual plate) conforming to API 594 standards. The valve will feature a Cast Iron body, Stainless Steel disc, Stainless Steel stem, EPDM seal, and will be complete with companion flanges, bolts, nuts, washers, and inserted rubber gasket as required. It will be of class PN 16 and have a diameter of 100 mm.","No",0,1250],
["Sanitary Installation","Providing and installing electrically operated flow indicating switches or water flow detectors with threaded connections for indicating water flow in the sprinkler branch line. These detectors will feature: * NEMA-4 rated enclosure suitable for vertical or horizontal mounting. * Installation in an accessible location as per manufacturer specifications. * Necessary cabling from sensors to the Alarm Panel. The diameter of the indicating switches or detectors will be 100 mm.","No",0,2850],
["Sanitary Installation","Providing and installing bronze orifice discs for the fire hydrant system to control the pressure within 5.5 Kegs/cm2. The nominal diameter of the orifice discs will range from 58mm to 90mm.","No",0,1560],
["Sanitary Installation","Providing, fixing, and testing UL listed /FM approved recessed pendent sprinkler heads with quartzoid bulbs, featuring a standard response and temperature rating of 57ºC (of K-Factor 78). The sprinkler heads will be made of stainless steel or brass and equipped with a universal deflector. The diameter of the sprinkler heads will be 15mm.","No",0,1250],
["Sanitary Installation","Providing, fixing, and testing UL listed /FM approved side wall sprinkler heads with quartzoid bulbs, featuring a standard response and temperature rating of 68ºC (of K-Factor 76). The sprinkler heads will be made of stainless steel or brass and equipped with a universal deflector, suitable for hotel rooms. The diameter of the sprinkler heads will be 15mm.","No",0,1560],
["Sanitary Installation","Supply and mount 15 m3 capacity fiber glass water tank as shown on sanitary drawing.","No",0,155915.76],
["Sanitary Installation","Supply and mount 30 m3 capacity fiber glass water tank as shown on sanitary drawing.","No",0,210732.87],
["Sanitary Installation","Supply, mount, test, and commission Hot Press Molded sectional GRP (Glass reinforced plastic) externally braced water tanks for domestic water supply. The tanks will be complete with the following specifications: * Panel size (Insulated): 1m x 1m and 1m x 0.5m, thickness=4.5mm * All connecting pieces and flanges (on drain, overflow, suction pipes) * 800x800mm properly hinged access door with insect-proof air vent, lockable * GRP internal ladder and Aluminum external access ladder * Appropriate water level indicator (Cat and Mouse indicator) - Type: AQUASTOW from A.C. Plastic Industries Limited or equivalent Additionally, a 30m3 municipal water storage tank for domestic and fire water use in the basement will be provided. The size of the tank will be 2000 x 6000 x 2500 mm (Length x Width x Height).","No",0,1150000],
["Sanitary Installation","Supply, mount, test, and commission Hot Press Molded sectional GRP (Glass reinforced plastic) externally braced water tanks for domestic water supply. The tanks will be complete with the following specifications: * Panel size (Insulated): 1m x 1m and 1m x 0.5m, thickness=4.5mm * All connecting pieces and flanges (on drain, overflow, suction pipes) * 800x800mm properly hinged access door with insect-proof air vent, lockable * GRP internal ladder and Aluminum external access ladder * Appropriate water level indicator (Cat and Mouse indicator) - Type: AQUASTOW from A.C. Plastic Industries Limited or equivalent Additionally, a 60m3 municipal water storage tank for domestic and fire water use in the basement will be provided. The size of the tank will be 4000 x 6000 x 2500 mm (Length x Width x Height).","No",0,2300000],
["Sanitary Installation","Supply, install, and commission approved quality automatic fire water pumps on a common base plate, including the following components: * Valves (one-way, safety, stop valves) * Manometers * Manifolds (suction and delivery) * Strainers * Common base plate and necessary accessories for complete installation and proper performance. The price will also include a fuel tank for standby pumps adequate for at least two hours, an exhaust duct system for the diesel standby pump, and all civil assistance works. The work will be carried out in accordance with the manufacturer's instructions and as shown on the drawings. Additionally, the price will include all necessary accessories required for the proper operation of the system that are not specified or shown on the drawings. The automatic fire pumps for the sprinkler system will have the following approximate capacities: a) Electric Fire Pumps: * Capacity: * Discharge (Q) = 16 liters/second * Head (H) = 135m * Efficiency (η) ≥ 70% b) Standby Diesel Fire Pump (including exhaust duct): * Capacity: * Discharge (Q) = 16 liters/second * Head (H) = 135m * Efficiency (η) ≥ 70% c) Jockey Pump: * Capacity: * Discharge (Q) = 2 liters/second * Head (H) = 135m * Efficiency (η) ≥ 70% All necessary accessories required for the proper automatic operation of the system and a compatible Jockey Pump to maintain the required pressure as per the manufacturer's specification will be provided.","No",0,1760000],
["Sanitary Installation","Supply, install, and commission approved quality automatic fire water pumps on a common base plate, including the following components: * Valves (one-way, safety, stop valves) * Manometers * Manifolds (suction and delivery) * Strainers * Common base plate and necessary accessories for complete installation and proper performance. The price will also include a fuel tank for standby pumps adequate for at least two hours, an exhaust duct system for the diesel standby pump, and all civil assistance works. The work will be carried out in accordance with the manufacturer's instructions and as shown on the drawings. Additionally, the price will include all necessary accessories required for the proper operation of the system that are not specified or shown on the drawings. The automatic fire pumps for the sprinkler system will have the following approximate capacities: a) Electric Fire Pumps: * Capacity: * Discharge (Q) = 16 liters/second * Head (H) = 135m * Efficiency (η) ≥ 70% b) Standby Diesel Fire Pump (including exhaust duct): * Capacity: * Discharge (Q) = 16 liters/second * Head (H) = 135m * Efficiency (η) ≥ 70% c) Jockey Pump: * Capacity: * Discharge (Q) = 2 liters/second * Head (H) = 135m * Efficiency (η) ≥ 70% All necessary accessories required for the proper automatic operation of the system and a compatible Jockey Pump to maintain the required pressure as per the manufacturer's specification will be provided.","No",0,1760000],
["Sanitary Installation","Supply, install, and commission approved quality automatic fire water pumps on a common base plate, including the following components: * Valves (one-way, safety, stop valves) * Manometers * Manifolds (suction and delivery) * Strainers * Common base plate and necessary accessories for complete installation and proper performance. The price will also include a fuel tank for standby pumps adequate for at least two hours, an exhaust duct system for the diesel standby pump, and all civil assistance works. The work will be carried out in accordance with the manufacturer's instructions and as shown on the drawings. Additionally, the price will include all necessary accessories required for the proper operation of the system that are not specified or shown on the drawings. The automatic fire pumps for the sprinkler system will have the following approximate capacities: a) Electric Fire Pumps: * Capacity: * Discharge (Q) = 16 liters/second * Head (H) = 135m * Efficiency (η) ≥ 70% b) Standby Diesel Fire Pump (including exhaust duct): * Capacity: * Discharge (Q) = 16 liters/second * Head (H) = 135m * Efficiency (η) ≥ 70% c) Jockey Pump: * Capacity: * Discharge (Q) = 2 liters/second * Head (H) = 135m * Efficiency (η) ≥ 70% All necessary accessories required for the proper automatic operation of the system and a compatible Jockey Pump to maintain the required pressure as per the manufacturer's specification will be provided.","No",0,1760000],
["Sanitary Installation","Supply, install, and commission approved quality automatic fire water pumps on a common base plate, including the following components: * Valves (one-way, safety, stop valves) * Manometers * Manifolds (suction and delivery) * Strainers * Common base plate and necessary accessories for complete installation and proper performance. The price will also include a fuel tank for standby pumps adequate for at least two hours, an exhaust duct system for the diesel standby pump, and all civil assistance works. The work will be carried out in accordance with the manufacturer's instructions and as shown on the drawings. Additionally, the price will include all necessary accessories required for the proper operation of the system that are not specified or shown on the drawings. The automatic fire pumps for the sprinkler system will have the following approximate capacities: a) Electric Fire Pumps: * Capacity: * Discharge (Q) = 16 liters/second * Head (H) = 135m * Efficiency (η) ≥ 70% b) Standby Diesel Fire Pump (including exhaust duct): * Capacity: * Discharge (Q) = 16 liters/second * Head (H) = 135m * Efficiency (η) ≥ 70% c) Jockey Pump: * Capacity: * Discharge (Q) = 2 liters/second * Head (H) = 135m * Efficiency (η) ≥ 70% All necessary accessories required for the proper automatic operation of the system and a compatible Jockey Pump to maintain the required pressure as per the manufacturer's specification will be provided.","No",0,1760000],
["Electrical Installation","60 x 60 x 60 cm single brick inspection pit with the cover top inscribed \"Earthing\" as per the detail drawing","No",2,12000],
["Electrical Installation","1x120 sq mm copper earth conductor from GENERATOR, ATS, TRANSFORMER earthing terminals to Equi potential earth bar and from EQPEB to eathing rode.","m",36.7423,700],
["Electrical Installation","Note:If the earth resistence is more than 5 ohms 'add additional electrode spaced at length of the electrode","No",1,650],
["Electrical Installation","with busbar 630A and 25% reserve space.","No",0,394484.62],
["Electrical Installation","with busbar 63A and 25% reserve space.","No",0,45600],
["Electrical Installation","with bus bar of 63A and 25% reserve space.","No",2,32857.1],
["Electrical Installation","with bus bar of 63A and 25% reserve space.","No",0,35253.68],
["Electrical Installation","with bus bar of 63A and 25% reserve space.","No",0,32857.1],
["Electrical Installation","with bus bar of 63A and 25% reserve space.","No",0,27554.18],
["Electrical Installation","Flush mounted light points fed through PVC insulated conductors of 2x2.5 mm² inside PVC conduits of 16mm diameter,including junction boxes with covers insulating screw cap connectors.","No",252,2446.8],
["Electrical Installation","Single switch","No",62,462],
["Electrical Installation","Double gung switch","No",51,549.88],
["Electrical Installation","Two way switch","No",131,547.99],
["Electrical Installation","Intermediate switch","No",7,547.99],
["Electrical Installation","16A/1P flush mounted socket outlets point fed through PVC insulated conductors of 3x2.5mm² inside PVC conduits of 16mm diameter including junction boxes with covers and insulating screw cap connectors.","No",294,1411.42],
["Electrical Installation","Ditto but for twin socket outlets","No",52,1650],
["Electrical Installation","25A/1P flush mounted socket outlets fed through PVC insulated conductors of 3x6mm² inside PVC conduits of 25mm diameter including junction boxes with covers and insulating screw cap connectors.","No",16,3812.58],
["Electrical Installation","Flush mounting socket outlet of 16A/1P,","No",289,459.6],
["Electrical Installation","Flush mounting socket outlet of 16A/1P, Waterproof","No",5,620],
["Electrical Installation","Flush mounting socket outlet of 16A/1P twin,.","No",52,650.4],
["Electrical Installation","Flush mounting socket outlet of 25A/1P,","No",16,459.6],
["Electrical Installation","TYPE-1 60X60 Led Panel Light","No",0,5600],
["Electrical Installation","TYPE-2 SPOT LIGHT","No",26,600],
["Electrical Installation","TYPE-3 CAFTERIA DOWN LIGHT","No",76,7500],
["Electrical Installation","TYPE-4 OUTDOOR WALL LIGHT","No",13,2150],
["Electrical Installation","TYPE-5 BATH ROOM MIRROR LIGHT","No",26,3600],
["Electrical Installation","TYPE-6 INDOOR LIGHT BEDROOM","No",69,3600],
["Electrical Installation","TYPE-7 INDOOR LIGHT LIVING ROOM","No",38,3600],
["Electrical Installation","TYPE-8 5X18W LED CHANDELIER LIGHT 7200 LM OR EQUIVALENT","No",0,30000],
["Electrical Installation","TYPE-9 250 WATT PENDANT LIGHT FOR COMMERCIAL BUILDING ENTRANCE OR EQUIVALENT","No",0,30000],
["Electrical Installation","TYPE-10 70 WATT SAUNA LIGHT OR EQUIVALENT","No",0,8000],
["Electrical Installation","Type E1=DISANO 612 Safety- emergency+1x18w lamp emergency lighting system shall be installed with standard dimensions as indicated on the drawings throughout building for the convenient of the public and workers. The system shall provide safety evacuation of public during emergency for with at least of 3hr emergency battery","No",4,5438.6],
["Electrical Installation","Supply and installation of Gypsum Lighting LED Linear Light for ceilings and walls according to the interior design. Provide high-quality LED linear lights within 10watt per meter. Ensure proper wiring, secure fixing, and alignment. Deliver a well-lit space with modern aesthetics, completing the project within [Specify Timeframe].","ml",0,273.6],
["Electrical Installation","Supply and installation of Gypsum Lighting LED Linear strip Light for ceilings according to the interior design. Provide high-quality LED linear lights within 7 watt per meter. Ensure proper wiring, secure fixing, and alignment. Deliver a well-lit space with modern aesthetics, completing the project within [Specify Timeframe].","ml",0,265.5],
["Electrical Installation","Fire alarm system installation points fed through fire alarm system tuff cable of two core with an over sheath and earth conductor 2 x 2.5mm² inside PVC conduit of 21mm diameter.(fire cable specified separetly elsewhere)","No",0,15000],
["Electrical Installation","FIRE ALARM CONTROL PANEL:- 1 loop addressable fire detection panel for the management of addressable type systems. Each loop allows the connection of 125 detectors and 125 modules. The control panel allows to manage separate gas detection system, thanks to a special interface module, the display must be on a separate remote terminal for technical alarms only. Output sounder controlled, relay output for general alarm and fault. Two serial outputs in standard version with two optional through additional card. Standard outputs for 22 terminals and PCs for download/upload programming. Optional outputs for Ethernet (TCP / IP) connection and USB output for PC or printer, or output for connection to RS232/485 NOTE-FIRE-NET. Graphic display with 8 rows by 40 columns. Programmable text 32 characters each point and 32 characters each zone. 150 geographical zones and 400 groups with logical operators (AND, OR, DEL, etc...). 999 events archive. Auto programming of the loop with double address recognition. Signal for maintenance requirements for the detectors. CPD Certificate according to EN 54 parts 2 and 4. Power supply 230VAC. Standard Power Supply 2,7A. 1A at 24VDC auxiliary power. 12VDC charging of two batteries 17Ah. Dimensions: 483mm x 266mm x 111mm.","No",0,250000],
["Electrical Installation","FIRE ALARM CONTROL PANEL:- 2 loop addressable fire detection panel for the management of addressable type systems. Each loop allows the connection of 125 detectors and 125 modules. The control panel allows to manage separate gas detection system, thanks to a special interface module, the display must be on a separate remote terminal for technical alarms only. Output sounder controlled, relay output for general alarm and fault. Two serial outputs in standard version with two optional through additional card. Standard outputs for 22 terminals and PCs for download/upload programming. Optional outputs for Ethernet (TCP / IP) connection and USB output for PC or printer, or output for connection to RS232/485 NOTE-FIRE-NET. Graphic display with 8 rows by 40 columns. Programmable text 32 characters each point and 32 characters each zone. 150 geographical zones and 400 groups with logical operators (AND, OR, DEL, etc...). 999 events archive. Auto programming of the loop with double address recognition. Signal for maintenance requirements for the detectors. CPD Certificate according to EN 54 parts 2 and 4. Power supply 230VAC. Standard Power Supply 2,7A. 1A at 24VDC auxiliary power. 12VDC charging of two batteries 17Ah. Dimensions: 483mm x 266mm x 111mm.","No",0,450000],
["Electrical Installation","Surface/Recessed mounted fire alarm addressable optical type heat detector with standard base , auto configuring, shorting link in case of detector removal, detector locking facility, common base system, led status indicator, automatic day night mode operation with manual override.","No",0,15000],
["Electrical Installation","Surface/Recessed mounted fire alarm addressable optical type smoke detector with standard base, auto configuring, shorting link in case of detector removal, detector locking facility, common base system, led status indicator, automatic day night mode operation with manual override.","No",0,15000],
["Electrical Installation","Fire alarm sounder (siren) with sound presure of 110 dB at 1 meter (Red) with all necessary mounting accessories.","No",0,2800],
["Electrical Installation","Fire alarm, addressable notification sounder-beacon device/ sounder + visual indicator/, loop powered, for wall mounting with low current, and high volume output,with set-up, and test possibility at point of installation.","No",0,15000],
["Electrical Installation","Surface/Flush mounted addressable manual call point, non-frangible, resettable element, with an integral LED status indicator,with inbuilt short circuit isolator, auto configuring, testing facility, red color with fire mark -IP42.","No",0,15000],
["Electrical Installation","Fire alarm system shielded cable size of 2 x 2.5mm² dual shielded bare Copper(BC) conductor -7/0.255mm solid , PVC insulation of 1.35mm diameter, PVC jacket, with Al-Mylar foil shield with 30minutes fire rating to BS8434-1","M",0,200],
["Electrical Installation","PVC pipe of 110mm diameter.","M",36.7423,523.45],
["Electrical Installation","PVC pipe of 50mm diameter.","M",3.3,246.38],
["Electrical Installation","PVC pipe of 32mm diameter.","M",3,160.49],
["Electrical Installation","Cable tray: Hot dip galvanized steel cable tray,size of 300mm x 100mm section,sheet metal thickness of 1.5mm for Low Voltage system cables-(power cables), perforated bottom type including sheet metal cover, ceiling support bracket every 1.5m, bends, and other fixing accessories.","M",0,560],
["Electrical Installation","Cable ladder :Hot dip galavanized after fabrication, cable ladder, approved type including jont, elbows and T-joint for horizontal change in direction, hing connector for vertical change in direction, wall , cover & pendant brakets for support from the wall and ceiling respectively complete with connectors and a-50mmx100mm for low volatage cables through risers having all the necessary accessories necessary accessories.","M",0,900],
["Electrical Installation","5x10 sq.mm","M.",36.7423,1577.66],
["Electrical Installation","5x6 sq.mm","M.",3.3,1180.7],
["Electrical Installation","Early Streamer Emmision(ESE) Protector SI 45 with mounting mast of H=2m and all necessary connecting acessories.","No",0,37192.26],
["Electrical Installation","25x3mm copper tape with all necessary roof connecting accessories","m",0,741.5],
["Electrical Installation","25 x 3mm insulated copper tape with vertical supportings every 1m to the wall & all the necessary accessories coordinate the routing of down conductors with the building external skin and architectural features.","m",0,700],
["Electrical Installation","50 x 50 x 50 cm test pit with top cover inscribed \"Test pit\" as per the detail drawing","No",0,2314.81],
["Electrical Installation","1 x 70 sq.mm bare copper wire or 1x120sq mm cu wire","m",0,253.75],
["Electrical Installation","Diameter 16mm & 1500mm long copper rod","No",0,874.8],
["Electrical Installation","Surface mounted main distribution frame 150pairs telephone terminal block or Punch down blocks, inluding back bone cabling with lockable doors wall support structure complete accessories or equivalent pair as ETC standard","Nº",0,68000],
["Electrical Installation","Data/Telephone points fed through 2x(twisted pair category 6 UTP cable) inside PVC conduit of 25mm diameter(lav=20m).","No",0,4800],
["Electrical Installation","Data/Telephone points fed through 1x(twisted pair category 6 UTP cable) inside PVC conduit of 25mm diameter(lav=20m).","No",0,4000],
["Electrical Installation","RJ 45 twin outlets type LEGRAND 2x[74213] category 6 with 8 contacts complete with clip on support frame.","No",0,550],
["Electrical Installation","RJ 45 twin outlets type LEGRAND [74213] category 6 with 8 contacts complete with clip on support frame.","No",0,550],
["Electrical Installation","The installation of an SMATV system encompasses a range of tasks, including: Installation entails cable pulling, wall outlet termination, and fixing of taps, splitters, and amplifiers.Each node undergoes testing to identify signal loss, ensuring optimal performance.Amplifiers are securely fixed to enhance signal strength. Satellite dishes and receivers are mounted and aligned for effective signal reception. Channel testing confirms the functionality and quality of received channels. Specialized RF professional toolkits are employed throughout the process. Encoders are configured to facilitate signal encoding and transmission. Thorough system testing is conducted at various room points to guarantee seamless operation. Comprehensive documentation and test result data are provided for future reference and maintenance.","Ls",0,10000],
["Electrical Installation","SMATV outlet point fed through PVC insulated RG6/U coaxial cable (cable specified sparetly elsewhere) in conduit of f 19mm including junction boxes with covers for flush mounting.","No",0,1000],
["Electrical Installation","RG 6/U satellite coaxial 75ohm cable, Bare Copper(BC) conductor -1.02mm solid , Physical Foam(PF) dielectric4.8mm diameter, PVC jacket-7.0mm diameter, with aluminium foil shield, RG series satellite cables 75ohm,","m",0,200],
["Electrical Installation","TV coaxial socket outlet type LEGRAND Vela 6827 81 or equivalent having category 6 with 4 contacts complete with clip on support frame.","No",0,300],
["Electrical Installation","AMPLIFIER MULTISWITCH 4 INPUTS","No",0,40000],
["Electrical Installation","8 way spliter","No",0,3000],
["Electrical Installation","2 way spliter","No",0,1000],
["Electrical Installation","Dish to comply with ETSI 300784","No",0,9600],
["Electrical Installation","Quad LNB with built in DiSEqC(digital satelite Equipment control) support","No",0,2400],
["Electrical Installation","GHV 530 amplifier","No",0,7000],
["Electrical Installation","CCTV-IP SYSTEM- CAT/6 CABLES on cable tray (cable tray specified else where separatly) to junction box, and inside PVC pipe size of 19mm diameter from junction box to IP CAMERA point, as well as the following works where applicable.","No",0,6000],
["Electrical Installation","Cable Cat.6 U/UTP 4pairs, type Legrand cat No-327 54 or equivalent,","ml",0,160],
["Electrical Installation","8MP indoor dome camera with 2.8~12mm Vari-focal lens with POE IP66 type HIKVISION - DS-2CD2745F-I or equivalent.","NO",0,25000],
["Electrical Installation","Pentaplex functionality: Allows for simultaneous live monitoring, recording, playback, extraction, and remote access. Control Options: Can be operated via front panel buttons, mouse, or remote access. Built-in DVD Writer: Equipped with a DVD writer for convenient data storage. Video Compression Format: Utilizes the H264 compression format. Recording Frame Rates: * Supports up to 25 frames per second for four cameras at full HD resolution. * Supports up to 25 frames per second for sixteen cameras at D1 resolution. Storage Capacity: Features 2 x 2 TB internal hard disks, totaling 4TB. Recording Options: * Offers either 15 days of recording for sixteen cameras at 25 frames per second in D1 resolution (bitrate of 1Mb/s per camera). * Alternatively, provides 30 days of recording for sixteen cameras at 12 frames per second in D1 resolution (bitrate of 500Kb/s per camera).","No",0,500000],
["Electrical Installation","POE Switch Description: A 16-port POE Gigabit Switch designed for both power supply and data transmission purposes. Port Specifications: Features 16 independent 10/100/1000Mbps PoE network interfaces. Power Output: Capable of delivering a maximum of 30W per single port and up to 240W in total (15W allocated for each port). Supported PoE Standard: Adheres to the IEEE 802.3af/at standard for Power over Ethernet.","No",0,50000],
["Electrical Installation","Video monitor, 55\" color, LED-backlit technology with FHD 1920 x 1080 resolution, maximum resolution: FHDMI/BNC/VGA/S Video inputs including wall mounting supports, complete, type Legrand 4 305 73 + 4 306 04 or equivalent.","No",0,200000],
["Electrical Installation","Control Panel: * Automatic Start: Mounted on the generator, equipped for automatic start on mains failure with an Automatic Transfer Switch (ATS) of 2000A/3ph at 50Hz. * Protection Features: Incorporates various protection measures including low oil pressure, high coolant temperature, over/under-speed of the diesel engine, voltage fluctuations, engine failure to start, over-current, and short-circuit detection. * Alarm Signals: Provides alarm signals for battery failure, low/high battery voltage, and low fuel level. * Display: Features panel display showing all protection and alarm statuses, as well as meters for three-phase current reading, voltage, frequency, etc. Base: * Mounting: Positioned on a steel base frame with anti-vibration mounts. * Fuel Tank Capacity: Accommodates a 120-liter fuel tank along with batteries. Operators Manual: Comprehensive manual includes recommended spare parts usage, operation and maintenance procedures, and electrical diagrams for reference.","set",0,8000000],
["Electrical Installation","Control Panel: * Automatic Start: Mounted on the generator, equipped for automatic start on mains failure with an Automatic Transfer Switch (ATS) of 2000A/3ph at 50Hz. * Protection Features: Incorporates various protection measures including low oil pressure, high coolant temperature, over/under-speed of the diesel engine, voltage fluctuations, engine failure to start, over-current, and short-circuit detection. * Alarm Signals: Provides alarm signals for battery failure, low/high battery voltage, and low fuel level. * Display: Features panel display showing all protection and alarm statuses, as well as meters for three-phase current reading, voltage, frequency, etc. Base: * Mounting: Positioned on a steel base frame with anti-vibration mounts. * Fuel Tank Capacity: Accommodates a 120-liter fuel tank along with batteries. Operators Manual: Comprehensive manual includes recommended spare parts usage, operation and maintenance procedures, and electrical diagrams for reference.","set",0,10000000],
["Electrical Installation","Control Panel: * Automatic Start: Mounted on the generator, equipped for automatic start on mains failure with an Automatic Transfer Switch (ATS) of 2000A/3ph at 50Hz. * Protection Features: Incorporates various protection measures including low oil pressure, high coolant temperature, over/under-speed of the diesel engine, voltage fluctuations, engine failure to start, over-current, and short-circuit detection. * Alarm Signals: Provides alarm signals for battery failure, low/high battery voltage, and low fuel level. * Display: Features panel display showing all protection and alarm statuses, as well as meters for three-phase current reading, voltage, frequency, etc. Base: * Mounting: Positioned on a steel base frame with anti-vibration mounts. * Fuel Tank Capacity: Accommodates a 120-liter fuel tank along with batteries. Operators Manual: Comprehensive manual includes recommended spare parts usage, operation and maintenance procedures, and electrical diagrams for reference.","set",0,13000000],
["Electrical Installation","* Handrail: Equipped with handrails on three sides for passenger safety. * Mirror: Installed on three sides/half for enhanced visibility. * Counterweight: Includes counterweight as per standard requirements. * Outer Displays: Digital number indicators for car position and direction on all floors, with call panels for up and down requests. * Ventilation: Natural grill and fan system for proper airflow. * Guide Rail: Utilizes steel profile guide rails according to industry standards. * Emergency Device: Automatic emergency rescue device with approved battery backup for power failure situations. * Civil Works: Price includes scaffolding, painting, and other necessary civil works. * Machine Room: Lift machine room provided with power panel, controls, heat-resistant power cables, light points, and socket outlets. * Shaft Lighting: Approved lift shaft lighting with control switch as per specifications. * Pit Socket: Provision of a twin socket outlet connected to 16A/1ph/Icu=6KA branch circuit inside the pit. * Safety Features: Includes safety gear on the counterweight for added protection during operation.","set",0,5653000],
["Mechanical Installation","Provide and install a modular multi-variable air conditioning system as depicted in the drawing, inclusive of the outdoor unit, refrigerant piping, insulation for refrigerant pipes, drain piping, distribution joint, outdoor unit foundation, wall-mounted PLC controller, and data cables. Additionally, include accessories such as hangers, support, and Pelton pad. Duty: Heat recovery Cooling/Heating Capacity - VRF-1: 51.5 kW (cooling) / 56 kW (heating); Power input: 18 kW","No",0,9000000],
["Mechanical Installation","Provide and install a modular multi-variable air conditioning system as depicted in the drawing, inclusive of the outdoor unit, refrigerant piping, insulation for refrigerant pipes, drain piping, distribution joint, outdoor unit foundation, wall-mounted PLC controller, and data cables. Additionally, include accessories such as hangers, support, and Pelton pad. Duty: Heat recovery Cooling/Heating Capacity - VRF-2: 67.2 kW (cooling) / 76 kW (heating); Power input: 23 kW","No",0,11800000],
["Mechanical Installation","Provide and install a modular multi-variable air conditioning system as depicted in the drawing, inclusive of the outdoor unit, refrigerant piping, insulation for refrigerant pipes, drain piping, distribution joint, outdoor unit foundation, wall-mounted PLC controller, and data cables. Additionally, include accessories such as hangers, support, and Pelton pad. Duty: Heat recovery Cooling/Heating Capacity - VRF-3: 99.5 kW (cooling) / 113 kW (heating); Power input: 32 kW","No",0,18000000],
["Mechanical Installation","Provide and install a modular multi-variable air conditioning system as depicted in the drawing, inclusive of the outdoor unit, refrigerant piping, insulation for refrigerant pipes, drain piping, distribution joint, outdoor unit foundation, wall-mounted PLC controller, and data cables. Additionally, include accessories such as hangers, support, and Pelton pad. Duty: Heat recovery Cooling/Heating Capacity - VRF-4: 120 kW (cooling) / 132 kW (heating); Power input: 40 kW","No",0,21000000],
["Mechanical Installation","Provide and install modular multi-variable indoor units as illustrated in the drawing, including modulating 3-way valves, return grilles or diffusers, controllers, variable speed fans, washable filters, and all necessary fixing accessories to ensure system completion. Accessories such as hangers and supports are to be included in the price. Duty: Cooling/Heating Capacity - FCU-1: 3.6 kW (cooling) / 4 kW (heating); Power input: 250 W; Ducted","No",0,465000],
["Mechanical Installation","Provide and install modular multi-variable indoor units as illustrated in the drawing, including modulating 3-way valves, return grilles or diffusers, controllers, variable speed fans, washable filters, and all necessary fixing accessories to ensure system completion. Accessories such as hangers and supports are to be included in the price. Duty: Cooling/Heating Capacity - FCU-2: 6 kW (cooling) / 6.5 kW (heating); Power input: 250 W; Ducted","No",0,570000],
["Mechanical Installation","Provide and install modular multi-variable indoor units as illustrated in the drawing, including modulating 3-way valves, return grilles or diffusers, controllers, variable speed fans, washable filters, and all necessary fixing accessories to ensure system completion. Accessories such as hangers and supports are to be included in the price. Duty: Cooling/Heating Capacity - FCU-3: 7.1 kW (cooling) / 8 kW (heating); Power input: 250 W; Ducted","No",0,605000],
["Mechanical Installation","Provide and install modular multi-variable indoor units as illustrated in the drawing, including modulating 3-way valves, return grilles or diffusers, controllers, variable speed fans, washable filters, and all necessary fixing accessories to ensure system completion. Accessories such as hangers and supports are to be included in the price. Duty: Cooling/Heating Capacity - FCU-4: 8 kW (cooling) / 9 kW (heating); Power input: 250 W; Ducted","No",0,640000],
["Mechanical Installation","Provide and install modular multi-variable indoor units as illustrated in the drawing, including modulating 3-way valves, return grilles or diffusers, controllers, variable speed fans, washable filters, and all necessary fixing accessories to ensure system completion. Accessories such as hangers and supports are to be included in the price. Duty: Cooling/Heating Capacity - FCU-5: 11.2 kW (cooling) / 12.5 kW (heating); Power input: 250 W; Ducted","No",0,820000],
["Mechanical Installation","Supply and install copper pipes, branch pieces, R134a refrigerant charge elbows, tees, and Y-connectors for the VRF air conditioning system as depicted in the drawing. The price should encompass hangers, valves, flexible connections, oil balancing pipes, gauges, insulation, and a collective drainage system to ensure functionality. Insulation: * Type: Closed cell rubber tube insulation with vapor barrier * For concealed piping: 10 mm x 48 kg/m³ insulation with vapor barrier, adhesive, and tape covering * For exposed piping: 20 mm x 48 kg/m³ insulation with vapor barrier and 0.4 mm aluminum cladding. Pipe Diameter sizes (mm) - 6.4","lm",0,1800],
["Mechanical Installation","Supply and install copper pipes, branch pieces, R134a refrigerant charge elbows, tees, and Y-connectors for the VRF air conditioning system as depicted in the drawing. The price should encompass hangers, valves, flexible connections, oil balancing pipes, gauges, insulation, and a collective drainage system to ensure functionality. Insulation: * Type: Closed cell rubber tube insulation with vapor barrier * For concealed piping: 10 mm x 48 kg/m³ insulation with vapor barrier, adhesive, and tape covering * For exposed piping: 20 mm x 48 kg/m³ insulation with vapor barrier and 0.4 mm aluminum cladding. Pipe Diameter sizes (mm) - 9.5","lm",0,2400],
["Mechanical Installation","Supply and install copper pipes, branch pieces, R134a refrigerant charge elbows, tees, and Y-connectors for the VRF air conditioning system as depicted in the drawing. The price should encompass hangers, valves, flexible connections, oil balancing pipes, gauges, insulation, and a collective drainage system to ensure functionality. Insulation: * Type: Closed cell rubber tube insulation with vapor barrier * For concealed piping: 10 mm x 48 kg/m³ insulation with vapor barrier, adhesive, and tape covering * For exposed piping: 20 mm x 48 kg/m³ insulation with vapor barrier and 0.4 mm aluminum cladding. Pipe Diameter sizes (mm) - 12.7","lm",0,2800],
["Mechanical Installation","Supply and install copper pipes, branch pieces, R134a refrigerant charge elbows, tees, and Y-connectors for the VRF air conditioning system as depicted in the drawing. The price should encompass hangers, valves, flexible connections, oil balancing pipes, gauges, insulation, and a collective drainage system to ensure functionality. Insulation: * Type: Closed cell rubber tube insulation with vapor barrier * For concealed piping: 10 mm x 48 kg/m³ insulation with vapor barrier, adhesive, and tape covering * For exposed piping: 20 mm x 48 kg/m³ insulation with vapor barrier and 0.4 mm aluminum cladding. Pipe Diameter sizes (mm) - 15.9","lm",0,3400],
["Mechanical Installation","Supply and install copper pipes, branch pieces, R134a refrigerant charge elbows, tees, and Y-connectors for the VRF air conditioning system as depicted in the drawing. The price should encompass hangers, valves, flexible connections, oil balancing pipes, gauges, insulation, and a collective drainage system to ensure functionality. Insulation: * Type: Closed cell rubber tube insulation with vapor barrier * For concealed piping: 10 mm x 48 kg/m³ insulation with vapor barrier, adhesive, and tape covering * For exposed piping: 20 mm x 48 kg/m³ insulation with vapor barrier and 0.4 mm aluminum cladding. Pipe Diameter sizes (mm) - 19.1","lm",0,3900],
["Mechanical Installation","Supply and install copper pipes, branch pieces, R134a refrigerant charge elbows, tees, and Y-connectors for the VRF air conditioning system as depicted in the drawing. The price should encompass hangers, valves, flexible connections, oil balancing pipes, gauges, insulation, and a collective drainage system to ensure functionality. Insulation: * Type: Closed cell rubber tube insulation with vapor barrier * For concealed piping: 10 mm x 48 kg/m³ insulation with vapor barrier, adhesive, and tape covering * For exposed piping: 20 mm x 48 kg/m³ insulation with vapor barrier and 0.4 mm aluminum cladding. Pipe Diameter sizes (mm) - 22.2","lm",0,5200],
["Mechanical Installation","Supply and install copper pipes, branch pieces, R134a refrigerant charge elbows, tees, and Y-connectors for the VRF air conditioning system as depicted in the drawing. The price should encompass hangers, valves, flexible connections, oil balancing pipes, gauges, insulation, and a collective drainage system to ensure functionality. Insulation: * Type: Closed cell rubber tube insulation with vapor barrier * For concealed piping: 10 mm x 48 kg/m³ insulation with vapor barrier, adhesive, and tape covering * For exposed piping: 20 mm x 48 kg/m³ insulation with vapor barrier and 0.4 mm aluminum cladding. Pipe Diameter sizes (mm) - 28.6","lm",0,6700],
["Mechanical Installation","Supply and install copper pipes, branch pieces, R134a refrigerant charge elbows, tees, and Y-connectors for the VRF air conditioning system as depicted in the drawing. The price should encompass hangers, valves, flexible connections, oil balancing pipes, gauges, insulation, and a collective drainage system to ensure functionality. Insulation: * Type: Closed cell rubber tube insulation with vapor barrier * For concealed piping: 10 mm x 48 kg/m³ insulation with vapor barrier, adhesive, and tape covering * For exposed piping: 20 mm x 48 kg/m³ insulation with vapor barrier and 0.4 mm aluminum cladding. Pipe Diameter sizes (mm) - 34.9","lm",0,9200],
["Mechanical Installation","Supply and install copper pipes, branch pieces, R134a refrigerant charge elbows, tees, and Y-connectors for the VRF air conditioning system as depicted in the drawing. The price should encompass hangers, valves, flexible connections, oil balancing pipes, gauges, insulation, and a collective drainage system to ensure functionality. Insulation: * Type: Closed cell rubber tube insulation with vapor barrier * For concealed piping: 10 mm x 48 kg/m³ insulation with vapor barrier, adhesive, and tape covering * For exposed piping: 20 mm x 48 kg/m³ insulation with vapor barrier and 0.4 mm aluminum cladding. Pipe Diameter sizes (mm) - 41.3","lm",0,14500],
["Mechanical Installation","Supply and install condensate hard PVC pipes with all necessary accessories, including insulation. Pipe specification: VP25 (OD 32, ID 25) The price should encompass the cost of insulation as well.","lm",0,1400],
["Mechanical Installation","Additional refrigerant Type-R410A","kg",0,7000],
["Mechanical Installation","Supply and fix yee joint in suction ,discharge and gas side branches as shown on drawing.","No",0,13400],
["Mechanical Installation","Supply, install, test and commision flow selector switch asper the manufacturer recommendation and shown on the drawing.","No",0,51000],
["Mechanical Installation","design supply and install integrated managenent system for indoor and outdoor units complete with control cable system fire protection.","ls",0,500000],
["Mechanical Installation","design supply and install integrated managenent system for indoor and outdoor units complete with control cable system fire protection.","ls",0,200000],
["Mechanical Installation","design supply and install integrated managenent system for indoor and outdoor units complete with control cable system fire protection.","ls",0,1000000],
["Mechanical Installation","design supply and install integrated managenent system for indoor and outdoor units complete with control cable system fire protection.","ls",0,9000000],
["Mechanical Installation","Exhaust and supply air inlets, along with accessories, including return and supply slotted linear air terminal units, shall be of approved quality. The price will cover dampers, sealings, gaskets, and all necessary accessories and connecting pieces to ensure proper system functionality. Additionally, the price includes the fixing of accessories. - SALD-1 Capacity: liter/sec/m Size: 800x250mm Slot opening: 6 Type: Air Master or equivalent Color: As per the Architect's preference","No",0,36000],
["Mechanical Installation","ii) RALG-1 Capacity: liter/sec/m Slot width: 25mm Slot opening: 6 Length: 1000mm Type: Air Master or equivalent Color: As per the Architect's preference","No",0,44000],
["Mechanical Installation","RALG-1 Capacity: liter/sec/m Size: 800x250mm Slot opening: 6 Type: Air Master or equivalent Color: As per the Architect's preference","No",0,36000],
["Mechanical Installation","ii) RALG-2 (Return/Exhaust) Capacity: liter/sec/m Slot width: 25mm Slot opening: 6 Length: 1000mm Type: Air Master or equivalent Color: As per the Architect's preference","No",0,44000],
["Mechanical Installation","FRESH & EXTRACTION AIR FANS - Fan Capacity * Capacity: Supply air = 320 Liters per second. * External Static Pressure = 240 Pascal.","No",0,290000],
["Mechanical Installation","iii) Supply and install an approved quality washable filter.","No",0,25000],
["Mechanical Installation","iv) Supply and install a fresh air louver with a prefilter, including all connecting pieces and necessary accessories as depicted in the drawing. The color shall match the curtain wall color or be approved by the architects. Size: 400x300mm","No",0,32000],
["Mechanical Installation","Supply and fix a hard-wired manual fan control system. The control unit will be positioned according to the architect's proposal and will include all necessary accessories. The control unit should feature a light signal indicating blue when the fan is operating and red when shut off. Additionally, it should include a fan identification mechanism corresponding to its location in the building.","No",0,129000],
["Mechanical Installation","Fan Capacity * Capacity: Supply air = 500 Liters per second. * External Static Pressure = 250 Pascal.","No",0,395000],
["Mechanical Installation","ii) Supply and install a noise attenuator of approved quality after the fresh air supply fan, following the respective drawing and manufacturer's instructions. Size: 60x400x300mm","No",0,92000],
["Mechanical Installation","iii) Supply and install an approved quality washable filter.","No",0,25000],
["Mechanical Installation","iv) Supply and install a fresh air louver with a prefilter, including all connecting pieces and necessary accessories as shown in the drawing. The color shall match the curtain wall color or be approved by the architects. Size: 500x350mm","No",0,42000],
["Mechanical Installation","Supply and fix a hard-wired manual fan control system. The control unit will be positioned according to the architect's proposal and will include all necessary accessories. The control unit should feature a light signal indicating blue when the fan is operating and red when shut off. Additionally, it should include a fan identification mechanism corresponding to its location in the building.","No",0,129000],
["Mechanical Installation","Fan Capacity * Capacity: Supply air = 925 Liters per second. * External Static Pressure = 330 Pascal.","No",0,395000],
["Mechanical Installation","ii) Supply and install a noise attenuator of approved quality after the fresh air supply fan, following the respective drawing and manufacturer's instructions. Size: 750x500x400mm","No",0,92000],
["Mechanical Installation","iii) Supply and install an approved quality washable filter.","No",0,25000],
["Mechanical Installation","iv) Supply and install a fresh air louver with a prefilter, including all connecting pieces and necessary accessories as shown in the drawing. The color shall match the curtain wall color or be approved by the architects. Size: 700x400mm","No",0,42000],
["Mechanical Installation","Supply and fix a hard-wired manual fan control system. The control unit will be positioned according to the architect's proposal and will include all necessary accessories. The control unit should feature a light signal indicating blue when the fan is operating and red when shut off. Additionally, it should include a fan identification mechanism corresponding to its location in the building.","No",0,129000],
["Mechanical Installation","Fan Capacity * Capacity: Supply air = 960 Liters per second. * External Static Pressure = 330 Pascal.","No",0,395000],
["Mechanical Installation","ii) Supply and install a noise attenuator of approved quality after the fresh air supply fan, following the respective drawing and manufacturer's instructions. Size: 750x500x400mm","No",0,92000],
["Mechanical Installation","iii) Supply and install an approved quality washable filter.","No",0,25000],
["Mechanical Installation","iv) Supply and install a fresh air louver with a prefilter, including all connecting pieces and necessary accessories as shown in the drawing. The color shall match the curtain wall color or be approved by the architects. Size: 700x400mm","No",0,42000],
["Mechanical Installation","Supply and fix a hard-wired manual fan control system. The control unit will be positioned according to the architect's proposal and will include all necessary accessories. The control unit should feature a light signal indicating blue when the fan is operating and red when shut off. Additionally, it should include a fan identification mechanism corresponding to its location in the building.","No",0,129000],
["Mechanical Installation","Provide and install an inline exhaust air duct fan (I-EF-01) with the following specifications: * Capacity: Supply air = 615 Lit./sec. * External Static Pressure = 300 Pa.","No",0,440000],
["Mechanical Installation","ii) Supply and install a noise attenuator of approved quality after the exhaust air fan, as indicated on the respective drawing and following the manufacturer's instructions. Size: 675x450x300mm","No",0,96000],
["Mechanical Installation","iii) Supply and install an approved quality washable filter.","No",0,42000],
["Mechanical Installation","iv) Supply and install an exhaust air louver with prefilter, along with all connecting pieces and necessary accessories, as depicted in the drawing. The color shall match the curtain wall color or be approved by the architects. Size: 500x350mm","No",0,46000],
["Mechanical Installation","Supply and install a hard-wired manual fan control system, complete with all accessories. The control unit will be positioned according to the architect's proposal. The control unit should feature a light signal indicating blue when the fan is operating and red when it's shut off. Additionally, it should include a fan identification mechanism corresponding to its location in the building.","No",0,129000],
["Mechanical Installation","Provide and install an inline exhaust air duct fan (I-EF-02) with the following specifications: * Capacity: Supply air = 775 Lit./sec. * External Static Pressure = 330 Pa.","No",0,495000],
["Mechanical Installation","ii) Supply and install a noise attenuator of approved quality after the exhaust air fan, as indicated on the respective drawing and following the manufacturer's instructions. Size: 675x450x350mm","No",0,96000],
["Mechanical Installation","iii) Supply and install an approved quality washable filter.","No",0,51000],
["Mechanical Installation","iv) Supply and install an exhaust air louver with prefilter, along with all connecting pieces and necessary accessories, as depicted in the drawing. The color shall match the curtain wall color or be approved by the architects. Size: 550x400mm","No",0,52000],
["Mechanical Installation","Supply and install a hard-wired manual fan control system, complete with all accessories. The control unit will be positioned according to the architect's proposal. The control unit should feature a light signal indicating blue when the fan is operating and red when it's shut off. Additionally, it should include a fan identification mechanism corresponding to its location in the building.","No",0,129000],
["Mechanical Installation","VENTILATION DUCTS - Duct longer size up to 350mm: Sheet metal thickness = 0.6mm","m2",0,12100],
["Mechanical Installation","VENTILATION DUCTS - Duct longer size 400mm to 660mm: Sheet metal thickness = 0.7mm","m2",0,13700],
["Mechanical Installation","ii) Insulation: For concealed ducts, use 25mm x 48kg/m³ fiberglass insulation with a thermal conductivity (k) of 0.033 W/mK. Ensure it includes a vapor barrier and adhesive tape covering.","m2",0,1800],
["Mechanical Installation","Circular 100mm","ml",0,2050],
["Mechanical Installation","Circular 150mm","ml",0,3900],
["Mechanical Installation","Circular 200mm","ml",0,4600],
["Mechanical Installation","Circular 250mm","ml",0,5450],
["Mechanical Installation","* For duct size 100 x 100 mm: Volume damper (VD) of mm dimensions","No",0,28700],
["Mechanical Installation","* For duct size 150 x 100 mm: Volume damper (VD) of mm dimensions","No",0,29280],
["Mechanical Installation","* For duct size 150 x 100 mm: Volume damper (VD) of mm dimensions","No",0,29280],
["Mechanical Installation","* For duct size 200 x 125 mm: Volume damper (VD) of mm dimensions","No",0,31000],
["Mechanical Installation","* For duct size 200 x 175 mm: Volume damper (VD) of mm dimensions","No",0,34600],
["Mechanical Installation","* For duct size 200 x 200 mm: Volume damper (VD) of mm dimensions","No",0,36000],
["Mechanical Installation","* For duct size 250 x 175 mm: Volume damper (VD) of mm dimensions","No",0,37000],
["Mechanical Installation","* For duct size 150 x 100 mm: Volume damper (VD) of mm dimensions","No",0,29280],
["Mechanical Installation","* For duct size 150 x 150 mm: Volume damper (VD) of mm dimensions","No",0,31000],
["Mechanical Installation","* For duct size 200 x 175 mm: Volume damper (VD) of mm dimensions","No",0,34600],
["Mechanical Installation","* For duct size 250 x 175 mm: Volume damper (VD) of mm dimensions","No",0,36000],
["Mechanical Installation","* For duct size 250 x 200 mm: Volume damper (VD) of mm dimensions","No",0,37000],
["Mechanical Installation","KEF Hood: * Size: [2.8x1.4] meters * Type: Single canopy","No",0,1600000],
["Mechanical Installation","* Capacity: Extract air = 2400 liters/second * External Static Pressure = 370 Pa","No",0,1400000],
["Mechanical Installation","Kitchen Extract Ducting - 1.5 mm MS sheet of welded construction with 50mm thick wool Insulation, fire rated.","m2",0,17000],
["Mechanical Installation","TEF-2 895 lps 340pa Box","No",0,1100000],
["Mechanical Installation","TEF-3 955 lps 340pa Box","No",0,1150000],
["Mechanical Installation","TEF-4 1180 lps 340pa Box","No",0,1250000],
["Mechanical Installation","TEF-5 1360 lps 340pa Box","No",0,1400000],
["Mechanical Installation","Capacity: Supply air = 240 Lit./sec. External Static pressure = 190pa.","No",0,260000],
["Mechanical Installation","ii) Supply and install exhaust air louvers with prefilter, along with all connecting pieces and necessary accessories as depicted on the drawing. The color shall match the curtain wall color or be approved by the architects. Size: 350x250mm","No",0,28000],
["Mechanical Installation","EXHAUST AIR GRILLs - Supply, install, test, and commission a capacity of 25 to 30 liters per second volume damper (DV) with a diameter of 150mm. The color will be as per the Architect's preference.","No",0,29000],
["Mechanical Installation","ii) Supply, install, test, and commission an exhaust air grille (EG-1) with a capacity of 30 liters per second. The size will be 150x150mm (width x height x depth), and the color will be as per the Architect's preference.","No",0,29000],
["Mechanical Installation","iii) Supply, install, test, and commission an exhaust air grille (EG-3) with a capacity of 70 liters per second. The size will be 200x200mm (width x height x depth), and the color will be as per the Architect's preference.","No",0,37500],
["Mechanical Installation","Supply, fix, test, and commission door grills with double frames. All frame blades will be constructed from high-quality extruded aluminum profiles, providing corrosion resistance and rigidity (/DG/). Coordinate the color and size of the door grills with the architect. * Capacity: Supply air = 120 Lit./sec. * Door grill size: 300x200mm * Color: As per the Architect's preference","No",0,45000],
["Mechanical Installation","Supply, install, and commission split-type close control air conditioning equipment tailored for server rooms. This system includes a scroll compressor, condensing unit, and evaporating unit, along with all necessary accessories such as filters and appropriate humidifiers to ensure completeness. Specifications: * Type: Floor-standing close control unit * Air flow direction: Upward * Cooling capacity: 14.5 kW @ +35°C * Heating capacity: 14.5 kW @ +7°C * Functions: Cooling, heating, humidifying, and dehumidifying * Refrigerant type: R407c Accessories: * Refrigerator lines: Copper pipes for liquid and suction lines, fittings, suction line insulation, glue and tape for insulation joints, rubber-clad pipe clamps, and fixing rods, pipe sleeves. * Drain line: Armored PVC hose, hose connection, pipe sleeve, and pipe clamps. * Outdoor condensing unit cover and support. * PLC (Programmable Logic Controller) with digital display. * Protection facilities: High-pressure/low-pressure cut-out, overload temperature protection. Ensure the system is fully installed, tested, and commissioned to meet the requirements of the server room environment, providing precise temperature and humidity control for optimal performance.","set",0,1000000],
["Mechanical Installation","Supply, install, and commission split-type close control air conditioning equipment tailored for server rooms. This system includes a scroll compressor, condensing unit, and evaporating unit, along with all necessary accessories such as filters and appropriate humidifiers to ensure completeness. Specifications: * Type: Floor-standing close control unit * Air flow direction: Upward * Cooling capacity: 14.5 kW @ +35°C * Heating capacity: 14.5 kW @ +7°C * Functions: Cooling, heating, humidifying, and dehumidifying * Refrigerant type: R407c Accessories: * Refrigerator lines: Copper pipes for liquid and suction lines, fittings, suction line insulation, glue and tape for insulation joints, rubber-clad pipe clamps, and fixing rods, pipe sleeves. * Drain line: Armored PVC hose, hose connection, pipe sleeve, and pipe clamps. * Outdoor condensing unit cover and support. * PLC (Programmable Logic Controller) with digital display. * Protection facilities: High-pressure/low-pressure cut-out, overload temperature protection. Ensure the system is fully installed, tested, and commissioned to meet the requirements of the server room environment, providing precise temperature and humidity control for optimal performance.","set",0,4000000],
["Mechanical Installation","Supply, install, and commission split-type close control air conditioning equipment tailored for server rooms. This system includes a scroll compressor, condensing unit, and evaporating unit, along with all necessary accessories such as filters and appropriate humidifiers to ensure completeness. Specifications: * Type: Floor-standing close control unit * Air flow direction: Upward * Cooling capacity: 14.5 kW @ +35°C * Heating capacity: 14.5 kW @ +7°C * Functions: Cooling, heating, humidifying, and dehumidifying * Refrigerant type: R407c Accessories: * Refrigerator lines: Copper pipes for liquid and suction lines, fittings, suction line insulation, glue and tape for insulation joints, rubber-clad pipe clamps, and fixing rods, pipe sleeves. * Drain line: Armored PVC hose, hose connection, pipe sleeve, and pipe clamps. * Outdoor condensing unit cover and support. * PLC (Programmable Logic Controller) with digital display. * Protection facilities: High-pressure/low-pressure cut-out, overload temperature protection. Ensure the system is fully installed, tested, and commissioned to meet the requirements of the server room environment, providing precise temperature and humidity control for optimal performance.","set",0,8000000]
];


const REGIONS = {
  "Addis Ababa":1.00, "Hawassa":0.94, "Wolaita Sodo":0.90, "Areka":0.88, "Other Ethiopia":1.00
};

function toActivityRecords(list){
  return list.map((a,i)=>({id:uuid(),category:a[0],description:a[1],unit:a[2],quantity:a[3],rate:a[4],active:true,sort:i}));
}
function freshDB(){
  return {
    settings:{
      exportFeeETB:Number(process.env.EXPORT_FEE_ETB||200),
      telebirrRecipient:process.env.TELEBIRR_RECIPIENT||"+251955325855",
      vatRate:Number(process.env.VAT_RATE||0.15),
      smsWebhookSecret:process.env.TELEBIRR_SMS_WEBHOOK_SECRET||uuid()
    },
    users:[],
    activities:toActivityRecords(FULL_ACTIVITIES),
    templates:{
      quick:{name:"Quick Villa Estimate (33 items)",items:QUICK_ACTIVITIES},
      full:{name:"Full Professional BOQ (419 items)",items:FULL_ACTIVITIES}
    },
    projects:[],
    payments:[],
    smsLog:[],
    passwordResetRequests:[]
  };
}
function loadDB(){
  fs.mkdirSync(DATA_DIR,{recursive:true});
  if(!fs.existsSync(DB_FILE)){
    const db=freshDB();
    const email=process.env.ADMIN_EMAIL||"admin@barshe.local";
    const password=process.env.ADMIN_PASSWORD||"ChangeMe123!";
    db.users.push({id:uuid(),name:"Barshe Administrator",email:email.toLowerCase(),phone:"",passwordHash:bcrypt.hashSync(password,12),role:"admin",active:true,createdAt:new Date().toISOString()});
    fs.writeFileSync(DB_FILE,JSON.stringify(db,null,2));
    return db;
  }
  const db=JSON.parse(fs.readFileSync(DB_FILE,"utf8"));
  if(!db.smsLog) db.smsLog=[];
  if(!db.passwordResetRequests) db.passwordResetRequests=[];
  if(!db.settings.smsWebhookSecret) db.settings.smsWebhookSecret=process.env.TELEBIRR_SMS_WEBHOOK_SECRET||uuid();
  if(!db.templates) db.templates={quick:{name:"Quick Villa Estimate (33 items)",items:QUICK_ACTIVITIES},full:{name:"Full Professional BOQ (419 items)",items:FULL_ACTIVITIES}};
  // On persistent disks, the admin account can outlive many deploys. Always
  // re-sync it to whatever ADMIN_EMAIL / ADMIN_PASSWORD are currently set to,
  // so changing them in the hosting dashboard actually takes effect. This
  // never touches clients, projects, or payments.
  const envEmail=(process.env.ADMIN_EMAIL||"").toLowerCase();
  const envPassword=process.env.ADMIN_PASSWORD;
  let admin=db.users.find(u=>u.role==="admin");
  if(admin){
    if(envEmail) admin.email=envEmail;
    if(envPassword) admin.passwordHash=bcrypt.hashSync(envPassword,12);
    admin.active=true;
  } else {
    db.users.push({id:uuid(),name:"Barshe Administrator",email:envEmail||"admin@barshe.local",phone:"",passwordHash:bcrypt.hashSync(envPassword||"ChangeMe123!",12),role:"admin",active:true,createdAt:new Date().toISOString()});
  }
  fs.writeFileSync(DB_FILE,JSON.stringify(db,null,2));
  return db;
}
let db=loadDB();
// Atomic, crash-safe save: write to a temp file then rename over the real one,
// so a crash or power loss mid-write can never leave a half-written,
// corrupted db.json. Node's request handling is single-threaded and this
// write is synchronous, so concurrent requests can't interleave writes either.
function saveDB(){
  const tmp=DB_FILE+".tmp";
  fs.writeFileSync(tmp,JSON.stringify(db,null,2));
  fs.renameSync(tmp,DB_FILE);
}
function publicUser(u){return {id:u.id,name:u.name,email:u.email,phone:u.phone,role:u.role,active:u.active};}
function sign(u){return jwt.sign({id:u.id,role:u.role},JWT_SECRET,{expiresIn:"8h"});}
function auth(req,res,next){
  const h=req.headers.authorization||"";
  if(!h.startsWith("Bearer ")) return res.status(401).json({error:"Authentication required"});
  try{
    const p=jwt.verify(h.slice(7),JWT_SECRET);
    const u=db.users.find(x=>x.id===p.id && x.active);
    if(!u) return res.status(401).json({error:"Account unavailable"});
    req.user=u; next();
  }catch(e){return res.status(401).json({error:"Invalid or expired session"});}
}
function adminOnly(req,res,next){ if(req.user.role!=="admin") return res.status(403).json({error:"Admin access only"}); next(); }
function clientOnly(req,res,next){ if(req.user.role!=="client") return res.status(403).json({error:"Client access only"}); next(); }
// Parses the standard telebirr "received" SMS, e.g.:
// "Dear Elsaye, You have received ETB 2,200.00 by transaction number DHH5V9YXGR
//  on 2026-08-17 20:58:12 from Commercial Bank of Ethiopia to your telebirr
//  Account 251955325855 - Elsaye Birehanu Bassa. Your current balance is ETB 2,211.70."
function parseTelebirrSms(text){
  if(!text||typeof text!=="string") return null;
  const m=text.match(/received\s+ETB\s*([\d,]+\.\d{2})\s+by transaction number\s+([A-Za-z0-9]+)\s+on\s+(\d{4}-\d{2}-\d{2}\s+\d{2}:\d{2}:\d{2})/i);
  if(!m) return null;
  return {
    amount:Number(m[1].replace(/,/g,"")),
    transactionNumber:m[2].trim().toUpperCase(),
    date:m[3]
  };
}
function tryAutoApprove(transactionNumber,amount){
  const code=String(transactionNumber||"").trim().toUpperCase();
  const p=db.payments.find(x=>x.status==="pending"&&String(x.transactionCode||"").trim().toUpperCase()===code);
  if(!p) return null;
  if(Math.abs(Number(amount)-Number(p.amount))>0.5) return {matched:false,reason:"amount_mismatch",paymentId:p.id};
  p.status="approved";p.reviewedAt=new Date().toISOString();p.reviewedBy="auto-sms";p.autoApproved=true;
  saveDB();
  return {matched:true,paymentId:p.id};
}
function calc(activities,vatRate){
  const rate=vatRate!==undefined?vatRate:db.settings.vatRate;
  const rows=activities.map((a,i)=>({...a,amount:(Number(a.quantity)||0)*(Number(a.rate)||0),no:i+1}));
  const subtotal=rows.reduce((s,r)=>s+r.amount,0);
  const vat=subtotal*rate;
  return {rows,subtotal,vat,total:subtotal+vat};
}

app.get("/api/config",(req,res)=>res.json({exportFeeETB:db.settings.exportFeeETB,telebirrRecipient:db.settings.telebirrRecipient,vatRate:db.settings.vatRate,currency:"ETB"}));
app.get("/api/admin/security-status",auth,adminOnly,(req,res)=>res.json({
  usingDefaultAdminPassword:USING_DEFAULT_ADMIN_PASSWORD,
  usingGeneratedJwtSecret:!process.env.JWT_SECRET
}));
app.post("/api/register",(req,res)=>{
  const {name,email,password,phone=""}=req.body||{};
  if(!name||!email||!password) return res.status(400).json({error:"Name, email and password are required"});
  const cleanName=String(name).trim();
  if(cleanName.length<2||cleanName.length>100) return res.status(400).json({error:"Name must be between 2 and 100 characters"});
  if(!EMAIL_RE.test(String(email).trim())) return res.status(400).json({error:"Please enter a valid email address"});
  if(phone && !PHONE_RE.test(String(phone).trim())) return res.status(400).json({error:"Please enter a valid phone number"});
  if(password.length<8) return res.status(400).json({error:"Password must be at least 8 characters"});
  const exists=db.users.find(u=>u.email.toLowerCase()===String(email).toLowerCase());
  if(exists) return res.status(409).json({error:"Email already registered"});
  const u={id:uuid(),name:cleanName,email:String(email).trim().toLowerCase(),phone:String(phone).trim(),passwordHash:bcrypt.hashSync(password,12),role:"client",active:true,createdAt:new Date().toISOString()};
  db.users.push(u); saveDB();
  res.json({token:sign(u),user:publicUser(u)});
});
function login(req,res,forcedRole){
  const {email,password}=req.body||{};
  const u=db.users.find(x=>x.email===String(email||"").toLowerCase());
  if(!u||!u.active||u.role!==forcedRole||!bcrypt.compareSync(password||"",u.passwordHash)) return res.status(401).json({error:"Invalid credentials"});
  res.json({token:sign(u),user:publicUser(u)});
}
app.post("/api/login", (req,res)=>login(req,res,"client"));
app.post("/api/admin/login",(req,res)=>login(req,res,"admin"));
app.get("/api/me",auth,(req,res)=>res.json(publicUser(req.user)));

// Self-service "forgot password". No SMTP/SMS provider is wired into this
// project, so we can't email a reset link. Instead: if the email matches a
// registered client, we log a reset request for an admin to action from the
// Admin dashboard (Clients > existing "Reset password" tool). The response
// is identical either way so this endpoint can't be used to find out which
// emails are registered.
app.post("/api/forgot-password",(req,res)=>{
  const email=String((req.body||{}).email||"").trim().toLowerCase();
  const generic={message:"If that email is registered, our admin team has been notified and will reach out to help you reset your password."};
  if(!EMAIL_RE.test(email)) return res.json(generic);
  const u=db.users.find(x=>x.email===email && x.role==="client" && x.active);
  if(u){
    const recent=db.passwordResetRequests.find(r=>r.userId===u.id && !r.resolved);
    if(!recent){
      db.passwordResetRequests.push({id:uuid(),userId:u.id,email:u.email,createdAt:new Date().toISOString(),resolved:false});
      saveDB();
    }
  }
  res.json(generic);
});
app.get("/api/admin/password-reset-requests",auth,adminOnly,(req,res)=>{
  res.json(db.passwordResetRequests.filter(r=>!r.resolved).map(r=>{
    const u=db.users.find(x=>x.id===r.userId);
    return {id:r.id,email:r.email,createdAt:r.createdAt,userId:r.userId,userActive:!!(u&&u.active)};
  }).sort((a,b)=>b.createdAt.localeCompare(a.createdAt)));
});
app.put("/api/admin/password-reset-requests/:id/resolve",auth,adminOnly,(req,res)=>{
  const r=db.passwordResetRequests.find(x=>x.id===req.params.id);
  if(!r) return res.status(404).json({error:"Request not found"});
  r.resolved=true;r.resolvedAt=new Date().toISOString();
  saveDB();
  res.json({ok:true});
});

app.get("/api/activities",auth,(req,res)=>{
  res.json(db.activities.filter(a=>a.active).sort((a,b)=>a.sort-b.sort));
});
app.get("/api/templates",auth,clientOnly,(req,res)=>{
  res.json(Object.entries(db.templates).map(([key,t])=>({key,name:t.name,count:t.items.length})));
});
app.get("/api/templates/:key",auth,clientOnly,(req,res)=>{
  const t=db.templates[req.params.key];
  if(!t)return res.status(404).json({error:"Template not found"});
  res.json({key:req.params.key,name:t.name,items:t.items.map(a=>({category:a[0],description:a[1],unit:a[2],quantity:a[3],rate:a[4]}))});
});
function sanitizeProjectPayload(payload){
  const out={...payload};
  const strFields=["name","client","city","buildingUse","subLocation"];
  strFields.forEach(f=>{ if(out[f]!==undefined) out[f]=String(out[f]).trim().slice(0,200); });
  const numFields=["floorArea","floors","basements","height"];
  numFields.forEach(f=>{ if(out[f]!==undefined){ const n=Number(out[f]); out[f]=Number.isFinite(n)?n:0; } });
  if(Array.isArray(out.activities)){
    out.activities=out.activities.slice(0,2000).map(a=>({
      category:String(a.category||"Other").trim().slice(0,100),
      description:String(a.description||"").trim().slice(0,2000),
      unit:String(a.unit||"").trim().slice(0,20),
      quantity:Number.isFinite(Number(a.quantity))?Number(a.quantity):0,
      rate:Number.isFinite(Number(a.rate))?Number(a.rate):0
    }));
  }
  return out;
}
app.get("/api/projects",auth,clientOnly,(req,res)=>{
  res.json(db.projects.filter(p=>p.userId===req.user.id).sort((a,b)=>b.updatedAt.localeCompare(a.updatedAt)));
});
app.post("/api/projects",auth,clientOnly,(req,res)=>{
  const {id,templateKey,...rawPayload}=req.body||{};
  const payload=sanitizeProjectPayload(rawPayload);
  if(!payload.activities && templateKey && db.templates[templateKey]){
    payload.activities=db.templates[templateKey].items.map(a=>({category:a[0],description:a[1],unit:a[2],quantity:a[3],rate:a[4]}));
  }
  const now=new Date().toISOString();
  let p=id && db.projects.find(x=>x.id===id && x.userId===req.user.id);
  if(p){Object.assign(p,payload,{updatedAt:now});}
  else {p={id:uuid(),userId:req.user.id,...payload,updatedAt:now,createdAt:now};db.projects.push(p);}
  saveDB(); res.json(p);
});
app.post("/api/projects/:id/clone",auth,clientOnly,(req,res)=>{
  const src=db.projects.find(p=>p.id===req.params.id&&p.userId===req.user.id);
  if(!src)return res.status(404).json({error:"Project not found"});
  const now=new Date().toISOString();
  const clone={...src,id:uuid(),name:`${src.name||"Untitled"} (Copy)`,createdAt:now,updatedAt:now};
  db.projects.push(clone);saveDB();
  res.json(clone);
});
app.get("/api/project/:id",auth,clientOnly,(req,res)=>{
  const p=db.projects.find(x=>x.id===req.params.id&&x.userId===req.user.id);
  if(!p)return res.status(404).json({error:"Project not found"});res.json(p);
});

app.post("/api/payments",auth,clientOnly,(req,res)=>{
  const {projectId,transactionCode,amount}=req.body||{};
  const fee=db.settings.exportFeeETB;
  if(!transactionCode) return res.status(400).json({error:"TeleBirr transaction code is required"});
  if(Number(amount)!==fee) return res.status(400).json({error:`Payment amount must be ${fee} ETB`});
  const project=db.projects.find(p=>p.id===projectId&&p.userId===req.user.id);
  if(!project)return res.status(404).json({error:"Project not found"});
  // Only short-circuit if there's an approved payment that still has an
  // unused download left. Once both Excel and PDF have been downloaded (or
  // if none exist yet), a fresh payment is required and gets created below.
  const existing=db.payments.find(p=>p.projectId===projectId&&p.userId===req.user.id&&p.status==="approved"&&(!p.excelDownloaded||!p.pdfDownloaded));
  if(existing)return res.json(existing);
  const payment={id:uuid(),projectId,userId:req.user.id,amount:fee,transactionCode:String(transactionCode).trim(),recipient:db.settings.telebirrRecipient,status:"pending",createdAt:new Date().toISOString(),reviewedAt:null};
  db.payments.push(payment);
  // Check if a matching SMS already arrived before the client submitted this code.
  const code=payment.transactionCode.toUpperCase();
  const priorSms=db.smsLog.find(s=>!s.matchedPaymentId&&s.transactionNumber===code&&Math.abs(s.amount-fee)<=0.5);
  if(priorSms){
    payment.status="approved";payment.reviewedAt=new Date().toISOString();payment.reviewedBy="auto-sms";payment.autoApproved=true;
    priorSms.matchedPaymentId=payment.id;
  }
  saveDB();res.json(payment);
});

// Webhook target for an SMS-forwarding app on the phone that receives telebirr
// payment SMS. The secret is part of the URL path so it's easy to paste into
// a forwarding app's "webhook URL" field. See /api/admin/webhook-info.
app.post("/api/webhooks/telebirr-sms/:secret",(req,res)=>{
  if(req.params.secret!==db.settings.smsWebhookSecret) return res.status(401).json({error:"Invalid webhook secret"});
  const raw=typeof req.body==="string"?req.body:(req.body&&req.body.message)||"";
  const parsed=parseTelebirrSms(raw);
  const entry={id:uuid(),receivedAt:new Date().toISOString(),rawText:String(raw).slice(0,1000),parsed:!!parsed,transactionNumber:parsed?parsed.transactionNumber:null,amount:parsed?parsed.amount:null,matchedPaymentId:null};
  if(parsed){
    const result=tryAutoApprove(parsed.transactionNumber,parsed.amount);
    if(result&&result.matched) entry.matchedPaymentId=result.paymentId;
  }
  db.smsLog.unshift(entry);
  if(db.smsLog.length>500) db.smsLog.length=500;
  saveDB();
  res.json({ok:true,parsed:!!parsed,autoApproved:!!entry.matchedPaymentId});
});
app.get("/api/admin/webhook-info",auth,adminOnly,(req,res)=>{
  const host=req.get("host");
  res.json({
    webhookUrl:`${req.protocol}://${host}/api/webhooks/telebirr-sms/${db.settings.smsWebhookSecret}`,
    secret:db.settings.smsWebhookSecret
  });
});
app.put("/api/admin/webhook-secret",auth,adminOnly,(req,res)=>{
  db.settings.smsWebhookSecret=uuid();saveDB();
  res.json({secret:db.settings.smsWebhookSecret});
});
app.get("/api/admin/sms-log",auth,adminOnly,(req,res)=>{
  res.json(db.smsLog.slice(0,100));
});
app.get("/api/payments/:projectId",auth,clientOnly,(req,res)=>{
  const p=db.payments.filter(x=>x.projectId===req.params.projectId&&x.userId===req.user.id).sort((a,b)=>b.createdAt.localeCompare(a.createdAt))[0];
  res.json(p||null);
});

app.get("/api/admin/stats",auth,adminOnly,(req,res)=>res.json({
  clients:db.users.filter(u=>u.role==="client").length,
  projects:db.projects.length,
  pendingPayments:db.payments.filter(p=>p.status==="pending").length,
  approvedPayments:db.payments.filter(p=>p.status==="approved").length
}));
app.get("/api/admin/users",auth,adminOnly,(req,res)=>res.json(db.users.filter(u=>u.role==="client").map(publicUser)));
app.get("/api/admin/payments",auth,adminOnly,(req,res)=>res.json(db.payments.map(p=>({...p,user:publicUser(db.users.find(u=>u.id===p.userId)||{id:"",name:"Unknown",email:"",phone:"",role:"client",active:false})})).sort((a,b)=>b.createdAt.localeCompare(a.createdAt))));
app.get("/api/admin/activities",auth,adminOnly,(req,res)=>res.json(db.activities.sort((a,b)=>a.sort-b.sort)));
app.put("/api/admin/activities/:id",auth,adminOnly,(req,res)=>{
  const a=db.activities.find(x=>x.id===req.params.id);
  if(!a)return res.status(404).json({error:"Activity not found"});
  const {category,description,unit,quantity,rate,active}=req.body||{};
  Object.assign(a,{category,description,unit,quantity:Number(quantity),rate:Number(rate),active:Boolean(active)});
  saveDB();res.json(a);
});
app.post("/api/admin/activities",auth,adminOnly,(req,res)=>{
  const {category="Other",description="New activity",unit="LS",quantity=1,rate=0}=req.body||{};
  const a={id:uuid(),category,description,unit,quantity:Number(quantity),rate:Number(rate),active:true,sort:db.activities.length};
  db.activities.push(a);saveDB();res.json(a);
});
app.delete("/api/admin/activities/:id",auth,adminOnly,(req,res)=>{
  const a=db.activities.find(x=>x.id===req.params.id);if(!a)return res.status(404).json({error:"Not found"});
  a.active=false;saveDB();res.json({ok:true});
});
app.put("/api/admin/settings",auth,adminOnly,(req,res)=>{
  const {exportFeeETB,telebirrRecipient,vatRate}=req.body||{};
  if(exportFeeETB!==undefined)db.settings.exportFeeETB=Number(exportFeeETB);
  if(telebirrRecipient!==undefined)db.settings.telebirrRecipient=String(telebirrRecipient);
  if(vatRate!==undefined)db.settings.vatRate=Number(vatRate);
  saveDB();res.json(db.settings);
});
app.put("/api/admin/payments/:id",auth,adminOnly,(req,res)=>{
  const p=db.payments.find(x=>x.id===req.params.id);if(!p)return res.status(404).json({error:"Payment not found"});
  const status=req.body.status;
  if(!["approved","rejected"].includes(status))return res.status(400).json({error:"Status must be approved or rejected"});
  p.status=status;p.reviewedAt=new Date().toISOString();p.reviewedBy=req.user.id;saveDB();res.json(p);
});
// Lets an admin correct the amount owed on a payment a client hasn't paid yet
// (e.g. the fee changed globally after the client had already opened the
// payment popup at the old price). Only pending payments can be adjusted —
// once approved, the amount is locked in.
app.put("/api/admin/payments/:id/amount",auth,adminOnly,(req,res)=>{
  const p=db.payments.find(x=>x.id===req.params.id);if(!p)return res.status(404).json({error:"Payment not found"});
  if(p.status!=="pending")return res.status(400).json({error:"Only pending payments can have their amount adjusted"});
  const amount=Number(req.body.amount);
  if(!Number.isFinite(amount)||amount<=0)return res.status(400).json({error:"Invalid amount"});
  p.amount=amount;saveDB();res.json(p);
});
app.put("/api/admin/users/:id/reset-password",auth,adminOnly,(req,res)=>{
  const u=db.users.find(x=>x.id===req.params.id&&x.role==="client");
  if(!u)return res.status(404).json({error:"Client not found"});
  const {newPassword}=req.body||{};
  if(!newPassword||newPassword.length<8)return res.status(400).json({error:"New password must be at least 8 characters"});
  u.passwordHash=bcrypt.hashSync(newPassword,12);saveDB();
  res.json({ok:true});
});

function userActivities(project){
  const custom=Array.isArray(project.activities)?project.activities:db.activities.filter(a=>a.active).map(a=>({category:a.category,description:a.description,unit:a.unit,quantity:a.quantity,rate:a.rate}));
  return custom;
}
function authorizedProject(req,id){
  return db.projects.find(p=>p.id===id && (req.user.role==="admin" || p.userId===req.user.id));
}
// Returns the most recent APPROVED payment for a project, or null. Each
// approved payment grants exactly one Excel download and one PDF download
// (tracked on the payment record itself) — after both are used, a new
// payment is required. This matches a one-time-fee-per-download pricing
// model rather than unlimited re-exports from a single payment.
function latestApprovedPayment(project){
  return db.payments
    .filter(p=>p.projectId===project.id&&p.userId===project.userId&&p.status==="approved")
    .sort((a,b)=>b.reviewedAt.localeCompare(a.reviewedAt))[0]||null;
}
function exportAllowed(project){
  return !!latestApprovedPayment(project);
}
// Groups calculated rows by category, in first-seen order, with a per-category
// subtotal — mirrors the client's official BOQ template (Summary + BOQ sheets,
// category banners, "SUB TOTAL CARRIED TO SUMMARY" rows).
function groupByCategory(rows){
  const order=[];const map={};
  rows.forEach(r=>{
    const key=r.category||"Other";
    if(!map[key]){map[key]=[];order.push(key)}
    map[key].push(r);
  });
  return order.map(cat=>({category:cat,items:map[cat],subtotal:map[cat].reduce((s,x)=>s+x.amount,0)}));
}

app.get("/api/export/excel/:projectId",auth,clientOnly,async(req,res)=>{
  const p=authorizedProject(req,req.params.projectId);
  if(!p)return res.status(404).json({error:"Project not found"});
  const payment=latestApprovedPayment(p);
  if(!payment)return res.status(402).json({error:"Approved TeleBirr payment required"});
  if(payment.excelDownloaded)return res.status(403).json({error:"This payment's Excel export has already been used. Submit a new payment for another download."});
  const acts=userActivities(p), c=calc(acts), groups=groupByCategory(c.rows);
  const wb=new ExcelJS.Workbook();
  wb.creator="Barshe Cost Estimator";wb.created=new Date();

  const sum=wb.addWorksheet("Summary");
  sum.mergeCells("B2:H2");sum.getCell("B2").value=`Project Name: ${p.name||""}`;
  sum.mergeCells("B3:H3");sum.getCell("B3").value=`Client : ${p.client||""}`;
  sum.mergeCells("B4:H4");sum.getCell("B4").value=`Location: ${p.city||""}`;
  sum.mergeCells("B5:H5");sum.getCell("B5").value="Prepared By: Barshe Cost Estimator";
  sum.mergeCells("B6:H6");sum.getCell("B6").value="Summary";sum.getCell("B6").font={bold:true,size:13};
  let r=7;
  groups.forEach((g,i)=>{
    sum.getCell(`B${r}`).value=i+1;
    sum.mergeCells(`C${r}:G${r}`);sum.getCell(`C${r}`).value=g.category;
    sum.getCell(`H${r}`).value=g.subtotal;sum.getCell(`H${r}`).numFmt="#,##0.00";
    r++;
  });
  sum.mergeCells(`C${r}:G${r}`);sum.getCell(`C${r}`).value="Total";sum.getCell(`C${r}`).font={bold:true};
  sum.getCell(`H${r}`).value=c.subtotal;sum.getCell(`H${r}`).numFmt="#,##0.00";sum.getCell(`H${r}`).font={bold:true};
  const totalRow=r;r++;
  sum.mergeCells(`C${r}:G${r}`);sum.getCell(`C${r}`).value=`VAT(${(db.settings.vatRate*100).toFixed(0)}%)`;sum.getCell(`C${r}`).font={bold:true};
  sum.getCell(`H${r}`).value={formula:`H${totalRow}*${db.settings.vatRate}`};sum.getCell(`H${r}`).numFmt="#,##0.00";sum.getCell(`H${r}`).font={bold:true};
  const vatRow=r;r++;
  sum.mergeCells(`C${r}:G${r}`);sum.getCell(`C${r}`).value="Grand Total";sum.getCell(`C${r}`).font={bold:true};
  sum.getCell(`H${r}`).value={formula:`H${totalRow}+H${vatRow}`};sum.getCell(`H${r}`).numFmt="#,##0.00";sum.getCell(`H${r}`).font={bold:true};
  sum.columns=[{width:4.7},{width:13.5},{width:13.5},{width:10},{width:10},{width:10},{width:10},{width:19}];

  const boq=wb.addWorksheet("BOQ",{views:[{state:"frozen",ySplit:1}]});
  boq.getCell("A1").value="Item";boq.getCell("B1").value="Description";boq.getCell("C1").value="Unit";boq.getCell("D1").value="Quantity";boq.getCell("E1").value="Price";boq.getCell("F1").value="Amount";
  ["A1","B1","C1","D1","E1","F1"].forEach(k=>{
    const cell=boq.getCell(k);
    cell.font={bold:true,size:10,color:{argb:"FFFFFFFF"}};
    cell.alignment={vertical:"middle",wrapText:true};
    cell.fill={type:"pattern",pattern:"solid",fgColor:{argb:"FF15263A"}};
    cell.border={bottom:{style:"medium"}};
  });
  boq.getRow(1).height=20;
  // Wrap long activity descriptions across multiple lines. Row height is
  // intentionally left unset (not manually estimated) so Excel calculates
  // the correct height itself when the file is opened — matching how your
  // own Template-BOQ.xlsx behaves. Manually estimating height from a
  // character count is unreliable (variable-width fonts, word wrapping) and
  // was clipping longer descriptions.
  const DESC_COL_WIDTH=60;
  let br=2;
  groups.forEach((g,gi)=>{
    boq.mergeCells(`B${br}:F${br}`);
    const catCell=boq.getCell(`B${br}`);
    catCell.value=`${String.fromCharCode(65+(gi%26))}. ${g.category.toUpperCase()}`;
    catCell.font={bold:true,size:12,color:{argb:"FF0F766E"}};
    catCell.fill={type:"pattern",pattern:"solid",fgColor:{argb:"FFE8F4F2"}};
    boq.getRow(br).height=22;
    br++;
    g.items.forEach((it,ii)=>{
      const isAlt=ii%2===1;
      boq.getCell(`A${br}`).value=`${gi+1}.${ii+1}`;
      boq.getCell(`B${br}`).value=it.description;
      boq.getCell(`C${br}`).value=it.unit;
      boq.getCell(`D${br}`).value=it.quantity;
      boq.getCell(`E${br}`).value=it.rate;boq.getCell(`E${br}`).numFmt="#,##0.00";
      boq.getCell(`F${br}`).value=it.amount;boq.getCell(`F${br}`).numFmt="#,##0.00";
      ["A","B","C","D","E","F"].forEach(col=>{
        const cell=boq.getCell(`${col}${br}`);
        cell.alignment={vertical:"top",wrapText:true,horizontal:col==="B"?"left":(col==="A"||col==="C")?"center":"right"};
        cell.border={bottom:{style:"hair",color:{argb:"FFE1E7EC"}}};
        if(isAlt) cell.fill={type:"pattern",pattern:"solid",fgColor:{argb:"FFFAFBFC"}};
      });
      br++;
    });
    boq.mergeCells(`B${br}:E${br}`);
    const subCell=boq.getCell(`B${br}`);
    subCell.value="SUB TOTAL CARRIED TO SUMMARY";subCell.font={bold:true,italic:true};
    subCell.border={top:{style:"thin"}};
    const subAmt=boq.getCell(`F${br}`);
    subAmt.value=g.subtotal;subAmt.numFmt="#,##0.00";subAmt.font={bold:true};subAmt.border={top:{style:"thin"}};
    boq.getRow(br).height=17;
    br++;
  });
  boq.mergeCells(`B${br}:E${br}`);boq.getCell(`B${br}`).value="TOTAL";boq.getCell(`B${br}`).font={bold:true};
  boq.getCell(`F${br}`).value=c.subtotal;boq.getCell(`F${br}`).numFmt="#,##0.00";boq.getCell(`F${br}`).font={bold:true};br++;
  boq.mergeCells(`B${br}:E${br}`);boq.getCell(`B${br}`).value=`VAT(${(db.settings.vatRate*100).toFixed(0)}%)`;boq.getCell(`B${br}`).font={bold:true};
  boq.getCell(`F${br}`).value=c.vat;boq.getCell(`F${br}`).numFmt="#,##0.00";boq.getCell(`F${br}`).font={bold:true};br++;
  boq.mergeCells(`B${br}:E${br}`);boq.getCell(`B${br}`).value="GRAND TOTAL";boq.getCell(`B${br}`).font={bold:true,size:12};
  boq.getCell(`F${br}`).value=c.total;boq.getCell(`F${br}`).numFmt="#,##0.00";boq.getCell(`F${br}`).font={bold:true,size:12};
  boq.getCell(`B${br}`).fill={type:"pattern",pattern:"solid",fgColor:{argb:"FFFFF5D9"}};
  boq.getCell(`F${br}`).fill={type:"pattern",pattern:"solid",fgColor:{argb:"FFFFF5D9"}};
  boq.columns=[{width:9},{width:DESC_COL_WIDTH},{width:8},{width:11},{width:14},{width:14}];

  res.setHeader("Content-Type","application/vnd.openxmlformats-officedocument.spreadsheetml.sheet");
  res.setHeader("Content-Disposition",`attachment; filename="${safe(p.name||"Barshe_BOQ")}.xlsx"`);
  await wb.xlsx.write(res);res.end();
  payment.excelDownloaded=true;saveDB();
});
app.get("/api/export/pdf/:projectId",auth,clientOnly,(req,res)=>{
  const p=authorizedProject(req,req.params.projectId);
  if(!p)return res.status(404).json({error:"Project not found"});
  const payment=latestApprovedPayment(p);
  if(!payment)return res.status(402).json({error:"Approved TeleBirr payment required"});
  if(payment.pdfDownloaded)return res.status(403).json({error:"This payment's PDF export has already been used. Submit a new payment for another download."});
  const c=calc(userActivities(p)),groups=groupByCategory(c.rows),doc=new PDFDocument({margin:36,size:"A4"});
  res.setHeader("Content-Type","application/pdf");res.setHeader("Content-Disposition",`attachment; filename="${safe(p.name||"Barshe_BOQ")}.pdf"`);
  doc.pipe(res);
  const fmt=n=>Number(n||0).toLocaleString("en-US",{minimumFractionDigits:2,maximumFractionDigits:2});
  doc.fontSize(16).font("Helvetica-Bold").text("SUMMARY");doc.moveDown(0.3);
  doc.fontSize(10).font("Helvetica");
  doc.text(`Project Name: ${p.name||""}`);
  doc.text(`Client : ${p.client||""}`);
  doc.text(`Location: ${p.city||""}`);
  doc.text(`Prepared By: Barshe Cost Estimator`);
  doc.moveDown(0.8);
  const sCols=[50,320,470];
  groups.forEach((g,i)=>{
    doc.font("Helvetica").text(String(i+1),sCols[0],doc.y,{continued:false});
    const y0=doc.y-12;
    doc.text(g.category,sCols[1]-260,y0,{width:250});
    doc.text(`ETB ${fmt(g.subtotal)}`,sCols[2],y0,{width:100,align:"right"});
  });
  doc.moveDown(0.5);doc.font("Helvetica-Bold");
  doc.text(`Total: ETB ${fmt(c.subtotal)}`,{align:"right"});
  doc.text(`VAT(${(db.settings.vatRate*100).toFixed(0)}%): ETB ${fmt(c.vat)}`,{align:"right"});
  doc.fontSize(12).text(`Grand Total: ETB ${fmt(c.total)}`,{align:"right"});

  // ---------- Detailed BOQ table ----------
  // Columns match the sheet layout requested: Category | Activity | Unit | Qty | Rate ETB | Amount ETB.
  // Row height is computed from the actual wrapped text height (no more ellipsis truncation),
  // so long activity descriptions are always shown in full instead of being cut off.
  doc.addPage({size:"A4",layout:"landscape",margin:36});
  const pageLeft=36;
  const pageW=doc.page.width-72; // minus left+right margins
  const colFrac={category:0.15,activity:0.41,unit:0.06,qty:0.10,rate:0.13,amount:0.15};
  const colKeys=Object.keys(colFrac);
  const cols=[];let cx=pageLeft;
  colKeys.forEach(k=>{cols.push(cx);cx+=pageW*colFrac[k];});
  const cellPad=5;
  const widths=colKeys.map(k=>pageW*colFrac[k]-cellPad*2);
  const heads=["Category","Activity","Unit","Qty","Rate ETB","Amount ETB"];
  const rightAlign=[false,false,false,true,true,true];
  const headerH=22, rowPadY=5, minLineH=11, bottomLimit=doc.page.height-56;
  let y=40;
  function drawTableHeader(){
    doc.rect(pageLeft,y,pageW,headerH).fill("#0f766e");
    doc.fillColor("#ffffff").font("Helvetica-Bold").fontSize(9);
    heads.forEach((h,i)=>doc.text(h,cols[i]+cellPad,y+7,{width:widths[i],align:rightAlign[i]?"right":"left"}));
    doc.fillColor("#172235");
    y+=headerH;
  }
  function ensureSpace(h){
    if(y+h>bottomLimit){doc.addPage({size:"A4",layout:"landscape",margin:36});y=40;drawTableHeader();}
  }
  drawTableHeader();
  let zebra=0;
  groups.forEach(g=>{
    g.items.forEach((it,ii)=>{
      const catText=g.category;
      const actText=it.description; // full text, no truncation
      doc.font("Helvetica").fontSize(9);
      const catH=doc.heightOfString(catText,{width:widths[0]});
      const actH=doc.heightOfString(actText,{width:widths[1]});
      const rowH=Math.max(catH,actH,minLineH)+rowPadY*2;
      ensureSpace(rowH);
      if(zebra%2===1){doc.rect(pageLeft,y,pageW,rowH).fill("#f5f8fa");}
      zebra++;
      const vals=[catText,actText,it.unit,String(it.quantity),fmt(it.rate),fmt(it.amount)];
      doc.font("Helvetica").fontSize(9).fillColor("#172235");
      vals.forEach((v,i)=>doc.text(v,cols[i]+cellPad,y+rowPadY,{width:widths[i],align:rightAlign[i]?"right":"left"}));
      doc.moveTo(pageLeft,y+rowH).lineTo(pageLeft+pageW,y+rowH).strokeColor("#e1e7ec").lineWidth(0.5).stroke();
      y+=rowH;
    });
    const subH=minLineH+rowPadY*2;
    ensureSpace(subH);
    doc.rect(pageLeft,y,pageW,subH).fill("#eef2f5");
    doc.font("Helvetica-Bold").fontSize(9).fillColor("#172235");
    doc.text(`SUB TOTAL — ${g.category.toUpperCase()}`,cols[0]+cellPad,y+rowPadY,{width:widths[0]+widths[1]+cellPad*2});
    doc.text(fmt(g.subtotal),cols[5]+cellPad,y+rowPadY,{width:widths[5],align:"right"});
    y+=subH;
    doc.moveTo(pageLeft,y).lineTo(pageLeft+pageW,y).strokeColor("#c7d0d8").lineWidth(0.8).stroke();
  });
  const totalsH=minLineH+rowPadY*2;
  ensureSpace(totalsH*3);
  [["TOTAL",c.subtotal,false],[`VAT(${(db.settings.vatRate*100).toFixed(0)}%)`,c.vat,false],["GRAND TOTAL",c.total,true]].forEach(([label,val,emphasize])=>{
    if(emphasize){doc.rect(pageLeft,y,pageW,totalsH).fill("#15263a");doc.fillColor("#ffffff");}
    else{doc.fillColor("#172235");}
    doc.font("Helvetica-Bold").fontSize(emphasize?11:9);
    doc.text(label,cols[0]+cellPad,y+rowPadY,{width:widths[0]+widths[1]+widths[2]+widths[3]+cellPad*6});
    doc.text(fmt(val),cols[5]+cellPad,y+rowPadY,{width:widths[5],align:"right"});
    doc.fillColor("#172235");
    y+=totalsH;
  });

  res.on("finish",()=>{payment.pdfDownloaded=true;saveDB();});
  doc.end();
});
function safe(s){return String(s||"Barshe_BOQ").replace(/[^a-z0-9_-]+/gi,"_").slice(0,80)}

if (PUBLIC_DIR) {
  app.use(express.static(PUBLIC_DIR));
  app.get("*", (req, res) => res.sendFile(path.join(PUBLIC_DIR, "index.html")));
} else {
  app.get("*", (req, res) => res.status(500).send(
    "<h1>Setup problem</h1><p>The server can't find the <code>public</code> folder " +
    "(index.html, app.js, app.css). It needs to sit in the same folder as " +
    "server.js in your repository, not nested inside another folder. " +
    "Check the deploy logs for the exact paths that were checked.</p>"
  ));
}

app.listen(PORT, () => {
  console.log(`Barshe Cost Estimator running on http://localhost:${PORT}`);
  console.log(`Serving frontend from: ${PUBLIC_DIR || "NOT FOUND — see error above"}`);
});
