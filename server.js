require("dotenv").config();

const express = require("express");
const OpenAI = require("openai");
const cors = require("cors");
const multer = require("multer");
const session = require("express-session");
const bcrypt = require("bcrypt");
const path = require("path");
const fs = require("fs");

const db = require("./database");

const {
    Document,
    Packer,
    Paragraph,
    TextRun,
    AlignmentType
} = require("docx");

const app = express();
const PORT = process.env.PORT || 3000;

app.use(cors());
app.use(express.json());
app.use(express.static("public"));

app.use(session({
    secret: "tajneheslo123",
    resave: false,
    saveUninitialized: false
}));

const upload = multer({ storage: multer.memoryStorage() });

const openai = new OpenAI({
    apiKey: process.env.OPENAI_API_KEY
});

//
// ===== AUTH MIDDLEWARE =====
//
function auth(req,res,next){
    if(!req.session.user){
        return res.redirect("/login.html");
    }
    next();
}

//
// ===== REGISTER =====
//
app.post("/register",(req,res)=>{

    const {email,password,firma}=req.body;

    bcrypt.hash(password,10,(err,hash)=>{

        db.run(
            "INSERT INTO users(email,password,firma) VALUES(?,?,?)",
            [email,hash,firma],
            err=>{
                if(err) return res.status(400).send("User existuje");
                res.sendStatus(200);
            }
        );

    });
});

//
// ===== LOGIN =====
//
app.post("/login",(req,res)=>{

    const {email,password}=req.body;

    db.get("SELECT * FROM users WHERE email=?",[email],async(err,user)=>{

        if(!user) return res.status(401).send("Zlé údaje");

        const ok=await bcrypt.compare(password,user.password);

        if(!ok) return res.status(401).send("Zlé údaje");

        req.session.user=user;

        res.sendStatus(200);
    });
});

//
// ===== AI ANALÝZA =====
//
app.post("/analyza-vykresu",auth,upload.single("vykres"),async(req,res)=>{

    const base64=req.file.buffer.toString("base64");

    const ai=await openai.chat.completions.create({
        model:"gpt-4.1-mini",
        messages:[{
            role:"user",
            content:[
                {type:"text",text:`Analyzuj výkres a vráť JSON:
{
"odhadCasNaKus": číslo,
"zlozitost":"nízka/stredná/vysoká",
"poznamka":"stručne"
}`},
                {type:"image_url",image_url:{url:`data:image/png;base64,${base64}`}}
            ]
        }]
    });

    const cleaned=ai.choices[0].message.content.replace(/```json|```/g,"");
    res.json(JSON.parse(cleaned));
});

//
// ===== DOCX =====
//
function generateNumber(){
    if(!fs.existsSync("ponuky.json")){
        fs.writeFileSync("ponuky.json",JSON.stringify({last:0}));
    }
    const d=JSON.parse(fs.readFileSync("ponuky.json"));
    d.last++;
    fs.writeFileSync("ponuky.json",JSON.stringify(d));
    return "CP-"+d.last;
}

app.post("/ponuka-docx",auth,async(req,res)=>{

    const {zakaznik,kusy,casNaKus,nakladNaKus,marza}=req.body;

    const cislo=generateNumber();
    const cena=kusy*nakladNaKus*(1+marza/100);

    const doc=new Document({
        sections:[{
            children:[
                new Paragraph({
                    alignment:AlignmentType.CENTER,
                    children:[new TextRun({text:"CENOVÁ PONUKA",bold:true,size:36})]
                }),
                new Paragraph(""),
                new Paragraph("Číslo: "+cislo),
                new Paragraph("Zákazník: "+zakaznik.firma),
                new Paragraph("Cena: "+cena.toFixed(2)+" €")
            ]
        }]
    });

    const buffer=await Packer.toBuffer(doc);

    res.setHeader("Content-Type","application/vnd.openxmlformats-officedocument.wordprocessingml.document");
    res.setHeader("Content-Disposition","attachment; filename=ponuka.docx");

    res.send(buffer);
});

app.listen(PORT,()=>console.log("Server beží na porte "+PORT));