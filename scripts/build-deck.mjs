import pptxgen from 'pptxgenjs';
import fs from 'node:fs/promises';
import path from 'node:path';

const pptx = new pptxgen();
pptx.layout = 'LAYOUT_WIDE';
pptx.author = 'BhashaBridge'; pptx.subject = 'Round 2 hackathon pitch'; pptx.title = 'BhashaBridge'; pptx.company = 'BhashaBridge';
pptx.theme = { headFontFace: 'Aptos Display', bodyFontFace: 'Aptos', lang: 'en-IN' };
pptx.defineSlideMaster({ title:'MASTER', background:{color:'F8F9FC'}, objects:[
  {rect:{x:0,y:0,w:0.13,h:7.5,line:{color:'5264D7',transparency:100},fill:{color:'5264D7'}}},
  {text:{text:'BHASHABRIDGE  /  ROUND 2',options:{x:.52,y:7.14,w:4,h:.16,fontFace:'Aptos',fontSize:8,bold:true,charSpacing:1.2,color:'838BA0',margin:0}}},
  {text:{text:'EVERYDAY ACCESS FOR ALL',options:{x:9.35,y:7.14,w:3.45,h:.16,fontFace:'Aptos',fontSize:8,charSpacing:1,color:'838BA0',align:'right',margin:0}}}
]});
const C={ink:'18213B',muted:'6F7890',blue:'405FD2',violet:'7952D5',pale:'EEF1FF',lilac:'F1EDFF',white:'FFFFFF',line:'E4E8F1',green:'31936D',amber:'AC782B',dark:'202747'};
function tx(s,text,x,y,w,h,o={}){s.addText(text,{x,y,w,h,fontFace:o.face||'Aptos',fontSize:o.size||16,color:o.color||C.ink,bold:o.bold||false,margin:0,breakLine:false,fit:'shrink',valign:o.valign||'mid',align:o.align||'left',paraSpaceAfterPt:0,bullet:o.bullet,transparency:o.transparency||0,charSpacing:o.spacing||0,italic:o.italic||false});}
function title(s,kicker,headline,sub=''){tx(s,kicker.toUpperCase(),.65,.45,11,.22,{size:9,bold:true,color:C.blue,spacing:1.4});tx(s,headline,.65,.85,12, .57,{size:29,bold:true,face:'Aptos Display'});if(sub)tx(s,sub,.65,1.48,11.9,.4,{size:13,color:C.muted});}
function rect(s,x,y,w,h,fill,line=fill,r=0.15){s.addShape(pptx.ShapeType.roundRect,{x,y,w,h,rectRadius:r,fill:{color:fill},line:{color:line,width:1}})}
function line(s,x1,y1,x2,y2,color=C.line,width=1,dash='solid'){s.addShape(pptx.ShapeType.line,{x:x1,y:y1,w:x2-x1,h:y2-y1,line:{color,width,dashType:dash,beginArrowType:'none',endArrowType:'none'}})}
function base(){return pptx.addSlide('MASTER')}

// 1 — Cover
{
 const s=base();
 tx(s,'VOICE-FIRST TRANSLATION FOR EVERYDAY INDIA',.8,.9,8,.28,{size:10,bold:true,color:C.blue,spacing:1.5});
 tx(s,'Two people.\nTwo languages.\nOne conversation.',.8,1.55,8.2,2.45,{size:39,bold:true,face:'Aptos Display'});
 tx(s,'BhashaBridge',.84,4.38,4,.45,{size:24,bold:true,color:C.violet,face:'Aptos Display'});
 tx(s,'A voice-first bridge for the everyday moments\nthat become difficult across languages.',.84,4.95,6.7,.8,{size:16,color:C.muted});
 rect(s,8.4,1.3,3.7,4.7,C.white,C.line);
 tx(s,'A',8.78,2.03,.58,.58,{size:22,bold:true,color:C.blue,align:'center'});tx(s,'भैया, स्टेशन?',9.55,2.08,2.1,.48,{size:17,bold:true});
 line(s,9.05,2.9,11.45,2.9,'D9DDF0',1,'dash');
 tx(s,'B',8.78,3.45,.58,.58,{size:22,bold:true,color:C.violet,align:'center'});tx(s,'হ্যাঁ, সোজা যান।',9.55,3.5,2.3,.55,{size:16,bold:true});
 rect(s,9.22,4.57,2.12,.58,C.pale,C.pale);tx(s,'◖  ))   ))',9.35,4.62,1.86,.45,{size:17,bold:true,color:C.blue,align:'center'});
 tx(s,'HINDI  ↔  BENGALI',8.82,5.38,2.85,.26,{size:9,bold:true,color:C.muted,align:'center',spacing:1});
 tx(s,'Hackathon Round 2  ·  Product prototype',.82,6.45,7,.25,{size:10,color:'8B93A7'});
}
// 2 — Problem
{
 const s=base();title(s,'The problem','Everyday tasks depend on being understood','A language gap can turn a small, ordinary request into a stressful interaction.');
 const items=[['At the station','Ask for a platform, route or ticket.'],['At the shop','Check a price, find an item or explain what you need.'],['On the move','Speak with neighbours, service staff and new communities.']];
 items.forEach((it,i)=>{const x=.7+i*4.15;tx(s,`0${i+1}`,x,2.42,.55,.3,{size:11,bold:true,color:C.violet});line(s,x,2.87,x+3.48,2.87,C.line,1);tx(s,it[0],x,3.13,3.5,.43,{size:20,bold:true,face:'Aptos Display'});tx(s,it[1],x,3.72,3.35,.8,{size:14,color:C.muted,valign:'top'});});
 rect(s,.7,5.25,11.9,.87,C.dark,C.dark);tx(s,'The friction is not the question. It is the missing shared language.',1.03,5.43,11.2,.43,{size:19,bold:true,color:C.white,align:'center'});
}
// 3 — Users and context
{
 const s=base();title(s,'Who it serves','For people who need to get through the day','Designed for brief, face-to-face exchanges when people do not share a comfortable language.');
 const cards=[['People who have moved','Students, workers and families settling in a new state.'],['Local residents','Shopkeepers, transport staff and neighbours helping someone nearby.'],['A shared phone','Two people take turns speaking; both can read and replay the translation.']];
 cards.forEach((c,i)=>{const x=.7+i*4.15;rect(s,x,2.42,3.75,2.35,C.white,C.line);tx(s,c[0],x+.25,2.72,3.2,.5,{size:19,bold:true,face:'Aptos Display'});tx(s,c[1],x+.25,3.42,3.15,.96,{size:14,color:C.muted,valign:'top'});});
 tx(s,'Initial focus',.72,5.35,1.2,.28,{size:10,bold:true,color:C.blue,spacing:1});tx(s,'One useful conversation pair: Hindi ↔ Bengali',.72,5.76,9,.48,{size:23,bold:true,face:'Aptos Display'});
}
// 4 — Solution
{
 const s=base();title(s,'The solution','One phone, two microphones, a natural turn-taking flow','BhashaBridge keeps both people in the conversation instead of making one person type for the other.');
 const xs=[.8,3.95,7.1,10.15], labels=[['SPEAK','Hindi voice'],['TRANSCRIBE','Original words'],['TRANSLATE','Bengali text'],['PLAY','Spoken reply']];
 labels.forEach((p,i)=>{rect(s,xs[i],2.75,2.2,1.32,i===2?C.lilac:C.white,C.line);tx(s,`0${i+1}`,xs[i]+.18,2.95,.42,.25,{size:10,bold:true,color:i===2?C.violet:C.blue});tx(s,p[0],xs[i]+.18,3.28,1.9,.28,{size:9,bold:true,color:C.muted,spacing:1});tx(s,p[1],xs[i]+.18,3.55,1.9,.33,{size:16,bold:true});if(i<3){line(s,xs[i]+2.25,3.42,xs[i+1]-.12,3.42,'A9B1D5',1.5);tx(s,'›',xs[i+1]-.3,3.26,.25,.3,{size:21,bold:true,color:C.violet,align:'center'});}});
 tx(s,'Then Person B answers in Bengali; BhashaBridge translates and speaks Hindi back.',.8,4.65,11.6,.45,{size:17,bold:true,align:'center'});
 tx(s,'Both original speech and translated text remain visible in the session history.',1.1,5.35,11,.35,{size:13,color:C.muted,align:'center'});
}
// 5 — Core flow
{
 const s=base();title(s,'The core flow','A two-way Hindi–Bengali exchange','A practical station question and a simple direction in reply.');
 rect(s,.75,2.3,5.65,2.8,C.white,C.line);tx(s,'PERSON A  ·  HINDI',1.05,2.57,4.9,.25,{size:9,bold:true,color:C.blue,spacing:1});tx(s,'“भैया, मुझे रेलवे स्टेशन जाना है।”',1.05,3.02,4.95,.55,{size:20,bold:true});line(s,1.05,3.83,6.05,3.83,C.line,1);tx(s,'বাংলা  ·  PHRASEBOOK',1.05,4.05,4.9,.25,{size:9,bold:true,color:C.violet,spacing:.7});tx(s,'দাদা, আমাকে রেলওয়ে স্টেশনে যেতে হবে।',1.05,4.4,4.95,.48,{size:17});
 rect(s,6.9,2.3,5.65,2.8,C.white,C.line);tx(s,'PERSON B  ·  BENGALI',7.2,2.57,4.9,.25,{size:9,bold:true,color:C.violet,spacing:1});tx(s,'“সোজা যান, তারপর ডানদিকে ঘুরুন।”',7.2,3.02,4.95,.55,{size:19,bold:true});line(s,7.2,3.83,12.2,3.83,C.line,1);tx(s,'हिन्दी  ·  PHRASEBOOK',7.2,4.05,4.9,.25,{size:9,bold:true,color:C.blue,spacing:.7});tx(s,'सीधे जाइए, फिर दाईं ओर मुड़िए।',7.2,4.4,4.95,.48,{size:18});
 tx(s,'Phrasebook examples are simulated. Live speech uses the browser and online translation service.',.9,5.68,11.4,.32,{size:11,color:C.muted,italic:true,align:'center'});
}
// 6 — Technology
{
 const s=base();title(s,'Technology & dependencies','A lightweight static frontend','No required backend, credentials or paid API in the current prototype.');
 const rows=[['React + Vite','Responsive single-page interface; static build in dist/'],['Browser Web Speech API','Speech recognition where supported; browser/provider behavior varies.'],['MyMemory public endpoint','Online translation for unmatched phrases; network required.'],['SpeechSynthesis API','Reads translated text using available device voices.'],['Phrasebook module','Exact Hindi–Bengali matches for a small set of common expressions.']];
 rows.forEach((r,i)=>{const y=2.15+i*.72;if(i%2===0)rect(s,.75,y,11.8,.59,C.white,C.white);tx(s,r[0],1.02,y+.13,2.65,.3,{size:13,bold:true,color:i===4?C.violet:C.ink});tx(s,r[1],3.8,y+.13,8.3,.3,{size:12,color:C.muted});});
 tx(s,'Provider boundary',.9,6.12,1.6,.25,{size:10,bold:true,color:C.blue,spacing:1});tx(s,'Translation is isolated behind translate() so a different provider can replace MyMemory.',2.55,6.08,9.8,.35,{size:12,color:C.muted});
}
// 7 — Trust, risks, limitations
{
 const s=base();title(s,'Reliability & privacy','Clear labels make the prototype honest','Users can tell what was simulated, what came from the phrasebook and what used the network.');
 const left=[['Phrasebook scope','Only exact matches from a small phrase set. It cannot translate arbitrary speech.'],['Speech recognition','Browser/language support varies; audio may be processed by the browser’s provider.'],['Translation service','Internet required; public endpoint availability, limits and quality can vary.']];
 left.forEach((c,i)=>{const y=2.13+i*1.15;tx(s,'0'+(i+1),.83,y,.42,.28,{size:10,bold:true,color:C.violet});tx(s,c[0],1.45,y,2.45,.32,{size:14,bold:true});tx(s,c[1],4.0,y,4.05,.7,{size:11,color:C.muted,valign:'top'});});
 line(s,8.45,2.13,8.45,5.72,C.line,1);
 tx(s,'Privacy choices',8.85,2.2,3.1,.35,{size:17,bold:true,face:'Aptos Display'});tx(s,'No account\nNo recording archive\nNo saved conversation history\nClear or end the session anytime',8.85,2.85,3.2,1.9,{size:14,color:C.muted,valign:'top'});
 rect(s,.8,5.92,11.7,.53,'FFF5E7','F0E1C7');tx(s,'Demo mode is labelled simulated; it never claims to be live recognition or translation.',1.04,6.04,11.2,.26,{size:11,bold:true,color:C.amber,align:'center'});
}
// 8 — Launch plan
{
 const s=base();title(s,'Launch plan','Prove one reliable use case, then widen carefully','A free static deployment keeps setup simple while the team tests the voice experience.');
 const phases=[['1 · Validate','Test Hindi–Bengali speech on common phones and supported browsers. Collect consented feedback.'],['2 · Improve','Review failed recognition, translation quality, pronunciation and phrase coverage. Add more languages only after quality checks.'],['3 · Pilot','Run a small, supervised local pilot at a transit or community help point. Measure completion and repeat attempts.']];
 phases.forEach((p,i)=>{const x=.8+i*4.1;tx(s,p[0].toUpperCase(),x,2.45,3.5,.3,{size:10,bold:true,color:i===1?C.violet:C.blue,spacing:1});line(s,x,2.94,x+3.45,2.94,i===1?'CFC5EF':'C7D1F5',2);tx(s,p[0].split(' · ')[1],x,3.2,3.5,.45,{size:21,bold:true,face:'Aptos Display'});tx(s,p[1],x,3.82,3.4,1.15,{size:13,color:C.muted,valign:'top'});});
 tx(s,'DEPLOY',.82,5.6,1,.25,{size:9,bold:true,color:C.blue,spacing:1.2});tx(s,'npm install  →  npm run build  →  publish dist/ on Vercel, Netlify or GitHub Pages',.82,5.98,11.5,.42,{size:15,bold:true});
 tx(s,'BhashaBridge  ·  Two people. Two languages. One conversation.',.82,6.55,11.4,.35,{size:13,color:C.violet,bold:true});
}

await fs.mkdir(path.resolve('dist'),{recursive:true});
await pptx.writeFile({fileName:path.resolve('pitch-deck.pptx')});
console.log('Wrote pitch-deck.pptx');
