import assert from 'node:assert/strict'
import {test as it} from 'node:test'
import {strFromU8,strToU8,unzipSync,zipSync} from 'fflate'
import {apercu,cle,ouvrirModele,produire} from '../src/moteur/word.ts'
import lire from 'read-excel-file/universal-single-thread'
import {completer} from '../src/moteur/excel.ts'
import {associer,csv,documents,ecrire,motifInvalide,nomsFichiers,table,type Ligne,type Source} from '../src/moteur/liste.ts'

const T='application/vnd.openxmlformats-officedocument.wordprocessingml.'
const docx=(corps:string,entete='')=>zipSync({
  '[Content_Types].xml':strToU8(`<Types><Override PartName="/word/document.xml" ContentType="${T}document.main+xml"/><Override PartName="/word/header1.xml" ContentType="${T}header+xml"/></Types>`),
  'word/document.xml':strToU8('<w:document><w:body>'+corps+'</w:body></w:document>'),
  'word/header1.xml':strToU8('<w:hdr>'+entete+'</w:hdr>'),
  'word/media/logo.png':new Uint8Array([1,2,3])
})
const p=(...ts:string[])=>'<w:p><w:pPr><w:tabs><w:tab w:val="left"/></w:tabs></w:pPr>'+ts.map(t=>`<w:r><w:rPr><w:b/></w:rPr><w:t>${t}</w:t></w:r>`).join('')+'</w:p>'
const m=(corps:string,entete='')=>ouvrirModele(docx(corps,entete),'Avenant.docx')
const v=(o:Record<string,string>)=>new Map(Object.entries(o).map(([a,b])=>[cle(a),b]))
const rendu=(corps:string,o:Record<string,string>,entete='')=>{
  const z=unzipSync(produire(m(corps,entete),v(o)))
  return {corps:strFromU8(z['word/document.xml']!),entete:strFromU8(z['word/header1.xml']!),logo:z['word/media/logo.png']}
}
const texte=(x:string)=>x.replace(/<w:br\/>/g,'\n').replace(/<[^>]+>/g,'')
const t=(...data:Ligne[])=>table({sheet:'F',data})

it('recolle un repère découpé et garde la mise en forme',()=>{
  const r=rendu(p('Bonjour {No','m',"} {Date d’","entrée}, fin"),{Nom:'Durand',"Date d'entrée":'1er mars'})
  assert.equal(texte(r.corps),'Bonjour Durand 1er mars, fin')
  assert.equal(r.corps.match(/<w:b\/>/g)?.length,4)
})
it('traite plusieurs repères dans un même morceau, et l’en-tête',()=>{
  const r=rendu(p('{Prénom} {Nom}, dit {Nom}.'),{Nom:'Roy',prenom:'Léa'},p('Réf. {Nom}'))
  assert.equal(texte(r.corps),'Léa Roy, dit Roy.')
  assert.equal(texte(r.entete),'Réf. Roy')
  assert.deepEqual(r.logo,new Uint8Array([1,2,3]))
})
it('échappe les caractères spéciaux et ne réinterprète pas une valeur',()=>{
  const r=rendu(p('{A}|{B}|x &amp; y'),{A:'R&D <b> {B} $& $1',B:'ligne 1\nligne 2'})
  assert.ok(r.corps.includes('R&amp;D &lt;b&gt; {B} $&amp; $1|'))
  assert.ok(texte(r.corps).includes('ligne 1\nligne 2|x &amp; y'))
})
it('ne mélange pas deux paragraphes ni les zones de texte imbriquées',()=>{
  const r=rendu(p('{No')+p('m}')+'<w:p><w:r><w:t>{Nom}</w:t></w:r><w:r><w:pict>'+p('{Nom}')+'</w:pict></w:r><w:r><w:t>{Nom}</w:t></w:r></w:p>',{Nom:'X'})
  assert.equal(texte(r.corps),'{Nom}XXX')
})
it('liste les repères une seule fois et signale les problèmes du modèle',()=>{
  const x=m(p('{Nom} {nom} {NOM }')+p('{Oubli')+'<w:ins w:id="1">'+p('MERGEFIELD Nom')+'</w:ins>')
  assert.deepEqual(x.reperes,[{cle:'nom',titre:'Nom'}])
  assert.match(x.alertes.join(),/Accolade.*Oubli.*modifications suivies.*publipostage/)
})
it('refuse les autres formats avec une explication',()=>{
  assert.throws(()=>ouvrirModele(docx(''),'a.doc'),/docx/)
  assert.throws(()=>ouvrirModele(new Uint8Array([1,2]),'a.docx'),/mot de passe/)
  assert.throws(()=>ouvrirModele(zipSync({'a.xml':strToU8('')}),'a.docx'),/habituel/)
})
// Classeur minimal : deux lignes vides avant le tableau, styles 1 (0%), 2 (0,0 %), 3 (faux % entre guillemets).
const classeur=(lignes:string)=>zipSync({
  '[Content_Types].xml':strToU8('<Types/>'),
  'xl/workbook.xml':strToU8('<workbook xmlns:r="x"><sheets><sheet name="R&amp;D" sheetId="1" r:id="rId1"/></sheets></workbook>'),
  'xl/_rels/workbook.xml.rels':strToU8('<Relationships><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/></Relationships>'),
  'xl/styles.xml':strToU8('<styleSheet><numFmts count="2"><numFmt numFmtId="170" formatCode="0.0\\ %"/><numFmt numFmtId="171" formatCode="0&quot;%&quot;"/></numFmts><cellStyleXfs><xf numFmtId="9"/></cellStyleXfs><cellXfs><xf numFmtId="0"/><xf numFmtId="9"/><xf numFmtId="170"/><xf numFmtId="171"/></cellXfs></styleSheet>'),
  'xl/worksheets/sheet1.xml':strToU8('<worksheet><sheetData>'+lignes+'</sheetData></worksheet>')
})
const s=(r:string,x:string)=>`<c r="${r}" t="inlineStr"><is><t>${x}</t></is></c>`
const c=(r:string,n:number,style=0)=>`<c r="${r}" s="${style}"><v>${n}</v></c>`
it('lit les pourcentages et les lignes masquées d’Excel, sans décaler les lignes',async()=>{
  const o=classeur(`<row r="3">${s('B3','Nom')}${s('C3','Temps')}</row><row r="4">${s('B4','Roy')}${c('C4',.8,1)}</row>`+
    `<row r="5" hidden="1">${s('B5','Petit')}${c('C5',.575,2)}</row><row r="6">${s('B6','Faure')}${c('C6',.8)}</row><row r="7">${s('B7','Noé')}${c('C7',5,3)}</row><row r="8">${s('B8','Lin')}${c('C8',1,1)}</row><row r="9">${s('B9','Zoé')}${c('C9',.07,1)}</row>`)
  const x=table(completer(o,await lire(o.slice().buffer) as Source[])[0]!)
  assert.deepEqual(x.lignes.map(l=>l.slice(-2)),[['Roy','80\u00a0%'],['Petit','57,5\u00a0%'],['Faure',.8],['Noé',5],['Lin','100\u00a0%'],['Zoé','7\u00a0%']])
  assert.deepEqual(x.masquees,[false,true,false,false,false,false])
  const d=documents(x,associer([{cle:'temps',titre:'Temps'}],x))
  assert.equal(d[0]!.valeurs.get('temps'),'80\u00a0%')
  assert.deepEqual(d.map(y=>y.manques.length),[0,0,1,1,0,0])
  assert.deepEqual(d.map(y=>y.masquee),x.masquees)
})
it('refuse un nombre seul dans une colonne de pourcentages',()=>{
  assert.deepEqual([ecrire('80%','Pourcentage'),ecrire('62.5 %','Pourcentage'),ecrire(.8,'Pourcentage'),ecrire('80','Pourcentage')],['80\u00a0%','62,5\u00a0%',null,null])
})
it('écrit dates, montants et nombres à la française',()=>{
  const d=new Date(Date.UTC(2027,1,1))
  assert.equal(ecrire(d,'Date longue'),'1er février 2027')
  assert.equal(ecrire('11/02/2027','Date longue'),'11 février 2027')
  assert.equal(ecrire('2027-02-01','Date courte'),'01/02/2027')
  assert.equal(ecrire(2850,'Montant en euros'),'2\u00a0850,00\u00a0€')
  assert.equal(ecrire(35.5,'Texte'),'35,5')
  assert.equal(ecrire(1024,'Texte'),'1024')
  assert.equal(ecrire(0,'Montant en euros'),'0,00\u00a0€')
  assert.deepEqual([ecrire('31/02/2027','Date longue'),ecrire('à voir','Montant en euros'),ecrire(' ','Texte')],[null,null,null])
})
it('associe les colonnes, propose les formats et refuse de deviner un doublon',()=>{
  const x=t(['NOM',"Date d'effet",'Salaire brut','Poste','Poste'],['Roy','01/02/2027',2000,'A','B'])
  const l=associer([{cle:'nom',titre:'Nom'},{cle:'date d effet',titre:'Date d’effet'},{cle:'salaire brut',titre:'Salaire brut'},{cle:'poste',titre:'Poste'},{cle:'ville',titre:'Ville'}],x)
  assert.deepEqual(l.map(r=>[r.colonne,r.format]),[[0,'Texte'],[1,'Date longue'],[2,'Montant en euros'],[-1,'Texte'],[-1,'Texte']])
})
it('une cellule intruse ne change pas le format de la colonne : elle est signalée',()=>{
  const x=t(['Salaire',"Date d'effet"],[2000,'01/02/2027'],[2100,'01/02/2027'],['à confirmer','bientôt'])
  const l=associer([{cle:'salaire',titre:'Salaire'},{cle:'date d effet',titre:'Date d’effet'}],x)
  assert.deepEqual(l.map(r=>r.format),['Montant en euros','Date longue'])
  assert.deepEqual(documents(x,l)[2]!.manques,['Salaire (illisible)','Date d’effet (illisible)'])
})
it('signale les données vides ou illisibles, et ignore totaux et lignes vides',()=>{
  const x=t(['Liste'],['Nom','Effet'],['Roy','01/02/2027'],[null,''],['Petit',''],['Faure','bientôt'],['TOTAL',3])
  assert.equal(x.entete,1)
  assert.equal(x.totaux,1)
  const l=associer([{cle:'nom',titre:'Nom'},{cle:'effet',titre:'Effet'},{cle:'ville',titre:'Ville'}],x)
  l[1]!.format='Date longue';l[2]!.colonne=-2
  assert.deepEqual(documents(x,l).map(d=>d.manques),[['Ville'],['Effet','Ville'],['Effet (illisible)','Ville']])
  l[2]!.fixe='Senlis'
  assert.deepEqual(documents(x,l)[0]!.manques,[])
  assert.equal(documents(x,l)[0]!.valeurs.get('ville'),'Senlis')
})
it('chaque document ne contient que les données de sa ligne',()=>{
  const x=t(['Nom','Poste'],...Array.from({length:300},(_,i)=>['Nom'+i+'x','Poste'+i+'x']))
  const mod=m(p('{Nom} : {Pos','te}')), docs=documents(x,associer(mod.reperes,x))
  docs.forEach((d,i)=>assert.equal(texte(strFromU8(unzipSync(produire(mod,d.valeurs))['word/document.xml']!)),`Nom${i}x : Poste${i}x`))
})
it('produit des noms de fichiers valides et distincts',()=>{
  const x=t(['Nom','Service'],['Roy','R/D'],['ROY','R/D'],['..','a'],['CON','a'])
  const docs=documents(x,[])
  assert.deepEqual(nomsFichiers('{Nom}_{service}',x,docs),['Roy_R-D.docx','ROY_R-D (2).docx','_a.docx','CON_a.docx'])
  assert.deepEqual(nomsFichiers('{Nom}',x,docs).slice(2),['Document.docx','Document CON.docx'])
  assert.deepEqual(motifInvalide('{Nom} {Vile} {}',x,[]),['Vile',''])
})
it('lit un CSV Windows-1252 avec guillemets et retours à la ligne',()=>{
  assert.deepEqual(csv(Uint8Array.from('Nom;Note\r\nRené;"a;\n""b"""',c=>c.charCodeAt(0)).buffer),[['Nom','Note'],['René','a;\n"b"']])
  assert.throws(()=>csv(strToU8('a;"b').buffer as ArrayBuffer))
})
it('montre les valeurs dans l’aperçu sans doubler les zones de texte',()=>{
  const a=apercu(m(p('M. {Nom}')+'<mc:Fallback>'+p('M. {Nom}')+'</mc:Fallback>'+p(' ')),v({Nom:''}))
  assert.deepEqual(a,[[{texte:'M. ',repere:null},{texte:'',repere:'Nom'}]])
})
