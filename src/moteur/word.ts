import {strFromU8,strToU8,unzipSync,zipSync,type Zippable} from 'fflate'

export type Morceau={texte:string, repere:string|null}
export type Modele={base:string, parties:Record<string,Uint8Array>, xml:Record<string,string>, reperes:{cle:string,titre:string}[], alertes:string[]}
type Segment={debut:number, fin:number, texte:string}

export const cle=(s:string)=>(s.normalize('NFD').replace(/\p{M}/gu,'').toLowerCase().match(/[\p{L}\d]+/gu)??[]).join(' ')
const REPERE=/\{([^{}]{1,100})\}/g
const entites:Record<string,string>={amp:'&',lt:'<',gt:'>',quot:'"',apos:"'"}
export const decoder=(s:string)=>s.replace(/&(?:#x([\da-f]+)|#(\d+)|(\w+));/gi,(tout,hex,dec,nom)=>
  hex?String.fromCodePoint(parseInt(hex,16)):dec?String.fromCodePoint(+dec):entites[nom]??tout)
const encoder=(s:string)=>s.replace(/[&<>]/g,c=>c==='&'?'&amp;':c==='<'?'&lt;':'&gt;')

// Word coupe souvent un repère en plusieurs <w:t>. On raisonne donc sur le texte entier du paragraphe.
function paragraphes(xml:string):Segment[][]{
  const groupes:Segment[][]=[]
  let groupe:Segment[]=[]
  for(const m of xml.matchAll(/<\/?w:p(?:\s[^>]*)?>|<w:(?:tab|br|cr)\/>|<w:t(?:\s[^>]*)?>([^<]*)<\/w:t>/g)){
    if(m[1]!==undefined)groupe.push({debut:m.index,fin:m.index+m[0].length,texte:decoder(m[1])})
    else if(/^<w:(tab|br|cr)/.test(m[0]))groupe.push({debut:-1,fin:-1,texte:' '})
    else {if(groupe.length)groupes.push(groupe);groupe=[]}
  }
  if(groupe.length)groupes.push(groupe)
  return groupes
}
const joindre=(g:Segment[])=>g.map(s=>s.texte).join('')

function remplir(xml:string,valeurs:Map<string,string>){
  let sortie='', position=0
  for(const groupe of paragraphes(xml)){
    const trouves=[...joindre(groupe).matchAll(REPERE)].flatMap(m=>{
      const valeur=valeurs.get(cle(m[1]!))
      return valeur===undefined?[]:[{a:m.index,b:m.index+m[0].length,valeur}]
    })
    let depart=0
    for(const s of groupe){
      const a=depart, b=depart+s.texte.length
      depart=b
      const touches=trouves.filter(t=>t.a<b&&t.b>a)
      if(s.debut<0||!touches.length)continue
      let texte='', i=a
      for(const t of touches){
        texte+=s.texte.slice(i-a,Math.max(t.a,a)-a)
        if(t.a>=a)texte+=t.valeur
        i=Math.min(t.b,b)
      }
      texte+=s.texte.slice(i-a)
      sortie+=xml.slice(position,s.debut)+'<w:t xml:space="preserve">'+
        texte.split(/\r\n|\r|\n/).map(encoder).join('</w:t><w:br/><w:t xml:space="preserve">')+'</w:t>'
      position=s.fin
    }
  }
  return sortie+xml.slice(position)
}

export class ErreurModele extends Error{}
export function ouvrirModele(octets:Uint8Array,nom:string):Modele{
  if(!/\.docx$/i.test(nom))throw new ErreurModele('Le modèle doit être un document Word .docx. Ouvrez-le dans Word, puis « Enregistrer sous » et choisissez « Document Word (.docx) ».')
  let parties:Record<string,Uint8Array>
  try{parties=unzipSync(octets)}
  catch{throw new ErreurModele('Modèle illisible ou protégé par un mot de passe. Retirez la protection dans Word, puis enregistrez-le de nouveau.')}
  const types=parties['[Content_Types].xml']
  const xml:Record<string,string>={}
  let corps=false
  for(const [balise] of (types?strFromU8(types):'').matchAll(/<Override\b[^>]*>/g)){
    const type=/ContentType="[^"]*wordprocessingml\.(document\.main|header|footer|footnotes|endnotes)\+xml"/.exec(balise)?.[1]
    const partie=/PartName="\/([^"]+)"/.exec(balise)?.[1]
    if(!type||!partie||!parties[partie])continue
    xml[partie]=strFromU8(parties[partie])
    corps||=type==='document.main'
  }
  if(!corps)throw new ErreurModele('Ce fichier n’est pas un document Word .docx habituel. Ouvrez-le dans Word et enregistrez-le de nouveau en .docx.')
  const tout=Object.values(xml).join('')
  const textes=Object.values(xml).flatMap(x=>paragraphes(x).map(joindre))
  const reperes=new Map<string,string>()
  for(const t of textes)for(const m of t.matchAll(REPERE)){
    const c=cle(m[1]!)
    if(c&&!reperes.has(c))reperes.set(c,m[1]!.replace(/\s+/g,' ').trim())
  }
  const alertes:string[]=[]
  for(const t of new Set(textes)){
    const reste=t.replace(REPERE,(m,r)=>cle(r)?'':m)
    if(/[{}]/.test(reste))alertes.push('Accolade isolée ou repère vide dans : « '+t.trim().slice(0,90)+' ». Corrigez le modèle : ce texte resterait tel quel.')
  }
  if(/<w:(ins|del)\s/.test(tout))alertes.push('Le modèle contient des modifications suivies. Acceptez-les dans Word, sinon elles seront dans chaque document.')
  if(Object.keys(parties).some(p=>/^word\/comments\w*\.xml$/.test(p))&&/<w:commentReference\b/.test(tout))alertes.push('Le modèle contient des commentaires. Supprimez-les dans Word, sinon ils seront dans chaque document.')
  if(/\bMERGEFIELD\b/.test(tout))alertes.push('Le modèle contient des champs de publipostage Word, que l’outil ne remplit pas. Remplacez-les par des repères comme {Nom}.')
  return {base:nom.replace(/\.docx$/i,''),parties,xml,reperes:[...reperes].map(([cle,titre])=>({cle,titre})),alertes}
}

export function produire(modele:Modele,valeurs:Map<string,string>):Uint8Array{
  const sortie:Zippable={}
  for(const [nom,octets] of Object.entries(modele.parties)){
    const xml=modele.xml[nom]
    // Les images sont déjà compressées.
    sortie[nom]=[xml===undefined?octets:strToU8(remplir(xml,valeurs)),{level:/\.(png|jpe?g|gif)$/i.test(nom)?0:6}]
  }
  return zipSync(sortie)
}

export function apercu(modele:Modele,valeurs:Map<string,string>):Morceau[][]{
  return Object.values(modele.xml).flatMap(xml=>paragraphes(xml.replace(/<mc:Fallback>[\s\S]*?<\/mc:Fallback>/g,''))).map(groupe=>{
    const texte=joindre(groupe), morceaux:Morceau[]=[]
    let i=0
    for(const m of texte.matchAll(REPERE)){
      const valeur=valeurs.get(cle(m[1]!))
      if(valeur===undefined)continue
      morceaux.push({texte:texte.slice(i,m.index),repere:null},{texte:valeur,repere:m[1]!})
      i=m.index+m[0].length
    }
    return [...morceaux,{texte:texte.slice(i),repere:null}].filter(m=>m.texte||m.repere)
  }).filter(p=>p.some(m=>m.repere||m.texte.trim()))
}
