import {cle} from './word.ts'

export type Valeur=string|number|boolean|Date|null
export type Ligne=Valeur[]
// masquees : lignes de data cachées dans Excel, à la main ou par un filtre.
export type Source={sheet:string,data:Ligne[],masquees?:Set<number>}
export const formats=['Texte','Date longue','Date courte','Montant en euros','Nombre','Pourcentage'] as const
export type Format=typeof formats[number]
// colonne : -1 = à décider, -2 = même texte pour tous
export type Lien={cle:string,titre:string,colonne:number,fixe:string,format:Format}
export type Document={index:number,valeurs:Map<string,string>,manques:string[],masquee:boolean}

export const vide=(v?:Valeur)=>!String(v??'').trim()

export function csv(octets:ArrayBuffer):Ligne[]{
  let texte:string
  try{texte=new TextDecoder('utf-8',{fatal:true}).decode(octets)}
  catch{texte=new TextDecoder('windows-1252').decode(octets)}
  if(texte.includes('\0'))throw Error()
  const compte=new Map([[';',0],[',',0],['\t',0]])
  let citation=false
  for(const c of texte){
    if(c==='"')citation=!citation
    else if(!citation&&compte.has(c))compte.set(c,compte.get(c)!+1)
    else if(!citation&&/[\r\n]/.test(c)&&[...compte.values()].some(n=>n))break
  }
  const sep=[...compte].sort((a,b)=>b[1]-a[1])[0]![0]
  const lignes:string[][]=[]
  let ligne:string[]=[], champ=''
  citation=false
  for(let i=0;i<=texte.length;i++){
    const c=texte[i]??'\n'
    if(citation&&i<texte.length){
      if(c!=='"')champ+=c
      else if(texte[i+1]==='"'){champ+='"';i++}
      else citation=false
    }else if(citation)throw Error()
    else if(c==='"'&&!champ)citation=true
    else if(c===sep||c==='\n'||c==='\r'){
      ligne.push(champ);champ=''
      if(c!==sep){lignes.push(ligne);ligne=[];if(c==='\r'&&texte[i+1]==='\n')i++}
    }else champ+=c
  }
  return lignes
}

export function nombre(v?:Valeur){
  if(typeof v==='number')return Number.isFinite(v)?v:null
  const s=String(v??'').trim()
  if(!/^[+-]?(?:\d+|\d{1,3}(?:[ \u00a0\u202f]\d{3})+)(?:[.,]\d+)?\s*€?$/.test(s))return null
  return Number(s.replace(/[\s€]/g,'').replace(',','.'))
}
export function date(v?:Valeur){
  if(v instanceof Date)return Number.isFinite(+v)?v:null
  const s=String(v??'').trim()
  const fr=/^(\d{1,2})\/(\d{1,2})\/(\d{4})$/.exec(s), iso=/^(\d{4})-(\d\d)-(\d\d)$/.exec(s)
  if(!fr&&!iso)return null
  const [a,m,j]=(fr?[fr[3],fr[2],fr[1]]:iso!.slice(1)).map(Number)
  const d=new Date(Date.UTC(a!,m!-1,j!))
  return d.getUTCMonth()===m!-1&&d.getUTCDate()===j?d:null
}
// Un nombre seul est refusé : 0,8 et 80 peuvent tous deux vouloir dire 80 %.
const pourcentage=(v?:Valeur)=>/^([+-]?\d+(?:[.,]\d+)?)\s*%$/.exec(String(v??'').trim())?.[1]?.replace('.',',')
const insecable=(s:string)=>s.replace(/\s/g,'\u00a0')

// null : valeur vide ou illisible dans ce format.
export function ecrire(v:Valeur|undefined,format:Format):string|null{
  if(vide(v))return null
  if(format==='Date longue'||format==='Date courte'){
    const d=date(v)
    if(!d)return null
    if(format==='Date courte')return d.toLocaleDateString('fr-FR',{timeZone:'UTC',day:'2-digit',month:'2-digit',year:'numeric'})
    return d.toLocaleDateString('fr-FR',{timeZone:'UTC',day:'numeric',month:'long',year:'numeric'}).replace(/^1 /,'1er ')
  }
  if(format==='Montant en euros'||format==='Nombre'){
    const n=nombre(v)
    if(n===null)return null
    return insecable(n.toLocaleString('fr-FR',format==='Nombre'?{maximumFractionDigits:10}:{style:'currency',currency:'EUR'}))
  }
  if(format==='Pourcentage'){
    const n=pourcentage(v)
    return n===undefined?null:n+'\u00a0%'
  }
  if(v instanceof Date)return ecrire(v,'Date courte')
  if(typeof v==='number')return String(+v.toPrecision(15)).replace('.',',')
  if(typeof v==='boolean')return v?'Oui':'Non'
  // Caractères de contrôle refusés par Word.
  return String(v).trim().replace(/[\u0000-\u0008\u000b\u000c\u000e-\u001f\ufffe\uffff]/g,'')
}

export function table(source:Source,entete=Math.max(0,source.data.findIndex(l=>l.filter(v=>!vide(v)).length>1))){
  const titres=source.data[entete]??[]
  const brutes=source.data.map((l,i)=>({l,masquee:!!source.masquees?.has(i)})).slice(entete+1).filter(({l})=>l.some(v=>!vide(v)))
  const gardees=brutes.filter(({l})=>!/^(total|sous[\s-]*total)\b/i.test(String(l.find(v=>!vide(v))).trim()))
  const largeur=brutes.reduce((a,{l})=>Math.max(a,l.length),titres.length)
  return {entete,lignes:gardees.map(x=>x.l),masquees:gardees.map(x=>x.masquee),totaux:brutes.length-gardees.length,
    titres:Array.from({length:largeur},(_,i)=>vide(titres[i])?'':String(titres[i]).replace(/\s+/g,' ').trim())}
}
export type Table=ReturnType<typeof table>

export function proposerFormat(t:Table,i:number):Format{
  const vs=t.lignes.map(l=>l[i]).filter(v=>!vide(v))
  // La majorité décide : une cellule « à confirmer » doit être signalée, pas recopiée dans un contrat.
  const majorite=(test:(v:Valeur|undefined)=>boolean)=>vs.filter(test).length*2>vs.length
  if(majorite(v=>!!date(v)))return 'Date longue'
  if(majorite(v=>pourcentage(v)!==undefined))return 'Pourcentage'
  if(majorite(v=>nombre(v)!==null)&&(/\b(salaire|remuneration|montant|prime|brut|net|indemnite)\b/.test(cle(t.titres[i]!))||majorite(v=>String(v).includes('€'))))return 'Montant en euros'
  return 'Texte'
}
export function associer(reperes:{cle:string,titre:string}[],t:Table):Lien[]{
  return reperes.map(r=>{
    const candidats=t.titres.flatMap((x,i)=>x&&cle(x)===r.cle?[i]:[])
    const colonne=candidats.length===1?candidats[0]!:-1
    return {...r,colonne,fixe:'',format:colonne<0?'Texte':proposerFormat(t,colonne)}
  })
}
export function documents(t:Table,liens:Lien[]):Document[]{
  return t.lignes.map((l,index)=>{
    const manques:string[]=[]
    const valeurs=new Map(liens.map(r=>{
      const v=r.colonne===-2?r.fixe.trim()||null:ecrire(l[r.colonne],r.format)
      if(v===null)manques.push(r.titre+(r.colonne>=0&&!vide(l[r.colonne])?' (illisible)':''))
      return [r.cle,v??'']
    }))
    return {index,valeurs,manques,masquee:t.masquees[index]!}
  })
}

export function nomsFichiers(motif:string,t:Table,docs:Document[]){
  const pris=new Set<string>()
  return docs.map(d=>{
    const brut=motif.replace(/\{([^{}]+)\}/g,(_,r:string)=>{
      const i=t.titres.findIndex(x=>x&&cle(x)===cle(r))
      return d.valeurs.get(cle(r))??(i<0?'':ecrire(t.lignes[d.index]![i],'Texte')??'')
    })
    let nom=brut.replace(/[<>:"/\\|?*\u0000-\u001f]/g,'-').replace(/\s+/g,' ').slice(0,120).replace(/^[ .]+|[ .]+$/g,'')
    if(!nom||/^(con|prn|aux|nul|com\d|lpt\d)(\.|$)/i.test(nom))nom='Document '+nom
    nom=nom.trim()
    let final=nom
    for(let n=2;pris.has(final.toLowerCase());n++)final=nom+' ('+n+')'
    pris.add(final.toLowerCase())
    return final+'.docx'
  })
}
export function motifInvalide(motif:string,t:Table,liens:Lien[]){
  const connus=new Set([...t.titres.map(cle),...liens.map(l=>l.cle)].filter(Boolean))
  return [...motif.matchAll(/\{([^{}]*)\}/g)].map(m=>m[1]!).filter(r=>!connus.has(cle(r)))
}
