import {strFromU8,unzipSync} from 'fflate'
import {decoder} from './word.ts'
import type {Source} from './liste.ts'

const attribut=(balise:string,nom:string)=>{
  const v=new RegExp(`\\s${nom}\\s*=\\s*(?:"([^"]*)"|'([^']*)')`).exec(balise)
  return v?decoder(v[1]??v[2]!):undefined
}
const balises=(xml:string,nom:string)=>xml.match(new RegExp(`<(?:\\w+:)?(?:${nom})(?=[\\s/>])[^>]*>`,'g'))??[]
const enPourcent=(n:number)=>(+(n*100).toPrecision(12)).toLocaleString('fr-FR',{maximumFractionDigits:10}).replace(/\s/g,'\u00a0')+'\u00a0%'

// La bibliothèque de lecture ne donne que les valeurs : 80 % y devient 0,8 et une ligne filtrée ressemble aux autres.
export function completer(octets:Uint8Array,sources:Source[]):Source[]{
  const parties=unzipSync(octets,{filter:f=>/\.(xml|rels)$/i.test(f.name)&&!/sharedStrings/i.test(f.name)})
  const lire=(nom:string)=>parties[nom]?strFromU8(parties[nom]):''
  const styles=lire('xl/styles.xml')
  const codes=new Map(balises(styles,'numFmt').map(b=>[attribut(b,'numFmtId'),attribut(b,'formatCode')??'']))
  const xfs=/<(?:\w+:)?cellXfs[\s>][\s\S]*?<\/(?:\w+:)?cellXfs>/.exec(styles)?.[0]??''
  const pourcent=balises(xfs,'xf').map(b=>{
    const id=attribut(b,'numFmtId')
    // Un % entre guillemets ou après \ est du texte, pas un format.
    return id==='9'||id==='10'||(codes.get(id)??'').replace(/"[^"]*"|\\./g,'').includes('%')
  })
  const cibles=new Map(balises(lire('xl/_rels/workbook.xml.rels'),'Relationship').map(b=>[attribut(b,'Id'),attribut(b,'Target')??'']))
  const feuilles=new Map(balises(lire('xl/workbook.xml'),'sheet').map(b=>[attribut(b,'name'),cibles.get(attribut(b,'\\w+:id'))??'']))
  return sources.map(s=>{
    const cible=feuilles.get(s.sheet)??''
    const xml=lire(cible.startsWith('/')?cible.slice(1):'xl/'+cible)
    // Sans cette lecture, un pourcentage serait faux sans alerte : mieux vaut refuser le fichier.
    if(!xml)throw Error()
    const data=s.data.map(l=>[...l]), masquees=new Set<number>()
    let i=-1, j=-1
    for(const b of balises(xml,'row|c')){
      const ref=attribut(b,'r')
      if(/^<(?:\w+:)?row/.test(b)){
        i=ref?+ref-1:i+1;j=-1
        if(/^(1|true)$/.test(attribut(b,'hidden')??''))masquees.add(i)
        continue
      }
      j=ref?[...ref.replace(/\d+$/,'')].reduce((n,c)=>n*26+c.charCodeAt(0)-64,0)-1:j+1
      const v=data[i]?.[j]
      if(typeof v==='number'&&pourcent[+(attribut(b,'s')??0)])data[i]![j]=enPourcent(v)
    }
    return {...s,data,masquees}
  })
}
