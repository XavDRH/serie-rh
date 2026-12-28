<script lang="ts">
  import {Zip,ZipPassThrough} from 'fflate'
  import lire from 'read-excel-file/universal-single-thread'
  import {apercu,cle,ErreurModele,ouvrirModele,produire,type Modele} from '../moteur/word.ts'
  import {completer} from '../moteur/excel.ts'
  import {associer,csv,documents,formats,motifInvalide,nomsFichiers,proposerFormat,table,vide,type Lien,type Source,type Table,type Document,type Valeur} from '../moteur/liste.ts'
  import avenant from '../../exemples/modele-avenant-fictif.docx'
  import liste from '../../exemples/liste-salaries-fictifs.xlsx'

  const etapes=['Déposer','Associer','Vérifier','Télécharger']
  const TYPE='application/vnd.openxmlformats-officedocument.wordprocessingml.document'
  // Redemandé à chaque ouverture : la page ne conserve rien dans le navigateur.
  let lu=$state(false), accepte=$state(false)
  let etape=$state(0), erreur=$state(''), occupe=$state(''), choisi=$state(0), motif=$state(''), confirme=$state(false)
  let modele=$state.raw<Modele|null>(null)
  let sources=$state.raw<Source[]>([]), nomListe=$state(''), feuille=$state(0)
  let t=$state.raw<Table|null>(null)
  let liens=$state<Lien[]>([])
  // Choix explicites de l'utilisateur ; sinon une ligne est retenue quand elle est complète et visible dans Excel.
  let choix=$state<Record<number,boolean>>({})
  let docs=$derived(t?documents(t,liens):[])
  const retenu=(d:Document)=>choix[d.index]??(!d.manques.length&&!d.masquee)
  let retenus=$derived(docs.filter(retenu))
  let masquees=$derived(docs.filter(d=>d.masquee).length)
  let forces=$derived(retenus.filter(d=>d.manques.length).length)
  let aFaire=$derived(liens.filter(l=>l.colonne===-1||l.colonne===-2&&!l.fixe.trim()))
  let motifFaux=$derived(t?motifInvalide(motif,t,liens):[])
  let noms=$derived(t?nomsFichiers(motif,t,retenus):[])
  let courant=$derived(docs[choisi])
  let colonnesNom=$derived(t?t.titres.flatMap((x,i)=>/^(nom|prenom|nom prenom|nom complet|matricule|salarie|collaborateur)$/.test(cle(x))?[i]:[]).slice(0,3):[])
  let alerte=$derived(!!modele?.alertes.length||forces>0)
  const texte=(v?:Valeur)=>v instanceof Date?v.toLocaleDateString('fr-FR',{timeZone:'UTC'}):String(v??'')
  const personne=(index:number)=>(colonnesNom.length?colonnesNom:[0]).map(i=>texte(t!.lignes[index]![i])).filter(Boolean).join(' ')||'Ligne sans nom'

  function aller(n:number){
    etape=n;erreur='';confirme=false
    if(n===2)choisi=0
    window.scrollTo(0,0)
    document.querySelector<HTMLElement>('main')?.focus()
  }
  function relier(){
    choix={};choisi=0
    if(!modele||!t)return
    liens=associer(modele.reperes,t)
    const titre=(...cs:string[])=>t!.titres.find(x=>cs.includes(cle(x)))
    motif=[modele.base.replace(/[{}]/g,''),...[titre('nom','nom complet','nom prenom','salarie'),titre('prenom')].filter(Boolean).map(x=>'{'+x+'}')].join('_')
    // Homonymes : le matricule distingue mieux les fichiers qu'un « (2) ».
    const matricule=titre('matricule')
    if(matricule&&nomsFichiers(motif,t,documents(t,[])).some(n=>/ \(\d+\)\.docx$/.test(n)))motif+='_{'+matricule+'}'
  }
  function chargerModele(octets:Uint8Array,nom:string){
    const m=ouvrirModele(octets,nom)
    if(!m.reperes.length)throw new ErreurModele('Aucun repère trouvé dans ce modèle. Dans Word, écrivez par exemple {Nom} à l’endroit où le nom doit apparaître.'+(m.alertes.length?' '+m.alertes.join(' '):''))
    modele=m;relier()
  }
  function chargerListe(s:Source[],nom:string){
    const i=s.findIndex(x=>table(x).lignes.length)
    if(i<0)throw Error()
    sources=s;nomListe=nom;feuille=i;t=table(s[i]!);relier()
  }
  async function ouvrir(fichier:File|undefined,quoi:'modele'|'liste'){
    if(!fichier||occupe)return
    occupe='Lecture en cours…';erreur=''
    try{
      const octets=await fichier.arrayBuffer()
      if(quoi==='modele')chargerModele(new Uint8Array(octets),fichier.name)
      else if(/\.csv$/i.test(fichier.name))chargerListe([{sheet:'Données',data:csv(octets)}],fichier.name)
      else if(/\.xlsx$/i.test(fichier.name))chargerListe(completer(new Uint8Array(octets),await lire(octets) as Source[]),fichier.name)
      else throw Error()
    }catch(e){
      erreur=e instanceof ErreurModele?e.message:quoi==='modele'?'Modèle illisible. Enregistrez-le de nouveau en .docx depuis Word.':'Liste illisible, vide ou protégée. Ouvrez-la dans Excel et enregistrez-la en .xlsx sans mot de passe, avec une ligne de titres suivie de vos salariés.'
    }finally{occupe=''}
  }
  const octets=(b64:string)=>Uint8Array.from(atob(b64),c=>c.charCodeAt(0))
  async function exemple(){
    chargerModele(octets(avenant),'Avenant fictif.docx')
    chargerListe(completer(octets(liste),await lire(octets(liste).buffer) as Source[]),'liste-salaries-fictifs.xlsx')
    aller(1)
  }
  function telecharger(blob:Blob,nom:string){
    const lien=document.createElement('a')
    lien.href=URL.createObjectURL(blob);lien.download=nom;lien.click()
    setTimeout(()=>URL.revokeObjectURL(lien.href),10000)
  }
  function unSeul(){
    if(!modele||!courant)return
    telecharger(new Blob([produire(modele,courant.valeurs) as BlobPart],{type:TYPE}),nomsFichiers('Essai_'+motif,t!,[courant])[0]!)
  }
  async function tout(){
    if(!modele||occupe||!retenus.length)return
    erreur=''
    try{
      const morceaux:BlobPart[]=[]
      const zip=new Zip((e,donnees)=>{if(e)throw e;morceaux.push(donnees as BlobPart)})
      for(let i=0;i<retenus.length;i++){
        if(i%10===0){occupe=`Création du document ${i+1} sur ${retenus.length}…`;await new Promise(r=>setTimeout(r))}
        const entree=new ZipPassThrough(noms[i]!)
        zip.add(entree);entree.push(produire(modele,retenus[i]!.valeurs),true)
      }
      zip.end()
      telecharger(new Blob(morceaux,{type:'application/zip'}),'documents.zip')
    }catch{erreur='Création impossible. Réessayez avec moins de lignes à la fois ou un modèle plus léger.'}
    finally{occupe=''}
  }
</script>

{#snippet zone(quoi:'modele'|'liste',titre:string,aide:string,accept:string,pret:string)}
  <label class={{zone:true,pret:!!pret}} ondragover={e=>e.preventDefault()} ondrop={e=>{e.preventDefault();void ouvrir(e.dataTransfer?.files[0],quoi)}}>
    <strong>{titre}</strong>
    <small>{pret||aide}</small>
    <span class={pret?'secondaire':'primaire'}>{pret?'Changer de fichier':'Choisir un fichier'}</span>
    <input class="invisible" type="file" {accept} disabled={!!occupe} onchange={e=>{void ouvrir(e.currentTarget.files?.[0],quoi);e.currentTarget.value=''}}/>
  </label>
{/snippet}

<header><div class="barre">
  <strong class="logo"><i></i>Série RH</strong>
  <span class="prive"><svg width="18" height="20" viewBox="0 0 18 20" fill="none" stroke="currentColor" stroke-width="1.7" aria-hidden="true"><rect x="3" y="8" width="12" height="10" rx="2"/><path d="M5 8V6a4 4 0 0 1 8 0v2M9 12v3"/></svg>Vos fichiers ne quittent pas ce poste.</span>
</div></header>
<main tabindex="-1">
  {#if !accepte}
    <section class="reserves">
      <h1>Avant de commencer</h1>
      <p>Série RH est un outil gratuit, fourni en l’état et sans garantie. Lisez ces réserves avant de l’utiliser.</p>
      <ul>
        <li><strong>Relisez chaque document avant de le signer ou de l’envoyer.</strong> L’outil recopie votre liste : une erreur dans Excel devient une erreur dans le document.</li>
        <li><strong>Vous répondez du contenu de vos modèles.</strong> L’outil ne vérifie ni les clauses, ni les mentions obligatoires, ni votre convention collective.</li>
        <li><strong>Les documents contiennent des données personnelles.</strong> Il vous revient de les ranger, de les transmettre et de les supprimer dans le respect du RGPD.</li>
        <li><strong>L’outil ne donne pas de conseil juridique.</strong> Les modèles fournis sont fictifs et servent seulement à l’essai. En cas de doute, demandez à un juriste.</li>
      </ul>
      <h2>Limite de responsabilité</h2>
      <p>Série RH est utilisé sous la seule responsabilité de son utilisateur. Dans les limites permises par la loi, Xavier Massy ne pourra en aucun cas être tenu responsable d’une erreur générée par cet outil, ni de ses conséquences : donnée absente ou inexacte, document incomplet, document remis à la mauvaise personne, clause inadaptée, perte ou divulgation de données.</p>
      <label class="validation"><input type="checkbox" bind:checked={lu}/> J’ai lu ces réserves et je les accepte</label>
      <footer><a href="aide/guide-utilisateur.html" target="_blank" rel="noopener">Lire le guide utilisateur</a><button class="primaire" disabled={!lu} onclick={()=>{accepte=true;aller(0)}}>Commencer</button></footer>
    </section>
  {:else}
    <ol>{#each etapes as nom,i}<li class={{fait:i<etape}} aria-current={i===etape?'step':undefined}><b>{i<etape?'✓':i+1}</b>{nom}</li>{/each}</ol>
    {#if erreur}<p class="attention" role="alert">{erreur}</p>{/if}
    {#if occupe}<p role="status">{occupe}</p>{/if}

    {#if etape===0}
      <section class="depot">
        <h1>Un document par salarié</h1>
        <p>Déposez votre modèle Word et votre liste Excel. Vos fichiers d’origine ne sont pas modifiés.</p>
        <div class="zones">
          {@render zone('modele','1. Votre modèle Word','Un .docx avec des repères comme {Nom}','.docx',modele?modele.base+' · '+modele.reperes.length+' repère'+(modele.reperes.length>1?'s':''):'')}
          {@render zone('liste','2. Votre liste de salariés','Excel (.xlsx) ou CSV, une ligne par personne','.xlsx,.csv',t?nomListe+' · '+t.lignes.length+' ligne'+(t.lignes.length>1?'s':''):'')}
        </div>
        {#if modele&&t}<button class="primaire" disabled={!!occupe} onclick={()=>aller(1)}>Associer les repères →</button>
        {:else}<button class="lien" disabled={!!occupe} onclick={exemple}>Essayer avec un exemple <span aria-hidden="true">→</span></button>{/if}
      </section>

    {:else if modele&&t&&etape===1}
      <h1>Associez les repères</h1>
      <p>Chaque repère du modèle reçoit une colonne de votre liste, ou un texte identique pour tous.</p>
      <div class="ligne">
        {#if sources.length>1}<label>Feuille <select bind:value={feuille} onchange={()=>{t=table(sources[feuille]!);relier()}}>{#each sources as s,i}<option value={i}>{s.sheet}</option>{/each}</select></label>{/if}
        <label>Ligne des titres <select value={t.entete} onchange={e=>{t=table(sources[feuille]!,+e.currentTarget.value);relier()}}>
          {#each sources[feuille]!.data.slice(0,30) as l,i}<option value={i}>Ligne {i+1} · {l.filter(v=>!vide(v)).slice(0,4).map(texte).join(', ').slice(0,45)}</option>{/each}
        </select></label>
        <span>{t.lignes.length} ligne{t.lignes.length>1?'s':''}{t.totaux?' · '+t.totaux+' ligne'+(t.totaux>1?'s':'')+' de total ignorée'+(t.totaux>1?'s':''):''}</span>
      </div>
      <div class="defile"><table><thead><tr><th>Repère</th><th>Valeur</th><th>Format</th><th>Exemple</th></tr></thead><tbody>
        {#each liens as l,i}
          <tr><th>{'{'+l.titre+'}'}</th>
            <td><select class={{inconnu:l.colonne===-1}} aria-label={'Valeur de '+l.titre} value={l.colonne} onchange={e=>{const c=+e.currentTarget.value;liens[i]!.colonne=c;liens[i]!.format=c<0?'Texte':proposerFormat(t!,c)}}>
                <option value={-1}>À décider</option>
                <option value={-2}>Même texte pour tous</option>
                {#each t.titres as x,j}{#if x}<option value={j}>Colonne {x}</option>{/if}{/each}
              </select>
              {#if l.colonne===-2}<input aria-label={'Texte pour '+l.titre} placeholder="Texte à écrire" bind:value={liens[i]!.fixe}/>{/if}</td>
            <td>{#if l.colonne>=0}<select aria-label={'Format de '+l.titre} bind:value={liens[i]!.format}>{#each formats as x}<option>{x}</option>{/each}</select>{/if}</td>
            <td>{docs.find(d=>d.valeurs.get(l.cle))?.valeurs.get(l.cle)??''}</td></tr>
        {/each}
      </tbody></table></div>
      {#if aFaire.length}<p class="attention" role="status">À compléter : {aFaire.map(l=>'{'+l.titre+'}').join(', ')}</p>{/if}
      <footer><button onclick={()=>aller(0)}>← Retour</button><button class="primaire" disabled={!!aFaire.length} onclick={()=>aller(2)}>Vérifier les documents →</button></footer>

    {:else if modele&&t&&etape===2}
      <h1>Vérifiez les documents</h1>
      {#if modele.alertes.length}<div class="attention"><strong>À corriger dans votre modèle</strong>{#each modele.alertes as a}<p>{a}</p>{/each}</div>{/if}
      <p>{retenus.length} document{retenus.length>1?'s':''} à créer sur {docs.length} ligne{docs.length>1?'s':''}. Les lignes incomplètes sont écartées : complétez votre liste, ou cochez-les pour laisser l’emplacement vide.{#if masquees}{' '}{masquees>1?`${masquees} lignes masquées dans Excel sont aussi écartées : cochez celles que vous voulez créer.`:'Une ligne masquée dans Excel est aussi écartée : cochez-la si vous voulez la créer.'}{/if}</p>
      <div class="colonnes">
        <div class="personnes"><table><thead><tr><th>Créer</th><th>Salarié</th><th>À savoir</th></tr></thead><tbody>
          {#each docs as d}
            <tr class={{choisi:d.index===choisi}}>
              <td><input type="checkbox" aria-label={'Créer le document de '+personne(d.index)} checked={retenu(d)} onchange={e=>{choix[d.index]=e.currentTarget.checked;confirme=false}}/></td>
              <td><button class="nom" aria-pressed={d.index===choisi} onclick={()=>choisi=d.index}>{personne(d.index)}</button></td>
              <td>{#if d.manques.length}<span class="manque">Manque : {d.manques.join(', ')}</span>{/if}{#if d.masquee}<span class="manque">Ligne masquée dans Excel</span>{/if}</td>
            </tr>
          {/each}
        </tbody></table></div>
        {#if courant}<section class="feuille" aria-label="Aperçu du texte">
          <div class="ligne"><strong>{personne(courant.index)}</strong><button onclick={unSeul}>Télécharger ce document seul</button></div>
          {#each apercu(modele,courant.valeurs) as p}<p>{#each p as x}{#if x.repere}<mark class={{manque:!x.texte}}>{x.texte||'{'+x.repere+'} vide'}</mark>{:else}{x.texte}{/if}{/each}</p>{/each}
          <small>Aperçu du texte seul. Votre mise en page apparaît dans Word.</small>
        </section>{/if}
      </div>
      {#if alerte}<label class="validation"><input type="checkbox" bind:checked={confirme}/> J’ai vérifié {modele.alertes.length?'les alertes du modèle':''}{modele.alertes.length&&forces?' et ':''}{forces?(forces>1?`les ${forces} documents incomplets que j’ai cochés`:'le document incomplet que j’ai coché'):''}</label>{/if}
      <footer><button onclick={()=>aller(1)}>← Retour</button><button class="primaire" disabled={!retenus.length||alerte&&!confirme} onclick={()=>aller(3)}>Nommer et télécharger →</button></footer>

    {:else if t}
      <section class="depot">
        <h1>{retenus.length>1?`Vos ${retenus.length} documents sont prêts`:'Votre document est prêt'}</h1>
        <p>Choisissez le nom des fichiers. Vous pouvez utiliser les titres de votre liste entre accolades.</p>
        <label class="motif">Nom des fichiers <input bind:value={motif}/></label>
        {#if motifFaux.length}<p class="attention">Titre inconnu dans le nom : {motifFaux.map(x=>'{'+x+'}').join(', ')}</p>
        {:else}<p>Par exemple : <strong>{noms[0]}</strong></p>{/if}
        <p class="attention">Relisez chaque document avant de le signer ou de l’envoyer. Ils contiennent des données personnelles : rangez-les dans un dossier à accès limité.</p>
        <button class="primaire" disabled={!!occupe||!!motifFaux.length} onclick={tout}>Télécharger documents.zip</button>
        <footer><button onclick={()=>aller(2)}>← Retour</button><button onclick={()=>{modele=null;t=null;sources=[];liens=[];aller(0)}}>Nouvelle série</button></footer>
      </section>
    {/if}
    <p class="aide"><a href="aide/guide-utilisateur.html" target="_blank" rel="noopener">Guide utilisateur</a> · <a href="aide/guide-utilisateur.html#reserves" target="_blank" rel="noopener">Réserves et responsabilité</a></p>
  {/if}
</main>
