// Construction sans composant natif : Smart App Control bloque celui de Vite sur ce PC.
import {createHash} from 'node:crypto'
import {copyFileSync,cpSync,mkdirSync,readFileSync,writeFileSync} from 'node:fs'
import {stripTypeScriptTypes} from 'node:module'
import {rollup} from '@rollup/wasm-node'
import resolve from '@rollup/plugin-node-resolve'
import commonjs from '@rollup/plugin-commonjs'
import {compile} from 'svelte/compiler'

const sources={
  name:'sources',
  load(id){if(/\.(docx|xlsx)$/.test(id))return 'export default '+JSON.stringify(readFileSync(id).toString('base64'))},
  transform(code,id){
    if(id.endsWith('.svelte')){
      const {js,warnings}=compile(code,{filename:id,generate:'client',css:'injected'})
      for(const w of warnings)this.warn(w.message)
      return js
    }
    if(id.endsWith('.ts'))return {code:stripTypeScriptTypes(code),map:null}
  }
}
const lot=await rollup({
  input:'src/main.ts',
  plugins:[sources,resolve({browser:true,exportConditions:['svelte','browser','production']}),commonjs()],
  onwarn(w){if(w.code!=='CIRCULAR_DEPENDENCY')throw Error(w.message)}
})
const {output}=await lot.generate({format:'iife'})
const script=output[0].code.replace(/\r\n?/g,'\n').replace(/<\/script/gi,'<\\/script')
const style=readFileSync('src/styles.css','utf8')
const empreinte=createHash('sha256').update(script).digest('base64')
const html=`<!doctype html>
<html lang="fr">
<head>
<meta charset="UTF-8">
<meta http-equiv="Content-Security-Policy" content="default-src 'none'; connect-src 'none'; form-action 'none'; base-uri 'none'; script-src 'sha256-${empreinte}'; style-src 'unsafe-inline'; img-src data:; font-src data:">
<meta name="viewport" content="width=device-width, initial-scale=1">
<title>Série RH · Un document par salarié</title>
<style>${style}</style>
</head>
<body><div id="app"></div><script>${script}</script></body>
</html>
`
mkdirSync('dist',{recursive:true}) // jamais de suppression : la synchronisation du PC crée des doublons
cpSync('public','dist',{recursive:true})
cpSync('exemples','dist/exemples',{recursive:true})
copyFileSync('LICENSE','dist/LICENCE.txt')
writeFileSync('dist/serie-rh.html',html)
console.log('dist/serie-rh.html',Math.round(html.length/1024)+' Ko')
