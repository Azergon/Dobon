const fs=require('fs'),vm=require('vm'),crypto=require('crypto'),assert=require('assert');
const schema=JSON.parse(fs.readFileSync('database/schema.json'));
class Sheet{
 constructor(h){this.rows=[h];this.width=h.length;this.max=1000;}
 getLastColumn(){return this.width}getLastRow(){return this.rows.length}getMaxRows(){return this.max}insertRowsAfter(_,n){this.max+=n}
 getRange(r,c,n,w){return {getValues:()=>Array.from({length:n},(_,i)=>Array.from({length:w},(_,j)=>this.rows[r-1+i]?.[c-1+j]??'')),setValues:vs=>{vs.forEach((v,i)=>{this.rows[r-1+i]=v.map(x=>typeof x==='string'&&x[0]==="'"?x.slice(1):x)});}}}
}
const books=Object.fromEntries(Object.entries(schema).map(([k,v])=>[k,Object.fromEntries(Object.entries(v).map(([n,h])=>[n,new Sheet(h)]))]));
const ctx={console,SpreadsheetApp:{openById:id=>({getSheetByName:n=>books[id==='mock-players'?'PLAYERS':'GAMES'][n]}),flush(){}},Utilities:{computeDigest:(a,s)=>[...crypto.createHash('sha256').update(s).digest()],DigestAlgorithm:{SHA_256:'sha'},Charset:{UTF_8:'utf8'}},LockService:{getScriptLock:()=>({tryLock:()=>true,releaseLock(){}})},PropertiesService:{getScriptProperties:()=>({getProperty:k=>({DOBON_ENROLLMENT_CODE:'test-invite',DOBON_PLAYERS_ID:'mock-players',DOBON_GAMES_ID:'mock-games'})[k]||null})}};
vm.createContext(ctx);vm.runInContext(fs.readFileSync('backend/Code.gs','utf8'),ctx);
const pid='J-TEST1234567890',mid=pid+'_match',token='a'.repeat(64),now=new Date().toISOString();
const req={player_id:pid,token,batch_id:pid+'_batch',enrollment_code:'test-invite',profile:{pseudo:'Achraf',xp_committed:42,matches_started:1,current_game_id:mid,preferences_json:{universe:'2'}},games:[{row:{game_id:mid,revision:1,current_round:1,human_count:1,status:'ACTIVE',configured_rounds:10,mode:'classic',created_at:now,deck_remaining:1,discard_count:1},participants:[{seat:0,player_id:pid,pseudo:'Achraf',status:'IN_GAME'},{seat:1,pseudo:'Ren',status:'IN_GAME'}],state:{deck:[{id:'a',type:'number',value:3}],discard:[{id:'b',type:'number',value:7}],players:[{id:0,hand:[{id:'c',type:'number',value:6}]}]}}],rounds:[],events:[{scope:'game',event_id:pid+'_e1',game_id:mid,round_no:1,action:'card_played',client_at:now,actor_seat:'0'}]};
assert.equal(ctx.verifyDobonSchema_().PLAYERS.length,18);
assert.equal(ctx.syncDobon({...req,enrollment_code:'wrong'}).error,'REGISTRATION_CLOSED');
assert.equal(ctx.syncDobon(req).ok,true);
assert.equal(ctx.syncDobon(req).duplicate,true);
assert.equal(books.GAMES.game_actions.rows.length,2);
assert.equal(books.GAMES.card_instances.rows.length,4);
assert.equal(books.PLAYERS.players.rows[1][schema.PLAYERS.players.indexOf('xp_total')],0);
assert.equal(ctx.getDobonArchive({...req,match_id:mid}).state.players[0].hand[0].id,'c');
assert.equal(ctx.getDobonArchive({...req,token:'b'.repeat(64),match_id:mid}).ok,false);
assert.equal(ctx.getDobonArchive({...req,match_id:'J-OTHER_match'}).ok,false);
assert.equal(ctx.syncDobon({...req,batch_id:pid+'_bad',token:'b'.repeat(64)}).ok,false);
console.log('PASS schema, enrollment, auth isolation, idempotency, card archive, readback, ranked XP protection');
