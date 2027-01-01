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

ctx.Utilities.getUuid=()=>crypto.randomUUID();
ctx.CacheService={getScriptCache:()=>({get:()=>null,put(){}})};
const users={},tokens={};let serial=0;
ctx.firebase_=(method,payload)=>{
 if(method==='signUp'){if(users[payload.email])throw Error('AUTH_FAILED');users[payload.email]={localId:'uid'+(++serial),email:payload.email,password:payload.password,emailVerified:false};}
 if(method==='signUp'||method==='signInWithPassword'){const u=users[payload.email];if(!u||u.password!==payload.password)throw Error('AUTH_FAILED');const idToken='token_'+u.localId+'x'.repeat(60);tokens[idToken]=u;return {localId:u.localId,idToken,refreshToken:'refresh_'+u.localId};}
 if(method==='lookup'){if(!tokens[payload.idToken])throw Error('AUTH_FAILED');return {users:[tokens[payload.idToken]]};}
 if(method==='sendOobCode')return {};
 throw Error('AUTH_FAILED');
};
function register(name){const email=name.toLowerCase()+'@example.invalid',password='not-a-real-password-123';const r=ctx.authApi_({op:'auth_register',username:name,email,password});assert(r.ok);assert.equal(ctx.authApi_({op:'auth_login',username:name,password}).error,'EMAIL_UNVERIFIED');users[email].emailVerified=true;const x=ctx.authApi_({op:'auth_login',username:name,password});assert(x.ok);return x;}
const a=register('TestAlpha'),b=register('TestBravo'),c=register('TestCharlie');assert.notEqual(a.profile.player_id,b.profile.player_id);
assert(!JSON.stringify(books.PLAYERS).includes('not-a-real-password-123'));
const call=(who,op,fields={})=>ctx.accountDispatch_({op,id_token:who.id_token,...fields});
const l=call(a,'lobby_create',{name:'Test Room',max_players:2,hand:6,rounds:2}).lobby;
assert.equal(call(b,'lobby_list').lobbies[0].id,l.id);
assert.throws(()=>call(a,'network_start',{lobby_id:l.id}),/NOT_READY/);
assert(call(b,'lobby_join',{lobby_id:l.id}).ok);
assert.throws(()=>call(c,'lobby_join',{lobby_id:l.id}),/LOBBY_FULL/);
for(const who of [a,b])assert(call(who,'lobby_ready',{lobby_id:l.id,ready:true}).ok);
const g=call(a,'network_start',{lobby_id:l.id}).game;
assert.equal(g.hand.length,6);assert.equal(g.players[1].count,6);assert(!('hand' in g.players[1]));assert(!('deck' in g));
const bg=call(b,'network_get',{match_id:g.id}).game;assert.equal(bg.hand.length,6);assert(bg.hand.every(x=>!g.hand.some(y=>y.id===x.id)));
assert.throws(()=>call(c,'network_get',{match_id:g.id}),/NOT_MEMBER/);
assert.throws(()=>call(b,'network_move',{match_id:g.id,version:g.version,action:'draw'}),/INVALID_MOVE/);
const moved=call(a,'network_move',{match_id:g.id,version:g.version,action:'draw'}).game;
assert.equal(moved.hand.length,7);assert.equal(moved.version,2);
assert.equal(call(a,'network_move',{match_id:g.id,version:g.version,action:'draw'}).error,'VERSION_CONFLICT');
const passed=call(a,'network_move',{match_id:g.id,version:moved.version,action:'pass'}).game;assert.equal(passed.current,1);
assert.equal(call(b,'network_get',{match_id:g.id}).game.version,3);
assert.equal(call(a,'profile_get').history[0].match_id,g.id);assert.equal(call(c,'profile_get').history.length,0);
assert.equal(books.GAMES.card_instances.rows.length,101);
console.log('PASS mock Firebase registration, verification, secure profile, lobby, private hands, turns, versioning, persisted 100 cards, match recovery');
