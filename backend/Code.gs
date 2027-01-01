/** DOBON API v1 — private local-game archive and profile sync.
 *  Native Sheets only. Local results are UNVERIFIED, never ranked.
 *  Public deployment is disabled until explicitly approved by the owner.
 */
const DB_ = Object.freeze({
  get PLAYERS(){return requiredProperty_('DOBON_PLAYERS_ID');},
  get GAMES(){return requiredProperty_('DOBON_GAMES_ID');},
  ORIGIN:'https://azergon.github.io', VERSION:'2.0.0', ENGINE:'57',
  MAX_BODY:900000, CHUNK:28000
});
function requiredProperty_(name){
  const value=PropertiesService.getScriptProperties().getProperty(name);
  if(!value)throw Error('MISSING_CONFIGURATION');return value;
}
function doGet() {
  return ContentService.createTextOutput(JSON.stringify({ok:true,service:'DOBON API',version:DB_.VERSION,mode:'account_network_beta'})).setMimeType(ContentService.MimeType.JSON);
}
function doPost(e) {
  const params=e&&e.parameter||{};
  const nonce=String(params.nonce||'');
  let result={ok:false,error:'INVALID_REQUEST'};
  try {
    if(!/^[a-zA-Z0-9_-]{16,100}$/.test(nonce)) throw Error('INVALID_REQUEST');
    const raw=String(params.payload||'');
    if(raw.length>DB_.MAX_BODY) throw Error('PAYLOAD_TOO_LARGE');
    const request=JSON.parse(raw);
    try{result=request.op==='archive'?getDobonArchive(request):request.op&&request.op!=='sync'?accountDispatch_(request):syncDobon(request);}catch(ex){const safe=['AUTH_FAILED','EMAIL_UNVERIFIED','INVALID_USERNAME','INVALID_EMAIL','PASSWORD_POLICY','USERNAME_UNAVAILABLE','REGISTRATION_FAILED','RETRY_LATER','BUSY','ALREADY_IN_LOBBY','INVALID_NAME','LOBBY_UNAVAILABLE','NOT_MEMBER','LOBBY_FULL','MISSING_CONFIGURATION','NOT_READY','INVALID_MOVE','STATE_UNAVAILABLE','VERSION_CONFLICT','STATE_TOO_LARGE'];result={ok:false,error:safe.includes(ex.message)?ex.message:'INVALID_OR_STORAGE_ERROR'};} result.batch_id=String(request.batch_id||'').slice(0,160);
  } catch(err) { result={ok:false,error:'INVALID_REQUEST'}; }
  // Explicit destination; no secret, hidden hands or other player details in sync ACK.
  const ack=JSON.stringify(Object.assign({type:'DOBON_SYNC_ACK',nonce:nonce}, result))
      .replace(/</g,'\\u003c').replace(/\u2028/g,'\\u2028').replace(/\u2029/g,'\\u2029');
  return HtmlService.createHtmlOutput('<!doctype html><meta charset="utf-8"><script>const ack='+ack+';window.top.postMessage(ack,'+JSON.stringify(DB_.ORIGIN)+');<\/script>')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}
function now_(){return new Date().toISOString();}
function str_(v,n){return String(v==null?'':v).slice(0,n||160);}
function int_(v,min,max){v=Number(v);return Number.isFinite(v)?Math.max(min,Math.min(max,Math.trunc(v))):min;}
function id_(v){v=String(v||'');if(!/^[A-Za-z0-9_-]{1,160}$/.test(v))throw Error('INVALID_ID');return v;}
function own_(v,pid){v=id_(v);if(!v.startsWith(pid+'_'))throw Error('NOT_OWNED');return v;}
function list_(v,n){if(!Array.isArray(v)||v.length>n)throw Error('BAD_LIST');return v;}
function time_(v,fallback){const t=Date.parse(v);return Number.isFinite(t)?new Date(t).toISOString():fallback||now_();}
function json_(v){const s=JSON.stringify(v===undefined?null:v);if(s.length>48000)throw Error('CELL_TOO_LARGE');return s;}
function safeCell_(v){return typeof v==='string'&&/^[=+\-@\t\r]/.test(v)?"'"+v:v==null?'':v;}
function hash_(s){return Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256,String(s),Utilities.Charset.UTF_8).map(x=>('0'+((x+256)%256).toString(16)).slice(-2)).join('');}
function equal_(a,b){a=String(a);b=String(b);let d=a.length^b.length;for(let i=0;i<Math.max(a.length,b.length);i++) d|=(a.charCodeAt(i)||0)^(b.charCodeAt(i)||0);return d===0;}
function clean_(v,depth){
  if(v===null||typeof v==='boolean')return v;
  if(typeof v==='number')return Number.isFinite(v)?v:null;
  if(typeof v==='string')return /^data:|^blob:/i.test(v)?'':str_(v,500);
  if((depth||0)>10)return null;
  if(Array.isArray(v))return v.slice(0,1000).map(x=>clean_(x,(depth||0)+1));
  if(v&&typeof v==='object'){
    const o={};Object.keys(v).slice(0,200).forEach(k=>{if(!/^(?:__proto__|constructor|prototype)$|token|password|secret|avatar|image|audio|src|url|base64/i.test(k))o[str_(k,100)]=clean_(v[k],(depth||0)+1);});return o;
  }return null;
}
function Store_(){
  this.books={};this.tables={};
}
Store_.prototype.table=function(book,name){
  const key=book+'/'+name;if(this.tables[key])return this.tables[key];
  const ss=this.books[book]||(this.books[book]=SpreadsheetApp.openById(DB_[book]));
  const sh=ss.getSheetByName(name);if(!sh)throw Error('SCHEMA_MISSING');
  const width=sh.getLastColumn(), rows=sh.getRange(1,1,Math.max(1,sh.getLastRow()),width).getValues();
  const head=rows.shift().map(String);
  if(!head.length||head.some(x=>!x)||new Set(head).size!==head.length)throw Error('SCHEMA_INVALID');
  return this.tables[key]={sh:sh,head:head,rows:rows,dirty:new Set()};
};
Store_.prototype.find=function(book,name,keys){
  const t=this.table(book,name),fields=Object.keys(keys),idx=fields.map(k=>t.head.indexOf(k));if(idx.some(x=>x<0))throw Error('SCHEMA_INVALID');
  const i=t.rows.findIndex(r=>idx.every((j,n)=>String(r[j])===String(keys[fields[n]])));
  if(i<0)return null;return Object.fromEntries(t.head.map((k,j)=>[k,t.rows[i][j]]));
};
Store_.prototype.upsert=function(book,name,keys,fields,insertOnly){
  const t=this.table(book,name),ks=Object.keys(keys),idx=ks.map(k=>t.head.indexOf(k));if(idx.some(x=>x<0))throw Error('SCHEMA_INVALID');
  let i=t.rows.findIndex(r=>idx.every((j,n)=>String(r[j])===String(keys[ks[n]])));
  if(i>=0&&insertOnly)return false;
  if(i<0){i=t.rows.length;t.rows.push(t.head.map(()=>''));}
  const row=t.rows[i];
  Object.entries(Object.assign({},fields,keys)).forEach(([k,v])=>{const j=t.head.indexOf(k);if(j<0)throw Error('SCHEMA_INVALID');row[j]=safeCell_(v);});
  t.dirty.add(i);return true;
};
Store_.prototype.flush=function(){
  // Receipt written LAST. Earlier writes are idempotent on retry.
  Object.keys(this.tables).sort((a,b)=>{const rank=k=>k.endsWith('/sync_outbox')?3:k.endsWith('/lobbies')?2:k.endsWith('/matches')?1:0;return rank(a)-rank(b);}).forEach(k=>{
    const t=this.tables[k],indices=Array.from(t.dirty).sort((a,b)=>a-b);
    if(!indices.length)return;
    const need=t.rows.length+1;if(need>t.sh.getMaxRows())t.sh.insertRowsAfter(t.sh.getMaxRows(),need-t.sh.getMaxRows());
    let start=indices[0],end=start;
    function write(){t.sh.getRange(start+2,1,end-start+1,t.head.length).setValues(t.rows.slice(start,end+1));}
    for(let i=1;i<indices.length;i++){if(indices[i]===end+1)end++;else{write();start=end=indices[i];}}write();
    SpreadsheetApp.flush();
  });
};
function authenticate_(db,r,allowCreate){
  if(r.id_token){const a=firebaseAccount_(db,r.id_token);if(r.player_id&&r.player_id!==a.p.player_id)throw Error('AUTH_FAILED');return a.p.player_id;}
  const pid=id_(r.player_id), token=String(r.token||'');
  if(!/^J-[A-Za-z0-9-]{8,80}$/.test(pid)||!/^[a-f0-9]{64}$/i.test(token))throw Error('AUTH_FAILED');
  const key='device:v1:'+hash_(pid+':'+token), old=db.find('PLAYERS','players',{player_id:pid}), p=r.profile||{}, pseudo=str_(p.pseudo,20).trim();
  if(old){if(!equal_(old.auth_subject,key)||old.account_status!=='ACTIVE')throw Error('AUTH_FAILED');}
  else{
    if(PropertiesService.getScriptProperties().getProperty('DOBON_FIREBASE_API_KEY'))throw Error('REGISTRATION_CLOSED');
    if(!allowCreate||!/^[-\p{L}\p{N} _.'’]{3,20}$/u.test(pseudo))throw Error('AUTH_FAILED');
    // By default a newly deployed API cannot register arbitrary anonymous players.
    const properties=PropertiesService.getScriptProperties(), invite=properties.getProperty('DOBON_ENROLLMENT_CODE');
    if(!invite||!equal_(hash_(String(r.enrollment_code||'')),hash_(invite)))throw Error('REGISTRATION_CLOSED');
    db.upsert('PLAYERS','players',{player_id:pid},{auth_subject:key,pseudo:pseudo,pseudo_normalized:pseudo.toLowerCase(),level:1,xp_total:0,coins:0,gems:0,language:'fr',profile_visibility:'PRIVATE',account_status:'ACTIVE',created_at:now_(),updated_at:now_(),profile_version:1,schema_version:1},true);
  }
  return pid;
}
function syncDobon(r){
  const batch_id=str_(r&&r.batch_id,160), lock=LockService.getScriptLock();
  if(!lock.tryLock(12000))return {ok:false,batch_id:batch_id,error:'BUSY'};
  try{
    if(!r||JSON.stringify(r).length>DB_.MAX_BODY)throw Error('INVALID_REQUEST');
    const db=new Store_(),pid=authenticate_(db,r,true),batch=own_(r.batch_id,pid),tm=now_();
    if(db.find('GAMES','sync_outbox',{outbox_id:batch}))return {ok:true,batch_id:batch,duplicate:true};
    const p=r.profile||{}, old=db.find('PLAYERS','players',{player_id:pid}), prefs=p.preferences_json||{};
    const oldStats=db.find('PLAYERS','player_stats',{player_id:pid,game_mode:'all',stat_scope:'LOCAL_UNVERIFIED'})||{};const high=(key,v,max)=>Math.max(int_(oldStats[key],0,max),int_(v,0,max));
    const pseudo=str_(p.pseudo,20).trim(), profilePatch={updated_at:tm,last_login_at:tm};
    if(!String(old.auth_subject).startsWith('firebase:')&&/^[-\p{L}\p{N} _.'’]{3,20}$/u.test(pseudo)){profilePatch.pseudo=pseudo;profilePatch.pseudo_normalized=pseudo.toLowerCase();}
    db.upsert('PLAYERS','players',{player_id:pid},profilePatch);
    db.upsert('PLAYERS','player_activity',{player_id:pid},{presence_status:'ONLINE',current_match_id:p.current_game_id?own_(p.current_game_id,pid):'',last_seen_at:tm,last_activity_at:tm,client_version:DB_.ENGINE,device_type:'BROWSER',updated_at:tm});
    db.upsert('PLAYERS','player_stats',{player_id:pid,game_mode:'all',stat_scope:'LOCAL_UNVERIFIED'},{
      matches_played:high('matches_played',p.matches_started,10000000),matches_completed:high('matches_completed',p.matches_completed,10000000),matches_won:high('matches_won',p.matches_won,10000000),rounds_won:high('rounds_won',p.rounds_won,10000000),cards_played:high('cards_played',p.cards_played,100000000),ultimate_cards_played:high('ultimate_cards_played',p.ultimate_cards_played,100000000),dobon_made:high('dobon_made',p.dobon_success,10000000),dobon_missed:high('dobon_missed',p.dobon_failed,10000000),dobon_received:high('dobon_received',p.dobon_received,10000000),best_match_score:int_(p.best_match_score,0,10000000),updated_at:tm
    });
    db.upsert('PLAYERS','player_settings',{player_id:pid},{selected_universe:str_(prefs.universe,20),selected_avatar:'avatar'+int_(p.avatar_slot,1,100),sound_enabled:prefs.sound!==false,updated_at:tm});
    // XP/unlocks are reported, not granted; never overwrite trusted inventory, rank or balance.
    db.upsert('PLAYERS','progression_events',{event_id:batch+'_profile'},{player_id:pid,event_type:'LOCAL_PROFILE_SNAPSHOT',source_type:'UNVERIFIED_CLIENT',source_id:batch,stat_deltas_json:json_(clean_({xp:p.xp_committed,level:p.level,achievements:p.achievements_json,missions:p.completed_missions_json,daily:p.daily_missions_json})),created_at:tm,status:'ARCHIVED'},true);
    list_(r.games||[],10).forEach(g=>archiveGame_(db,pid,g,tm));
    list_(r.events||[],100).forEach(ev=>{
      if(!ev||ev.scope!=='game'||!ev.game_id)return;
      const match=own_(ev.game_id,pid),aid=own_(ev.event_id,pid);
      if(!/^(match_started|round_started|card_played|cards_drawn|dobon_failed|dobon_success|initial_card_effect|round_ready|turn_changed|round_completed|match_completed|match_abandoned|match_interrupted|tracking_started_mid_match)$/.test(ev.action))return;
      db.upsert('GAMES','game_actions',{action_id:aid},{request_id:batch,match_id:match,round_id:match+'_r'+int_(ev.round_no,0,100),turn_number:int_(ev.turn_number,0,10000000),actor_match_player_id:match+'_p'+str_(ev.actor_seat,8),action_type:str_(ev.action,60),payload_json:json_(clean_({card_type:ev.card_type,card_value:ev.card_value,family:ev.family,draw_count:ev.draw_count,details:ev.details_json})),action_status:'LOCAL_UNVERIFIED',client_timestamp:time_(ev.client_at,tm),server_timestamp:tm,committed_at:tm},true);
    });
    list_(r.rounds||[],100).forEach(x=>archiveRound_(db,pid,x,tm));
    db.upsert('GAMES','sync_outbox',{outbox_id:batch},{event_type:'LOCAL_ARCHIVE_BATCH',target_player_id:pid,idempotency_key:batch,status:'PROCESSED',attempt_count:1,created_at:tm,processed_at:tm},true);
    db.flush();return {ok:true,batch_id:batch,version:DB_.VERSION};
  }catch(e){console.warn('DOBON sync: '+str_(e.message,80));return {ok:false,batch_id:batch_id,error:['AUTH_FAILED','EMAIL_UNVERIFIED','REGISTRATION_CLOSED','BUSY'].includes(e.message)?e.message:'INVALID_OR_STORAGE_ERROR'};}
  finally{lock.releaseLock();}
}
function archiveGame_(db,pid,g,tm){
  const x=g.row||{}, mid=own_(x.game_id,pid),rev=int_(x.revision,1,10000000),round=int_(x.current_round,1,100),rid=mid+'_r'+round,sid=mid+'_v'+rev;
  const previous=db.find('GAMES','matches',{match_id:mid});
  if(previous&&Number(previous.current_state_version)>rev)return;
  if(x.human_count!==1&&Number(x.human_count)!==1)throw Error('LOCAL_ONLY');
  const status=['ACTIVE','BETWEEN_ROUNDS','FINISHED','ABANDONED'].includes(x.status)?x.status:'ABANDONED';
  const opt=clean_(x.settings_json||{}),members=list_(g.participants||[],6);
  db.upsert('GAMES','matches',{match_id:mid},{creator_player_id:pid,game_mode:str_(x.mode,30),engine_version:DB_.ENGINE,schema_version:1,ruleset_id:'LOCAL_UNVERIFIED',status:status,player_count:members.length,total_rounds:int_(x.configured_rounds,1,100),current_round_number:round,current_round_id:rid,current_state_version:rev,rules_json:json_(opt),created_at:time_(x.created_at,tm),started_at:time_(x.created_at,tm),finished_at:x.finished_at?time_(x.finished_at,tm):'',last_activity_at:tm,result_type:'LOCAL_UNVERIFIED'});
  db.upsert('GAMES','rounds',{round_id:rid},{match_id:mid,round_number:round,status:status,total_turns:int_(x.turn_number,0,10000000),final_deck_count:int_(x.deck_remaining,0,1000),final_state_version:rev});
  members.forEach(m=>{const seat=int_(m.seat,0,5),mpid=mid+'_p'+seat;
    db.upsert('GAMES','match_players',{match_player_id:mpid},{match_id:mid,player_id:m.player_id===pid?pid:'',bot_id:m.player_id===pid?'':'BOT_'+seat,seat_index:seat,engine_player_id:String(seat),player_type:m.player_id===pid?'HUMAN':'BOT',pseudo_snapshot:str_(m.pseudo,40),status:str_(m.status,30),current_cumulative_score:int_(m.total_score,0,10000000),rounds_won:int_(m.rounds_won,0,100),updated_at:tm});
  });
  const state=g.state?clean_(g.state):null,raw=state?JSON.stringify(state):'',chunks=[];
  if(raw.length>420000)throw Error('STATE_TOO_LARGE');
  for(let i=0;i<raw.length;i+=DB_.CHUNK)chunks.push(raw.slice(i,i+DB_.CHUNK));
  const shash=hash_(raw);
  db.upsert('GAMES','game_state',{snapshot_id:sid},{match_id:mid,round_id:rid,state_version:rev,game_active:status==='ACTIVE',game_phase:status,current_turn_number:int_(x.turn_number,0,10000000),current_player_seat:str_(x.active_seat,8),direction:int_(state&&state.direction||x.direction,-1,1),active_suit:str_(x.active_family,24),deck_count:int_(x.deck_remaining,0,1000),discard_count:int_(x.discard_count,0,1000),pending_draw_count:int_(x.pending_draw,0,1000),dobon_window_open:!!x.dobon_window_open,awaiting_color_selection:!!(state&&state.awaitingColorSelection),awaiting_number_selection:!!(state&&state.awaitingNumberSelection),state_chunk_count:chunks.length,state_hash:shash,engine_version:DB_.ENGINE,schema_version:1,saved_at:tm},true);
  chunks.forEach((v,i)=>db.upsert('GAMES','game_state_chunks',{snapshot_chunk_id:sid+'_c'+i},{snapshot_id:sid,match_id:mid,round_id:rid,state_version:rev,chunk_index:i,chunk_total:chunks.length,payload_json:json_(v),chunk_hash:hash_(v),created_at:tm},true));
  if(state){
    const seen=new Set();
    function cards(zone,owner,arr){
      (Array.isArray(arr)?arr:[]).forEach((c,i)=>{
        if(!c||!c.id)return;const cid=rid+'_c'+hash_(String(c.id)).slice(0,24);
        if(seen.has(cid))return;seen.add(cid);
        db.upsert('GAMES','card_instances',{card_instance_id:cid},{match_id:mid,round_id:rid,card_type:str_(c.type,50),intrinsic_suit:str_(c.printedSuit||c.color,20),effective_suit:str_(c.color,20),card_rank:str_(c.symbol||c.value,20),points:int_(c.value,0,1000),owner_match_player_id:owner,zone:zone,zone_position:i,state_version:rev,card_state_json:json_(c),updated_at:tm});
      });
    }
    cards('DECK','',state.deck);cards('DISCARD','',state.discard);
    (state.players||[]).forEach(p=>{const owner=mid+'_p'+int_(p.id,0,5);cards('HAND',owner,p.hand);cards('PERSONAL_DRAW',owner,p.drawPile);});
  }

}
function archiveRound_(db,pid,x,tm){
  const mid=own_(x.game_id,pid),round=int_(x.round_no,1,100),seat=int_(x.seat,0,5),rid=mid+'_r'+round,mpid=mid+'_p'+seat;
  db.upsert('GAMES','round_scores',{round_score_id:rid+'_p'+seat},{match_id:mid,round_id:rid,round_number:round,match_player_id:mpid,player_id:x.player_id===pid?pid:'',bot_id:x.player_id===pid?'':'BOT_'+seat,is_winner:!!x.is_winner,remaining_card_count:int_(x.remaining_cards,0,1000),hand_points:int_(x.base_penalty,0,10000000),round_score:int_(x.round_score,0,10000000),new_cumulative_score:int_(x.cumulative_score,0,10000000),calculated_at:tm},true);
  if(x.is_winner)db.upsert('GAMES','rounds',{round_id:rid},{match_id:mid,round_number:round,winner_match_player_id:mpid,win_reason:x.dobon_success?'DOBON':'NORMAL',is_dobon:!!x.dobon_success,finished_at:time_(x.finished_at,tm),finalized_at:tm,status:'FINISHED'});
}
function getDobonArchive(r){
  const batch_id=str_(r&&r.batch_id,160);
  try{
    const db=new Store_(),pid=authenticate_(db,r,false),mid=own_(r.match_id,pid),m=db.find('GAMES','matches',{match_id:mid});
    if(!m||m.creator_player_id!==pid)throw Error('NOT_FOUND');
    const sid=mid+'_v'+m.current_state_version,s=db.find('GAMES','game_state',{snapshot_id:sid});
    if(!s||!s.state_chunk_count)throw Error('NO_STATE');
    const t=db.table('GAMES','game_state_chunks'),h=t.head, rows=t.rows.filter(x=>x[h.indexOf('snapshot_id')]===sid).sort((a,b)=>a[h.indexOf('chunk_index')]-b[h.indexOf('chunk_index')]);
    if(rows.length!==Number(s.state_chunk_count))throw Error('INCOMPLETE');
    const data=rows.map((x,i)=>{const v=JSON.parse(x[h.indexOf('payload_json')]);if(Number(x[h.indexOf('chunk_index')])!==i||hash_(v)!==x[h.indexOf('chunk_hash')])throw Error('CORRUPT');return v;}).join('');
    if(hash_(data)!==s.state_hash)throw Error('CORRUPT');
    return {ok:true,batch_id:batch_id,match_id:mid,revision:m.current_state_version,state:JSON.parse(data),status:m.status};
  }catch(e){return {ok:false,batch_id:batch_id,error:'ARCHIVE_UNAVAILABLE'};}
}
// Administrator-only functions end in "_" so google.script.run cannot invoke them.
function verifyDobonSchema_(){
  const names={PLAYERS:['players','player_stats','player_settings','friend_requests','friendships','blocked_players','achievements','player_achievements','missions','player_missions','items','player_inventory','player_decks','player_deck_cards','player_rewards','progression_events','player_activity','reports'],GAMES:['lobbies','lobby_players','lobby_invites','matches','match_players','rounds','game_state','game_state_chunks','card_definitions','card_instances','game_actions','pending_interactions','round_scores','match_results','chat_events','sync_outbox','game_config']};
  const db=new Store_(),result={};
  Object.keys(names).forEach(b=>{result[b]=names[b].map(n=>({sheet:n,columns:db.table(b,n).head.length}));});
  console.log(JSON.stringify(result));return result;
}

/** DOBON account and lobby API v2. Firebase Authentication holds all passwords. */
const ACCOUNT_FIELDS_=['player_id','firebase_uid','username','username_normalized','recovery_email','created_at','updated_at'];
function accountTable_(db){
  const ss=db.books.PLAYERS||(db.books.PLAYERS=SpreadsheetApp.openById(DB_.PLAYERS));
  if(!ss.getSheetByName('account_auth')){
    const sh=ss.insertSheet('account_auth');sh.getRange(1,1,1,ACCOUNT_FIELDS_.length).setValues([ACCOUNT_FIELDS_]);sh.setFrozenRows(1);SpreadsheetApp.flush();
  }
  return db.table('PLAYERS','account_auth');
}
function records_(db,b,n){const t=db.table(b,n);return t.rows.map(row=>Object.fromEntries(t.head.map((k,i)=>[k,row[i]])));}
function username_(v){const s=String(v||'').trim();if(!/^[A-Za-z0-9][A-Za-z0-9_.-]{2,19}$/.test(s)||/^(admin|moderator|dobonadmin)$/i.test(s))throw Error('INVALID_USERNAME');return s;}
function email_(v){const s=String(v||'').trim().toLowerCase();if(s.length>254||!/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(s))throw Error('INVALID_EMAIL');return s;}
function firebase_(method,payload){
  const key=requiredProperty_('DOBON_FIREBASE_API_KEY');
  const url='https://identitytoolkit.googleapis.com/v1/accounts:'+method+'?key='+encodeURIComponent(key);
  const res=UrlFetchApp.fetch(url,{method:'post',contentType:'application/json',payload:JSON.stringify(payload),muteHttpExceptions:true});
  if(res.getResponseCode()!==200)throw Error('AUTH_FAILED');return JSON.parse(res.getContentText());
}
function firebaseRefresh_(refresh){
  const key=requiredProperty_('DOBON_FIREBASE_API_KEY');
  if(typeof refresh!=='string'||refresh.length<10||refresh.length>4096)throw Error('AUTH_FAILED');
  const res=UrlFetchApp.fetch('https://securetoken.googleapis.com/v1/token?key='+encodeURIComponent(key),{method:'post',payload:{grant_type:'refresh_token',refresh_token:refresh},muteHttpExceptions:true});
  if(res.getResponseCode()!==200)throw Error('AUTH_FAILED');const x=JSON.parse(res.getContentText());return {idToken:x.id_token,refreshToken:x.refresh_token,localId:x.user_id};
}
function verifiedFirebase_(idToken,allowUnverified){
  if(typeof idToken!=='string'||idToken.length<50||idToken.length>10000)throw Error('AUTH_FAILED');
  const u=firebase_('lookup',{idToken}).users?.[0];if(!u?.localId||u.disabled)throw Error('AUTH_FAILED');
  if(!allowUnverified&&!u.emailVerified)throw Error('EMAIL_UNVERIFIED');return u;
}
function firebaseAccount_(db,idToken){
  const u=verifiedFirebase_(idToken,false);accountTable_(db);
  const a=db.find('PLAYERS','account_auth',{firebase_uid:u.localId});
  if(!a)throw Error('AUTH_FAILED');const p=db.find('PLAYERS','players',{player_id:a.player_id});
  if(!p||p.account_status!=='ACTIVE'||p.auth_subject!=='firebase:'+u.localId)throw Error('AUTH_FAILED');return {a,p};
}
function publicProfile_(p){return {player_id:p.player_id,pseudo:p.pseudo,avatar_id:p.avatar_id,level:p.level,xp_total:p.xp_total,coins:p.coins,gems:p.gems,rank_id:p.rank_id};}
function accountResponse_(db,auth){const {a,p}=auth;return {profile:publicProfile_(p),username:a.username};}
function throttle_(namespace,value,seconds){
  // Short-lived best-effort per-identifier protection; Firebase also limits auth attempts.
  const c=CacheService.getScriptCache(), k='db2:'+namespace+':'+hash_(String(value)).slice(0,40);
  if(c.get(k))throw Error('RETRY_LATER');c.put(k,'1',seconds);
}
function locked_(fn){const lock=LockService.getScriptLock();if(!lock.tryLock(12000))throw Error('BUSY');try{return fn();}finally{lock.releaseLock();}}
function authApi_(r){
  if(r.op==='auth_register')return locked_(()=>{
    const username=username_(r.username),norm=username.toLowerCase(),email=email_(r.email),pass=String(r.password||'');
    if(pass.length<12||pass.length>128)throw Error('PASSWORD_POLICY');
    throttle_('signup',norm,30);throttle_('signup-email',email,30);
    const db=new Store_();accountTable_(db);if(db.find('PLAYERS','account_auth',{username_normalized:norm}))throw Error('USERNAME_UNAVAILABLE');
    // Recover an orphan Firebase account if a previous Sheets write failed, only after proving the password.
    let x;try{x=firebase_('signUp',{email,password:pass,returnSecureToken:true});}catch(e){x=firebase_('signInWithPassword',{email,password:pass,returnSecureToken:true});}
    if(!x.localId||db.find('PLAYERS','account_auth',{firebase_uid:x.localId}))throw Error('REGISTRATION_FAILED');
    const pid='J-'+Utilities.getUuid().replace(/-/g,'').slice(0,24).toUpperCase(), tm=now_();
    db.upsert('PLAYERS','players',{player_id:pid},{auth_subject:'firebase:'+x.localId,pseudo:username,pseudo_normalized:norm,level:1,xp_total:0,coins:0,gems:0,language:'fr',profile_visibility:'PRIVATE',account_status:'ACTIVE',created_at:tm,updated_at:tm,profile_version:2,schema_version:2},true);
    db.upsert('PLAYERS','account_auth',{player_id:pid},{firebase_uid:x.localId,username,username_normalized:norm,recovery_email:email,created_at:tm,updated_at:tm},true);db.flush();
    try{firebase_('sendOobCode',{requestType:'VERIFY_EMAIL',idToken:x.idToken});}catch(e){return {ok:true,verification_required:true,email_sent:false};}
    return {ok:true,verification_required:true,email_sent:true};
  });
  if(r.op==='auth_reset'){
    const norm=String(r.username||'').trim().toLowerCase();try{throttle_('reset',norm,60);const db=new Store_();accountTable_(db);const a=db.find('PLAYERS','account_auth',{username_normalized:norm});if(a)firebase_('sendOobCode',{requestType:'PASSWORD_RESET',email:String(a.recovery_email)});}catch(e){}return {ok:true};
  }
  if(r.op==='auth_login'){
    const norm=username_(r.username).toLowerCase(),pass=String(r.password||'');if(!pass||pass.length>128)throw Error('AUTH_FAILED');throttle_('login',norm,3);
    const db=new Store_();accountTable_(db);const a=db.find('PLAYERS','account_auth',{username_normalized:norm});if(!a)throw Error('AUTH_FAILED');
    const x=firebase_('signInWithPassword',{email:String(a.recovery_email),password:pass,returnSecureToken:true});
    const u=verifiedFirebase_(x.idToken,true);if(u.localId!==a.firebase_uid)throw Error('AUTH_FAILED');
    if(!u.emailVerified){if(r.resend===true){try{firebase_('sendOobCode',{requestType:'VERIFY_EMAIL',idToken:x.idToken});}catch(e){}}return {ok:false,error:'EMAIL_UNVERIFIED'};}
    return {ok:true,id_token:x.idToken,refresh_token:x.refreshToken,...accountResponse_(db,firebaseAccount_(db,x.idToken))};
  }
  if(r.op==='auth_refresh'){
    const x=firebaseRefresh_(r.refresh_token),db=new Store_(),a=firebaseAccount_(db,x.idToken);return {ok:true,id_token:x.idToken,refresh_token:x.refreshToken,...accountResponse_(db,a)};
  }
  throw Error('INVALID_REQUEST');
}
function profileData_(db,pid){
  const p=db.find('PLAYERS','players',{player_id:pid});const local=records_(db,'GAMES','matches').filter(m=>m.creator_player_id===pid&&m.result_type==='LOCAL_UNVERIFIED');
  const memberships=records_(db,'GAMES','match_players').filter(m=>m.player_id===pid).map(m=>m.match_id);
  const remote=records_(db,'GAMES','matches').filter(m=>memberships.includes(m.match_id)&&m.result_type!=='LOCAL_UNVERIFIED');
  const summarize=m=>({match_id:m.match_id,game_mode:m.game_mode,status:m.status,round:m.current_round_number,total_rounds:m.total_rounds,revision:m.current_state_version,last_activity_at:m.last_activity_at,result_type:m.result_type});
  const history=local.concat(remote).sort((a,b)=>String(b.last_activity_at).localeCompare(String(a.last_activity_at))).slice(0,100).map(summarize);
  const progression=records_(db,'PLAYERS','progression_events').filter(x=>x.player_id===pid&&x.event_type==='LOCAL_PROFILE_SNAPSHOT').slice(-1)[0];
  let localProgression=null;try{localProgression=progression?JSON.parse(progression.stat_deltas_json):null;}catch(e){}
  return {profile:publicProfile_(p),stats:records_(db,'PLAYERS','player_stats').filter(x=>x.player_id===pid),settings:db.find('PLAYERS','player_settings',{player_id:pid}),history,local_progression:localProgression,inventory:records_(db,'PLAYERS','player_inventory').filter(x=>x.player_id===pid),achievements:records_(db,'PLAYERS','player_achievements').filter(x=>x.player_id===pid),friends:records_(db,'PLAYERS','friendships').filter(x=>x.player_a_id===pid||x.player_b_id===pid)};
}
function lobbyMembers_(db,lid){return records_(db,'GAMES','lobby_players').filter(x=>x.lobby_id===lid&&x.status==='JOINED').sort((a,b)=>Number(a.seat_index)-Number(b.seat_index));}
function lobbyView_(db,l){return {id:l.lobby_id,code:l.lobby_code,name:l.lobby_name,host_id:l.host_player_id,status:l.status,max_players:Number(l.max_players),mode:l.game_mode,hand:Number(l.starting_hand_size),rounds:Number(l.total_rounds),version:Number(l.lobby_version),members:lobbyMembers_(db,l.lobby_id).map(x=>({player_id:x.player_id,pseudo:x.pseudo_snapshot,seat:Number(x.seat_index),ready:!!x.is_ready,role:x.role})),gameplay_available:l.game_mode==='classic',match_id:l.active_match_id||''};}
function lobbyApi_(r){return locked_(()=>{
  const db=new Store_(),auth=firebaseAccount_(db,r.id_token),pid=auth.p.player_id,tm=now_();
  const lobbies=()=>records_(db,'GAMES','lobbies');
  const active=l=>l.status==='WAITING'&&Date.parse(l.expires_at)>Date.now();
  if(r.op==='lobby_list'){
    const q=str_(r.query,40).toLowerCase();return {ok:true,lobbies:lobbies().filter(l=>active(l)&&l.visibility==='PUBLIC'&&(!q||String(l.lobby_name).toLowerCase().includes(q)||String(l.lobby_code).toLowerCase()===q)).slice(-50).reverse().map(l=>lobbyView_(db,l))};
  }
  const my=lobbies().find(l=>(active(l)||l.status==='RUNNING')&&lobbyMembers_(db,l.lobby_id).some(x=>x.player_id===pid));
  if(r.op==='lobby_my')return {ok:true,lobby:my?lobbyView_(db,my):null};
  if(r.op==='lobby_create'){
    if(my)throw Error('ALREADY_IN_LOBBY');const name=str_(r.name,32).trim();if(!name||/^[=+\-@]/.test(name))throw Error('INVALID_NAME');
    const lid='L-'+Utilities.getUuid().replace(/-/g,'').toUpperCase(),code=lid.slice(2,10),limit=int_(r.max_players,2,6);if(lobbies().some(l=>l.lobby_code===code))throw Error('RETRY_LATER');
    db.upsert('GAMES','lobbies',{lobby_id:lid},{lobby_code:code,lobby_name:name,host_player_id:pid,visibility:'PUBLIC',status:'WAITING',game_mode:'classic',ruleset_id:'NETWORK_CLASSIC_BETA',ruleset_version:2,max_players:limit,min_players:2,allow_bots:false,starting_hand_size:int_(r.hand,2,10),total_rounds:int_(r.rounds,1,10),created_at:tm,updated_at:tm,expires_at:new Date(Date.now()+3600000).toISOString(),lobby_version:1},true);
    db.upsert('GAMES','lobby_players',{lobby_player_id:lid+'_'+pid},{lobby_id:lid,player_id:pid,seat_index:0,player_type:'HUMAN',role:'HOST',pseudo_snapshot:auth.p.pseudo,is_ready:false,is_connected:true,status:'JOINED',joined_at:tm,last_seen_at:tm,updated_at:tm});db.flush();return {ok:true,lobby:lobbyView_(db,db.find('GAMES','lobbies',{lobby_id:lid}))};
  }
  const l=lobbies().find(x=>x.lobby_id===r.lobby_id||x.lobby_code===String(r.code||'').toUpperCase());if(!l||(!active(l)&&!(r.op==='lobby_get'&&l.status==='RUNNING')))throw Error('LOBBY_UNAVAILABLE');
  const members=lobbyMembers_(db,l.lobby_id),member=members.find(x=>x.player_id===pid),key={lobby_player_id:l.lobby_id+'_'+pid};
  if(r.op==='lobby_get'){if(!member)throw Error('NOT_MEMBER');return {ok:true,lobby:lobbyView_(db,l)};}
  if(r.op==='lobby_join'){
    if(member)return {ok:true,lobby:lobbyView_(db,l)};if(my)throw Error('ALREADY_IN_LOBBY');if(members.length>=Number(l.max_players))throw Error('LOBBY_FULL');
    const occupied=new Set(members.map(x=>Number(x.seat_index)));let seat=0;while(occupied.has(seat))seat++;
    db.upsert('GAMES','lobby_players',key,{lobby_id:l.lobby_id,player_id:pid,seat_index:seat,player_type:'HUMAN',role:'MEMBER',pseudo_snapshot:auth.p.pseudo,is_ready:false,is_connected:true,status:'JOINED',joined_at:tm,last_seen_at:tm,updated_at:tm});
  }else if(r.op==='lobby_ready'){if(!member)throw Error('NOT_MEMBER');db.upsert('GAMES','lobby_players',key,{is_ready:r.ready===true,last_seen_at:tm,updated_at:tm});}
  else if(r.op==='lobby_leave'){
    if(!member)throw Error('NOT_MEMBER');db.upsert('GAMES','lobby_players',key,{status:'LEFT',is_ready:false,is_connected:false,left_at:tm,updated_at:tm});
    if(l.host_player_id===pid){const next=members.find(x=>x.player_id!==pid);if(next){db.upsert('GAMES','lobby_players',{lobby_player_id:next.lobby_player_id},{role:'HOST',updated_at:tm});l.host_player_id=next.player_id;}else l.status='CLOSED';}
  }else throw Error('INVALID_REQUEST');
  db.upsert('GAMES','lobbies',{lobby_id:l.lobby_id},{host_player_id:l.host_player_id,status:l.status,updated_at:tm,lobby_version:Number(l.lobby_version)+1});db.flush();return {ok:true,lobby:r.op==='lobby_leave'?null:lobbyView_(db,db.find('GAMES','lobbies',{lobby_id:l.lobby_id}))};
});}
function accountDispatch_(r){
  if(/^auth_/.test(r.op))return authApi_(r);
  if(/^lobby_/.test(r.op))return lobbyApi_(r);
  if(/^network_/.test(r.op))return networkApi_(r);
  if(r.op==='profile_get'){const db=new Store_(),a=firebaseAccount_(db,r.id_token);return {ok:true,...profileData_(db,a.p.player_id)};}
  throw Error('INVALID_REQUEST');
}

/** Server-authoritative fixed-deck Classic network beta. Scores unranked. */
const NET_SUITS_=['red','yellow','blue','green'];
const NET_REACTION_MS_=15000;
function networkDeck_(round){
  const d=[];let i=0;const card=(v,s,t)=>({id:'r'+round+'c'+(++i),value:v,color:s,printedSuit:s,type:t,symbol:({1:'A',11:'J',12:'Q',13:'K'})[v]||String(v)});
  for(const s of NET_SUITS_)for(const v of [1,2,3,4,5,6,7,9,10,11,12,13])for(let n=0;n<2;n++)d.push(card(v,s,({1:'skip',2:'draw2',5:'special5',9:'reverse'})[v]||'number'));
  for(let n=0;n<4;n++)d.push(card(8,'wild','wild'));
  return shuffleNet_(d);
}
function shuffleNet_(d){for(let i=d.length-1;i>0;i--){const j=parseInt(Utilities.getUuid().replace(/-/g,'').slice(0,8),16)%(i+1);[d[i],d[j]]=[d[j],d[i]];}return d;}
function netDraw_(s,p,count){let n=0;for(let i=0;i<count;i++){if(!s.deck.length){if(s.discard.length<=1)break;const top=s.discard.pop();s.deck=shuffleNet_(s.discard.map(c=>({...c,color:c.printedSuit})));s.discard=[top];}p.hand.push(s.deck.pop());n++;}return n;}
function netRound_(s,start){s.deck=networkDeck_(s.round);s.discard=[];s.current=start;s.direction=1;s.pending=0;s.limitColor='';s.reaction=null;s.phase='ACTIVE';s.drawn=false;s.lastRound=null;s.players.forEach(p=>{p.hand=[];netDraw_(s,p,s.handSize)});const n=s.deck.findIndex(c=>c.type==='number');s.discard.push(s.deck.splice(n,1)[0]);}
function netAdvance_(s,steps=1){s.current=(s.current+s.direction*steps+s.players.length*100)%s.players.length;s.drawn=false;}
function netLegal_(s,c,p){if(!c||s.phase!=='ACTIVE'||s.reaction||s.players[s.current]!==p)return false;if(c.value===8&&p.hand.length===1)return false;if(s.pending)return c.type==='draw2';if(s.limitColor&&!(c.value===5||(c.color===s.limitColor&&c.value<5)))return false;let top=s.discard[s.discard.length-1];return c.value===8||c.color===top.color||c.value===top.value;}
function netPenalty_(hand){const base=hand.reduce((a,c)=>a+c.value,0),e=hand.filter(c=>c.value===8).length,m=[1,2,4,16,32][e]||32*Math.pow(2,e-4);return {base,e,m,total:base*m};}
function netFinish_(s,winner,reason){const details=s.players.map((p,i)=>{const a=i===winner?{base:0,e:0,m:1,total:0}:netPenalty_(p.hand);p.score+=a.total;if(i===winner)p.wins++;return {seat:i,player_id:p.id,score:a.total,cumulative:p.score,remaining:p.hand.length,base:a.base,eight_count:a.e,multiplier:a.m,is_winner:i===winner};});s.lastRound={number:s.round,winner,reason,details};s.reaction=null;s.phase=s.round>=s.totalRounds?'FINISHED':'BETWEEN_ROUNDS';s.finishedAt=s.phase==='FINISHED'?now_():'';}
function netExpire_(s){if(s.reaction&&Date.now()>=s.reaction.until){const r=s.reaction;s.reaction=null;if(r.wouldWin)netFinish_(s,r.actor,'NORMAL');return true;}return false;}
function netMove_(s,seat,r){const p=s.players[seat];if(!p)throw Error('NOT_MEMBER');
  if(r.action==='next'){
    if(s.phase!=='BETWEEN_ROUNDS'||seat!==0)throw Error('INVALID_MOVE');s.round++;const max=Math.max(...s.players.map(x=>x.score));netRound_(s,s.players.findIndex(x=>x.score===max));return;
  }
  if(s.phase!=='ACTIVE')throw Error('INVALID_MOVE');
  if(r.action==='dobon'){
    const w=s.reaction;if(!w||Date.now()>=w.until||seat===w.actor)throw Error('INVALID_MOVE');s.reaction=null;
    if(p.hand.reduce((a,c)=>a+c.value,0)!==w.value){netDraw_(s,p,2);if(w.wouldWin)netFinish_(s,w.actor,'NORMAL');return;}
    const ids=new Set(w.cards.map(c=>c.id)),target=s.players[w.actor];s.discard=s.discard.filter(c=>!ids.has(c.id));target.hand.push(...w.cards,...p.hand);p.hand=[];netFinish_(s,seat,'DOBON');return;
  }
  if(s.reaction||s.current!==seat)throw Error('INVALID_MOVE');
  if(r.action==='pass'){
    if(!s.drawn)throw Error('INVALID_MOVE');s.limitColor='';netAdvance_(s);return;
  }
  if(r.action==='draw'){
    if(s.drawn)throw Error('INVALID_MOVE');const count=s.pending||1,n=netDraw_(s,p,count);if(s.pending||s.limitColor||!n){s.pending=0;s.limitColor='';netAdvance_(s);}else s.drawn=true;return;
  }
  if(r.action!=='play')throw Error('INVALID_MOVE');
  const ids=list_(r.card_ids||[],12);if(!ids.length||new Set(ids).size!==ids.length)throw Error('INVALID_MOVE');const cards=ids.map(id=>p.hand.find(c=>c.id===id));if(cards.some(c=>!c)||!netLegal_(s,cards[0],p)||cards.some(c=>c.value!==cards[0].value)||cards[0].value===8&&cards.length!==1||cards[0].value===8&&p.hand.length===1)throw Error('INVALID_MOVE');
  const v=cards[0].value;if(v===8&&!NET_SUITS_.includes(r.suit))throw Error('INVALID_MOVE');s.limitColor='';p.hand=p.hand.filter(c=>!ids.includes(c.id));let skips=0;
  cards.forEach(c=>{if(v===8)c.color=r.suit;if(v===1)skips++;if(v===2)s.pending=s.pending?Math.min(s.pending*2,1024):2;if(v===9){s.direction*=-1;if(s.players.length===2)skips++;}if(v===5)s.limitColor=c.color;s.discard.push(c)});
  netAdvance_(s,1+skips);s.reaction={actor:seat,cards:cards.map(c=>({...c})),value:v*cards.length,until:Date.now()+NET_REACTION_MS_,wouldWin:p.hand.length===0};
}
function netLoad_(db,m){const sid=m.match_id+'_v'+m.current_state_version;const chunk=db.find('GAMES','game_state_chunks',{snapshot_chunk_id:sid+'_c0'});if(!chunk)throw Error('STATE_UNAVAILABLE');const raw=JSON.parse(chunk.payload_json);if(hash_(raw)!==chunk.chunk_hash)throw Error('STATE_UNAVAILABLE');return JSON.parse(raw);}
function netView_(s,pid){const seat=s.players.findIndex(p=>p.id===pid);if(seat<0)throw Error('NOT_MEMBER');const p=s.players[seat],active=s.phase==='ACTIVE';return {id:s.id,version:s.version,round:s.round,totalRounds:s.totalRounds,phase:s.phase,seat,current:s.current,direction:s.direction,pending:s.pending,limitColor:s.limitColor,top:s.discard[s.discard.length-1]||null,deckCount:s.deck.length,players:s.players.map((x,i)=>({seat:i,pseudo:x.name,count:x.hand.length,score:x.score,wins:x.wins})),hand:p.hand.map(c=>({...c,legal:netLegal_(s,c,p)})),canDraw:active&&!s.reaction&&s.current===seat&&!s.drawn,canPass:active&&!s.reaction&&s.current===seat&&s.drawn,canDobon:active&&s.reaction&&s.reaction.actor!==seat&&Date.now()<s.reaction.until,reactUntil:s.reaction?.until||0,lastRound:s.lastRound,canNext:s.phase==='BETWEEN_ROUNDS'&&seat===0};}
function netPersist_(db,s,lobby,actor,action){const tm=now_(),mid=s.id,rid=mid+'_r'+s.round,sid=mid+'_v'+s.version,raw=JSON.stringify(s),sha=hash_(raw);if(raw.length>47000||JSON.stringify(raw).length>48000)throw Error('STATE_TOO_LARGE');
  db.upsert('GAMES','game_state_chunks',{snapshot_chunk_id:sid+'_c0'},{snapshot_id:sid,match_id:mid,round_id:rid,state_version:s.version,chunk_index:0,chunk_total:1,payload_json:JSON.stringify(raw),chunk_hash:sha,created_at:tm},true);
  db.upsert('GAMES','game_state',{snapshot_id:sid},{match_id:mid,round_id:rid,state_version:s.version,game_active:s.phase==='ACTIVE',game_phase:s.phase,current_turn_number:s.version,current_player_seat:s.current,direction:s.direction,active_suit:s.discard[s.discard.length-1]?.color||'',deck_count:s.deck.length,discard_count:s.discard.length,pending_draw_count:s.pending,dobon_window_open:!!s.reaction,state_chunk_count:1,state_hash:sha,engine_version:'58-network-classic-beta',schema_version:2,saved_at:tm},true);
  db.upsert('GAMES','rounds',{round_id:rid},{match_id:mid,round_number:s.round,status:s.phase,final_state_version:s.version});
  s.players.forEach((p,i)=>{const mp=mid+'_p'+i;db.upsert('GAMES','match_players',{match_player_id:mp},{match_id:mid,player_id:p.id,seat_index:i,engine_player_id:String(i),player_type:'HUMAN',pseudo_snapshot:p.name,status:s.phase,current_cumulative_score:p.score,rounds_won:p.wins,updated_at:tm});});
  // Every full private state contains every card; the current card rows are useful for inspection.
  const cards=(a,zone,owner)=>a.forEach((c,i)=>db.upsert('GAMES','card_instances',{card_instance_id:rid+'_'+c.id},{match_id:mid,round_id:rid,card_type:c.type,intrinsic_suit:c.printedSuit,effective_suit:c.color,card_rank:c.symbol,points:c.value,owner_match_player_id:owner,zone,zone_position:i,state_version:s.version,card_state_json:json_(c),updated_at:tm}));cards(s.deck,'DECK','');cards(s.discard,'DISCARD','');s.players.forEach((p,i)=>cards(p.hand,'HAND',mid+'_p'+i));
  if(s.lastRound){const x=s.lastRound;db.upsert('GAMES','rounds',{round_id:rid},{winner_match_player_id:mid+'_p'+x.winner,win_reason:x.reason,is_dobon:x.reason==='DOBON',status:'FINISHED',finished_at:tm,finalized_at:tm});x.details.forEach(d=>db.upsert('GAMES','round_scores',{round_score_id:rid+'_p'+d.seat},{match_id:mid,round_id:rid,round_number:s.round,match_player_id:mid+'_p'+d.seat,player_id:d.player_id,is_winner:d.is_winner,remaining_card_count:d.remaining,hand_points:d.base,round_score:d.score,new_cumulative_score:d.cumulative,calculated_at:tm},true));}
  db.upsert('GAMES','game_actions',{action_id:sid+'_action'},{match_id:mid,round_id:rid,turn_number:s.version,actor_match_player_id:actor<0?'':mid+'_p'+actor,action_type:action,action_status:'SERVER_COMMITTED',server_timestamp:tm,committed_at:tm},true);
  const winner=s.phase==='FINISHED'?s.players.find(p=>p.score===Math.min(...s.players.map(x=>x.score))).id:'';
  db.upsert('GAMES','matches',{match_id:mid},{lobby_id:s.lobbyId,creator_player_id:s.players[0].id,game_mode:'classic',ruleset_id:'NETWORK_CLASSIC_BETA',ruleset_version:1,engine_version:'58',schema_version:2,status:s.phase,player_count:s.players.length,total_rounds:s.totalRounds,current_round_number:s.round,current_round_id:rid,current_state_version:s.version,created_at:s.createdAt,started_at:s.createdAt,finished_at:s.finishedAt||'',last_activity_at:tm,result_type:'NETWORK_UNRANKED',winner_player_id:winner,final_scores_json:s.phase==='FINISHED'?json_(s.players.map(p=>({player_id:p.id,score:p.score}))):''});
  if(lobby)db.upsert('GAMES','lobbies',{lobby_id:s.lobbyId},{status:s.phase==='FINISHED'?'FINISHED':'RUNNING',active_match_id:mid,updated_at:tm,lobby_version:Number(lobby.lobby_version)+1});db.flush();
}
function networkApi_(r){return locked_(()=>{const db=new Store_(),auth=firebaseAccount_(db,r.id_token),pid=auth.p.player_id;
  if(r.op==='network_start'){
    const l=db.find('GAMES','lobbies',{lobby_id:id_(r.lobby_id)});if(!l||l.host_player_id!==pid||l.status!=='WAITING'||l.game_mode!=='classic'||Date.parse(l.expires_at)<Date.now())throw Error('LOBBY_UNAVAILABLE');const members=lobbyMembers_(db,l.lobby_id);if(members.length<2||members.some(x=>!x.is_ready))throw Error('NOT_READY');
    const s={id:'M-'+Utilities.getUuid().replace(/-/g,''),lobbyId:l.lobby_id,version:1,round:1,totalRounds:int_(l.total_rounds,1,10),handSize:int_(l.starting_hand_size,2,10),createdAt:now_(),players:members.map(p=>({id:p.player_id,name:p.pseudo_snapshot,hand:[],score:0,wins:0}))};netRound_(s,0);netPersist_(db,s,l,-1,'NETWORK_STARTED');return {ok:true,game:netView_(s,pid)};
  }
  const m=db.find('GAMES','matches',{match_id:id_(r.match_id)});if(!m||m.result_type!=='NETWORK_UNRANKED')throw Error('NOT_MEMBER');const member=db.find('GAMES','match_players',{match_id:m.match_id,player_id:pid});if(!member)throw Error('NOT_MEMBER');const s=netLoad_(db,m),seat=s.players.findIndex(p=>p.id===pid);if(seat<0)throw Error('NOT_MEMBER');
  if(netExpire_(s)){s.version++;netPersist_(db,s,s.phase==='FINISHED'?db.find('GAMES','lobbies',{lobby_id:s.lobbyId}):null,-1,'REACTION_TIMEOUT');}
  if(r.op==='network_get')return {ok:true,game:netView_(s,pid)};
  if(r.op!=='network_move')throw Error('INVALID_REQUEST');if(Number(r.version)!==s.version)return {ok:false,error:'VERSION_CONFLICT',game:netView_(s,pid)};
  netMove_(s,seat,r);s.version++;netPersist_(db,s,s.phase==='FINISHED'?db.find('GAMES','lobbies',{lobby_id:s.lobbyId}):null,seat,str_(r.action,20));return {ok:true,game:netView_(s,pid)};
});}
