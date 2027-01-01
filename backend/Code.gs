/** DOBON API v1 — private local-game archive and profile sync.
 *  Native Sheets only. Local results are UNVERIFIED, never ranked.
 *  Public deployment is disabled until explicitly approved by the owner.
 */
const DB_ = Object.freeze({
  get PLAYERS(){return requiredProperty_('DOBON_PLAYERS_ID');},
  get GAMES(){return requiredProperty_('DOBON_GAMES_ID');},
  ORIGIN:'https://azergon.github.io', VERSION:'1.0.0', ENGINE:'57',
  MAX_BODY:900000, CHUNK:28000
});
function requiredProperty_(name){
  const value=PropertiesService.getScriptProperties().getProperty(name);
  if(!value)throw Error('MISSING_CONFIGURATION');return value;
}
function doGet() {
  return ContentService.createTextOutput(JSON.stringify({ok:true,service:'DOBON API',version:DB_.VERSION,mode:'local_archive'})).setMimeType(ContentService.MimeType.JSON);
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
    result=request.op==='archive'?getDobonArchive(request):syncDobon(request);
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
  Object.keys(this.tables).sort((a,b)=>(a.endsWith('/sync_outbox')?1:0)-(b.endsWith('/sync_outbox')?1:0)).forEach(k=>{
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
  const pid=id_(r.player_id), token=String(r.token||'');
  if(!/^J-[A-Za-z0-9-]{8,80}$/.test(pid)||!/^[a-f0-9]{64}$/i.test(token))throw Error('AUTH_FAILED');
  const key='device:v1:'+hash_(pid+':'+token), old=db.find('PLAYERS','players',{player_id:pid}), p=r.profile||{}, pseudo=str_(p.pseudo,20).trim();
  if(old){if(!equal_(old.auth_subject,key)||old.account_status!=='ACTIVE')throw Error('AUTH_FAILED');}
  else{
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
    const pseudo=str_(p.pseudo,20).trim(), profilePatch={updated_at:tm,last_login_at:tm};
    if(/^[-\p{L}\p{N} _.'’]{3,20}$/u.test(pseudo)){profilePatch.pseudo=pseudo;profilePatch.pseudo_normalized=pseudo.toLowerCase();}
    db.upsert('PLAYERS','players',{player_id:pid},profilePatch);
    db.upsert('PLAYERS','player_activity',{player_id:pid},{presence_status:'ONLINE',current_match_id:p.current_game_id?own_(p.current_game_id,pid):'',last_seen_at:tm,last_activity_at:tm,client_version:DB_.ENGINE,device_type:'BROWSER',updated_at:tm});
    db.upsert('PLAYERS','player_stats',{player_id:pid,game_mode:'all',stat_scope:'LOCAL_UNVERIFIED'},{
      matches_played:int_(p.matches_started,0,10000000),matches_completed:int_(p.matches_completed,0,10000000),matches_won:int_(p.matches_won,0,10000000),rounds_won:int_(p.rounds_won,0,10000000),cards_played:int_(p.cards_played,0,100000000),ultimate_cards_played:int_(p.ultimate_cards_played,0,100000000),dobon_made:int_(p.dobon_success,0,10000000),dobon_missed:int_(p.dobon_failed,0,10000000),dobon_received:int_(p.dobon_received,0,10000000),best_match_score:int_(p.best_match_score,0,10000000),updated_at:tm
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
  }catch(e){console.warn('DOBON sync: '+str_(e.message,80));return {ok:false,batch_id:batch_id,error:['AUTH_FAILED','REGISTRATION_CLOSED','BUSY'].includes(e.message)?e.message:'INVALID_OR_STORAGE_ERROR'};}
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
