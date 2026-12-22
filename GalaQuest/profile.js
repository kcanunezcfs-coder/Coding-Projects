const client = window.supabase.createClient('https://tbuidtsouwhyagfdcazk.supabase.co','sb_publishable_BmLO7FcQ1IHI18nlTWV0zg_oS23GaKY');
const el = id => document.getElementById(id);
const uuid = /^[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}$/i;
let user, snapshot, visits=[], vouchers=[], rewards=[], partners=[], offers=[], renewals=[], staff=[], avatarUrl, issuedLink, currentVoucher;
const date = value => value ? new Date(value).toLocaleString('en-PH',{dateStyle:'medium',timeStyle:'short',timeZone:'Asia/Manila'}) : '—';
const status = message => {el('profileStatus').textContent=message;};
const unwrap = result => {if(result.error) throw new Error(result.error.message); return result.data;};
const rpc = async (name,args={}) => unwrap(await client.rpc(name,args));
function node(tag,text,cls){const n=document.createElement(tag);if(text!=null)n.textContent=text;if(cls)n.className=cls;return n;}
function row(parent,title,description){const r=node('div',null,'reward-item');r.append(node('h3',title),node('p',description));parent.append(r);return r;}
function addButton(parent,text,handler,disabled=false){const b=node('button',text,'profile-button');b.type='button';b.disabled=disabled;b.onclick=()=>busy(b,handler);parent.append(b);return b;}
async function busy(button,task){if(button.disabled)return;button.disabled=true;try{await task();}catch(e){status(e.message||'Something went wrong.');}finally{if(button.isConnected){button.disabled=button.id==='checkinButton'?!snapshot?.active:button.id==='renewPoints'?(!snapshot?.active||!snapshot?.renewal_point_cost||snapshot.balance<snapshot.renewal_point_cost):false;}}}
async function copy(text){try{await navigator.clipboard.writeText(text);status('Copied.');}catch{status('Copy the displayed code manually.');}}
function showIdentity(){const meta=user.user_metadata||{};el('displayName').textContent=meta.full_name||'Welcome, Wanderer!';el('profileEmail').textContent=user.email;el('emailAddress').value=user.email;el('fullName').value=meta.full_name||'';el('bio').value=meta.bio||'';el('city').value=meta.city||'';el('avatarInitial').textContent=(meta.full_name||user.email||'G').charAt(0).toUpperCase();el('cardId').textContent=user.id;}
const avatarPath=()=>`${user.id}/avatar.jpg`;
async function loadAvatar(){const {data,error}=await client.storage.from('galaquest-avatars').download(avatarPath());if(avatarUrl)URL.revokeObjectURL(avatarUrl);avatarUrl=null;el('avatarPhoto').hidden=true;el('avatarInitial').hidden=false;el('removePhoto').hidden=true;if(error||!data)return;avatarUrl=URL.createObjectURL(data);el('avatarPhoto').src=avatarUrl;el('avatarPhoto').hidden=false;el('avatarInitial').hidden=true;el('removePhoto').hidden=false;}
async function convertPhoto(file){if(!['image/jpeg','image/png','image/webp'].includes(file.type)||file.size>10*1024*1024)throw Error('Choose a JPG, PNG or WebP smaller than 10 MB.');const bitmap=await createImageBitmap(file);const side=Math.min(bitmap.width,bitmap.height);const canvas=document.createElement('canvas');canvas.width=canvas.height=512;canvas.getContext('2d').drawImage(bitmap,(bitmap.width-side)/2,(bitmap.height-side)/2,side,side,0,0,512,512);bitmap.close();return new Promise((resolve,reject)=>canvas.toBlob(blob=>blob?resolve(blob):reject(Error('Could not process image')),'image/jpeg',0.88));}
el('photoInput').onchange=async event=>{const file=event.target.files[0];if(!file)return;event.target.disabled=true;try{status('Uploading profile photo…');const blob=await convertPhoto(file);unwrap(await client.storage.from('galaquest-avatars').upload(avatarPath(),blob,{contentType:'image/jpeg',upsert:true}));await loadAvatar();status('Profile picture updated.');}catch(e){status(e.message);}finally{event.target.value='';event.target.disabled=false;}};
el('removePhoto').onclick=()=>busy(el('removePhoto'),async()=>{unwrap(await client.storage.from('galaquest-avatars').remove([avatarPath()]));await loadAvatar();status('Profile picture removed.');});
el('profileForm').onsubmit=e=>{e.preventDefault();busy(e.submitter,async()=>{const data=unwrap(await client.auth.updateUser({data:{full_name:el('fullName').value.trim(),bio:el('bio').value.trim(),city:el('city').value.trim()}}));user=data.user;showIdentity();status('Profile saved.');});};
const own = (table)=>client.from(table).select('*').eq('user_id',user.id);
async function loadProgram(){const data=await Promise.all([client.rpc('gq_status'),own('gq_visits').order('visited_at',{ascending:false}),own('gq_vouchers').order('issued_at',{ascending:false}),client.from('gq_rewards').select('*').order('cost'),client.from('gq_partners').select('*').order('name'),client.from('gq_offers').select('*'),own('gq_renewals').order('renewed_at',{ascending:false}),own('gq_staff')]);[snapshot,visits,vouchers,rewards,partners,offers,renewals,staff]=data.map(unwrap);render();}
const partnerName=id=>partners.find(p=>p.id===id)?.name||'Destination '+id;
const rewardName=code=>rewards.find(r=>r.code===code)?.name||code;
function render(){const card=snapshot.card;const active=snapshot.active;const balance=Number(snapshot.balance);const distinct=Number(snapshot.distinct_destinations);el('cardStatus').textContent=active?'ACTIVE MEMBER':card?'EXPIRED — renewal required':'NOT ACTIVATED — contact GalaQuest to activate';el('activated').textContent=date(card?.activated_at);el('expires').textContent=date(card?.expires_at);el('credential').textContent=card?.credential||'—';el('memberBenefits').textContent=active?'VIP priority lane access + 10% entrance discount at participating destinations. Registered cardholder only; one discounted ticket per visit.':'Member benefits and point earning require an active card.';el('points').textContent=balance;el('visitedCount').textContent=distinct;el('stampCount').textContent=visits.length;el('redeemedCount').textContent=vouchers.filter(v=>v.used_at).length;el('rewardProgress').value=Math.min(balance,16);el('cardStatus').dataset.state=active?'active':card?'expired':'inactive';el('validityNote').textContent=active?`${Math.max(1,Math.ceil((new Date(card.expires_at)-Date.now())/86400000))} day(s) remaining · Renew before expiry to retain points.`:card?'Membership expired. Unspent points have expired.':'Your one-year validity begins upon activation.';
el('rewardProgress').max = 16;
el('rewardProgress').value = Math.min(balance, 16);

let rewardStatus;
let nextTier;

if (balance >= 16) {
    rewardStatus = "VIP Wanderer";
    nextTier = null;
} else if (balance >= 12) {
    rewardStatus = "Explorer's Reward";
    nextTier = 16;
} else if (balance >= 8) {
    rewardStatus = "Wanderer's Treat";
    nextTier = 12;
} else {
    rewardStatus = "Building Points";
    nextTier = 8;
}

if (!active) {
    el('progressMessage').textContent =
        "Activate or renew your GalaQuest Card.";
} else if (distinct < 8) {
    el('progressMessage').textContent =
        `${8 - distinct} more distinct destinations to unlock rewards.`;
} else if (nextTier === null) {
    el('progressMessage').textContent =
        `${rewardStatus} — All reward tiers unlocked!`;
} else {
    el('progressMessage').textContent =
        `${rewardStatus} — ${nextTier - balance} more points to unlock the next tier.`;
}

const passport=el('passportList');passport.replaceChildren();if(!visits.length)passport.append(node('p','No verified passport stamps yet.'));visits.forEach(v=>{const stamp=node('div',null,'passport-stamp');stamp.append(node('span','✦','stamp-symbol'),node('strong',partnerName(v.partner_id)),node('small',date(v.visited_at)));passport.append(stamp);});
const select=el('visitSelect');const prior=select.value;select.replaceChildren(new Option('Select a recent visit',''));visits.filter(v=>active&&v.epoch===card?.epoch&&new Date(v.visited_at).getTime()>Date.now()-86400000&&!vouchers.some(w=>w.visit_id===v.id)&&partners.some(p=>p.id===v.partner_id&&p.enabled)).forEach(v=>select.add(new Option(`${partnerName(v.partner_id)} · ${date(v.visited_at)}`,v.id)));if([...select.options].some(o=>o.value===prior))select.value=prior;renderOffers();
const history=el('rewardHistory');history.replaceChildren();if(!vouchers.length)history.append(node('p','No vouchers reserved or redeemed.'));vouchers.forEach(v=>{const valid=!v.used_at&&active&&v.epoch===card?.epoch&&new Date(v.expires_at)>new Date();const r=row(history,rewardName(v.reward_code),`${partnerName(v.partner_id)} · ${v.cost} points · ${v.used_at?'Redeemed '+date(v.used_at):valid?'Reserved until '+date(v.expires_at):'Expired / unavailable'}`);if(valid){r.append(node('p',v.id,'break-text'));addButton(r,'Copy voucher code',()=>copy(v.id));}});
const cost=snapshot.renewal_point_cost;el('renewPoints').disabled=!active||!cost||balance<cost;el('renewPoints').textContent=cost?`Renew digital card · ${cost} points`:'Points-to-renewal not yet configured';el('renewalNote').textContent=cost?'Points renewal extends your existing expiry date by one year.':'GalaQuest must set a points conversion cost before this option can be enabled.';const rh=el('renewalHistory');rh.replaceChildren();if(!renewals.length)rh.append(node('p','No activation or renewal records.'));renewals.forEach(r=>row(rh,r.kind==='activation'?'Card activation':r.kind==='points'?'Points renewal':r.kind+' renewal',`${date(r.renewed_at)} · ${r.kind==='activation'?'Activation recorded':r.points_spent?`${r.points_spent} points`:`₱${r.amount_php}`}`));
const assigned=staff.filter(s=>partners.some(p=>p.id===s.partner_id&&p.enabled));el('staffPanel').hidden=!assigned.length;const st=el('staffDestination');st.replaceChildren();assigned.forEach(s=>st.add(new Option(partnerName(s.partner_id),s.partner_id)));}
function renderOffers(){
 const list=el('rewardList');list.replaceChildren();
 const visit=visits.find(v=>v.id===el('visitSelect').value);
 if(!visit)list.append(node('p','Choose a recent verified partner visit above to reserve an available offer.'));
 const labels={8:'Wanderer’s Treat',12:'Explorer’s Reward',16:'VIP Wanderer'};
 for(const tier of [8,12,16]){
  const group=node('div',null,'reward-tier-group');
  const heading=node('div',null,'reward-tier-heading');heading.append(node('h3',labels[tier]),node('span',tier+' GalaPoints','tier-price'));group.append(heading);
  const grid=node('div',null,'reward-offer-grid');group.append(grid);
  for(const r of rewards.filter(r=>Number(r.cost)===tier)){
   const item=row(grid,r.name,r.terms);
   const offered=!!visit&&offers.some(o=>o.partner_id===visit.partner_id&&o.reward_code===r.code);
   const eligible=snapshot.active&&snapshot.distinct_destinations>=8&&snapshot.balance>=r.cost&&offered;
   const label=!snapshot.active?'Active card required':snapshot.distinct_destinations<8?'Visit 8 distinct destinations first':snapshot.balance<r.cost?'Not enough points':!visit?'Select a verified visit':!offered?'Unavailable at this partner':'Reserve voucher';
   addButton(item,label,async()=>{if(!confirm(`Reserve ${r.name} for ${r.cost} points?`))return;await rpc('gq_reserve_reward',{visit:visit.id,offer:r.code});await loadProgram();status('Voucher reserved. Show the code in Reward History to the merchant.');},!eligible);
  }
  list.append(group);
 }
}
el('visitSelect').onchange=renderOffers;
function parseToken(raw){let value=raw.trim();try{const url=new URL(value);value=url.searchParams.get('checkin')||'';}catch{}if(!uuid.test(value))throw Error('Enter a valid partner check-in code or link.');return value;}
el('checkinForm').onsubmit=e=>{e.preventDefault();busy(e.submitter,async()=>{await rpc('gq_check_in',{checkin_token:parseToken(el('checkinCode').value)});sessionStorage.removeItem('gqPendingCheckin');el('checkinCode').value='';await loadProgram();status('Verified visit! One GalaPoint and a passport stamp earned.');});};
el('renewPoints').onclick=()=>busy(el('renewPoints'),async()=>{if(!confirm(`Spend ${snapshot.renewal_point_cost} points to extend your digital membership one year?`))return;await rpc('gq_renew_with_points');await loadProgram();status('Digital membership renewed.');});
el('copyCard').onclick=()=>copy(user.id);
el('issueForm').onsubmit=e=>{e.preventDefault();busy(e.submitter,async()=>{const customer=el('customerId').value.trim();if(!uuid.test(customer))throw Error('Invalid Card ID.');if(!confirm('Confirm the registered cardholder is physically present.'))return;const code=await rpc('gq_issue_checkin',{customer,destination:Number(el('staffDestination').value)});const link=new URL('profile.html',location.href);link.searchParams.set('checkin',code);issuedLink=link.href;el('issuedToken').textContent=issuedLink;el('copyToken').hidden=false;el('issuedQR').replaceChildren();if(window.QRCode){new QRCode(el('issuedQR'),{text:issuedLink,width:192,height:192});}status('Check-in link generated. Expires in 5 minutes.');});};
el('copyToken').onclick=()=>copy(issuedLink);
el('claimAdmission').onclick=()=>busy(el('claimAdmission'),async()=>{const customer=el('customerId').value.trim();if(!uuid.test(customer))throw Error('Enter the customer Card ID above.');if(!confirm('Confirm the registered cardholder and one admission ticket. Record the 10% discount?'))return;await rpc('gq_claim_admission',{customer,destination:Number(el('staffDestination').value)});status('Admission benefit recorded. Apply the 10% discount to one cardholder ticket.');});
el('voucherForm').onsubmit=e=>{e.preventDefault();busy(e.submitter,async()=>{el('useVoucher').hidden=true;el('voucherDetails').replaceChildren();currentVoucher=null;const id=el('voucherId').value.trim();if(!uuid.test(id))throw Error('Invalid voucher ID.');const details=await rpc('gq_voucher_details',{voucher:id});currentVoucher=details;const r=row(el('voucherDetails'),details.name,details.terms);r.append(node('p','Registered card ID: '+details.customer,'break-text'),node('p',details.valid?'Valid until '+date(details.expires_at):'Already used or expired'));el('useVoucher').hidden=!details.valid;});};
el('useVoucher').onclick=()=>busy(el('useVoucher'),async()=>{if(!currentVoucher||!confirm('Confirm the customer identity and eligible purchase meet all voucher terms. Consume this voucher?'))return;await rpc('gq_use_voucher',{voucher:currentVoucher.id});el('useVoucher').hidden=true;el('voucherDetails').append(node('p','Voucher redeemed successfully.'));status('Voucher redeemed.');});
el('signOut').onclick=()=>busy(el('signOut'),async()=>{unwrap(await client.auth.signOut());sessionStorage.removeItem('gqPendingCheckin');sessionStorage.removeItem('pendingLandmark');location.href='index.html';});
async function init(){const incoming=new URL(location.href).searchParams.get('checkin');if(incoming&&uuid.test(incoming)){sessionStorage.setItem('gqPendingCheckin',incoming);history.replaceState(null,'',location.pathname);}const {data,error}=await client.auth.getUser();if(error||!data.user){location.href='login.html?next=profile';return;}user=data.user;showIdentity();el('accountMain').hidden=false;el('checkinCode').value=sessionStorage.getItem('gqPendingCheckin')||'';await loadAvatar();await loadProgram();status('');}
init().catch(e=>{for(const id of ['checkinButton','renewPoints'])el(id).disabled=true;el('cardStatus').textContent='Membership data unavailable';status('Account setup: '+e.message);});
