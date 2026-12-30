/* Client presentation, always in English: completed visits only, client-facing facts only. Store facts come from each store's latest visit. */
window.buildDeck=async({date,from=date,per='d',region,city='',visits,stores,photo})=>{
 if(!window.PptxGenJS)await new Promise((ok,no)=>{const s=document.createElement('script');s.src='vendor/pptxgen.bundle.js';s.onload=ok;s.onerror=no;document.head.append(s)});
 const F='Segoe UI',B='0B5FA8',D='073A6B',K='0D2540',M='5A6F86',L='EFF5FA',R='B42318',G='1E7B4A',A='9A5B00',W=13.333;
 const p=new PptxGenJS();p.layout='LAYOUT_WIDE';p.title='ELSADA Store Visit Report '+(from===date?date:from+' to '+date);
 const t=(s,v,x,y,w,h,o={})=>s.addText(typeof v==='number'?String(v):v,{isTextBox:true,lang:'en-US',x,y,w,h,fontFace:F,fontSize:14,color:K,align:'left',valign:'middle',margin:0,...o});
 const load=async src=>{const i=new Image;i.crossOrigin='anonymous';i.src=src;await i.decode();return i};
 // Photos fill the frame; the crop stops above the caption printed at the bottom of each photo.
 const pic=async(src,w,h,px=900,cap=0)=>{const i=await load(src),c=document.createElement('canvas');c.width=px;c.height=Math.round(px*h/w);const k=Math.max(c.width/i.width,c.height/i.height),sh=c.height/k,y=Math.max(0,Math.min((i.height-sh)/2,i.height*(1-cap)-sh));c.getContext('2d').drawImage(i,(c.width-i.width*k)/2,-y*k,i.width*k,i.height*k);return c.toDataURL('image/jpeg',.82)};
 const cut=async(src,h)=>{const i=await load(src),c=document.createElement('canvas');c.height=360;c.width=Math.round(360*i.width/i.height);c.getContext('2d').drawImage(i,0,0,c.width,c.height);return{data:c.toDataURL('image/png'),w:h*i.width/i.height,h}};
 const fd=(d,o)=>new Date(d+'T12:00:00Z').toLocaleDateString('en-GB',o),long={day:'numeric',month:'long',year:'numeric'},day=from===date?fd(date,{weekday:'long',...long}):fd(from,from.slice(0,7)===date.slice(0,7)?{day:'numeric'}:{day:'numeric',month:'long'})+' to '+fd(date,long);
 const tm=d=>new Date(d).toLocaleTimeString('en-GB',{hour:'2-digit',minute:'2-digit',timeZone:'Asia/Riyadh'}),of=v=>stores.find(s=>s.id===v.store_id),nm=s=>s?s.name_en+' '+s.branch_no:'Store',rg=r=>({Central:'Central',West:'Western',East:'Eastern',South:'Southern'})[r]||r,n1=(n,a,b=a+'s')=>`${n} ${n===1?a:b}`;
 const last=[...new Map([...visits].sort((a,b)=>a.in_at<b.in_at?-1:1).map(v=>[v.store_id,v])).values()].sort((a,b)=>(a.region+(of(a)?.city_en||of(a)?.city||'')).localeCompare(b.region+(of(b)?.city_en||of(b)?.city||''))||a.in_at.localeCompare(b.in_at));
 const on=v=>SKUS.filter(k=>v.osa[k.id]),N=last.length,cart=l=>l.reduce((a,v)=>a+(v.cartons||0),0),rate=l=>l.length?Math.round(l.reduce((a,v)=>a+on(v).length,0)/(l.length*SKUS.length)*100):0;
 const items=SKUS.map(k=>({k,n:last.filter(v=>v.osa[k.id]).length})),found=items.filter(i=>i.n).length,carts=cart(visits),full=last.filter(v=>on(v).length===SKUS.length).length,none=!found,tone=(n,all)=>!n?R:n===all?G:A;
 let no=1;const page=title=>{const s=p.addSlide();s.background={color:'FFFFFF'};t(s,title,.6,.35,9.7,.75,{fontSize:26,bold:true,color:D});s.addImage({path:'img/sadapack.png',altText:'SADAPACK logo',x:10.6,y:.55,w:1.35,h:.284});s.addImage({path:'img/rpg.png',altText:'rpg logo',x:12.2,y:.51,w:.54,h:.378});t(s,`Othaim Markets · ${day}${API.demo?' · sample data':''}`,.6,7.05,9,.3,{fontSize:11,color:M});t(s,++no,12.2,7.05,.54,.3,{fontSize:11,color:M,align:'right'});return s};
 const cell=(v,o={})=>({text:String(v),options:{lang:'en-US',fontFace:F,fontSize:13,color:K,align:'left',valign:'middle',...o}}),head=l=>l.map(v=>cell(v,{bold:true,color:'FFFFFF',fill:{color:B}})),line={type:'solid',pt:.75,color:'DBE6F0'};
 // cover
 let s=p.addSlide();s.background={color:D};s.addImage({data:await pic('img/hero.jpg',W,4.2,1600),altText:'ELSADA product range',x:0,y:0,w:W,h:4.2});s.addShape('rect',{x:.6,y:4.55,w:3.1,h:.7,fill:{color:'FFFFFF'}});s.addImage({path:'img/sadapack.png',altText:'SADAPACK logo',x:.75,y:4.7,w:1.9,h:.4});s.addImage({path:'img/rpg.png',altText:'rpg logo',x:2.9,y:4.67,w:.66,h:.462});
 t(s,`ELSADA ${per==='m'?'Monthly':per==='w'?'Weekly':'Daily'} Store Visit Report`,.6,5.4,12,.8,{fontSize:38,bold:true,color:'FFFFFF'});t(s,`Othaim Markets · ${region==='all'?'Kingdom of Saudi Arabia':rg(region)+' Region'}${city?' · '+(stores.find(x=>x.city===city)?.city_en||city):''} · ${day}`,.6,6.2,12,.5,{fontSize:18,color:'CFE4F5'});
 // summary
 s=page(none?`${n1(N,'store')} visited: ELSADA range not on shelf yet`:`${n1(N,'store')} visited, ${rate(last)}% on-shelf availability`);
 [[N,'Stores visited'],[`${found} of ${SKUS.length}`,'Items found on shelf'],[rate(last)+'%','On-shelf availability'],[carts,'Cartons received']].forEach(([v,l],i)=>{const x=.6+i*3.08;s.addShape('rect',{x,y:1.4,w:2.9,h:1.35,fill:{color:L}});t(s,v,x+.2,1.47,2.5,.75,{fontSize:32,bold:true,color:B});t(s,l,x+.2,2.18,2.5,.4,{color:M})});
 const worst=[...items].filter(i=>i.n<N).sort((a,b)=>a.n-b.n),dl=visits.filter(v=>v.delivery).length;
 t(s,'What we found',.6,3.1,5.9,.4,{fontSize:18,bold:true,color:D});
 const facts=[none?`None of the ${SKUS.length} launch items was found on shelf in the ${n1(N,'store')} visited.`:`${found} of ${SKUS.length} launch items were found in at least one store. ${full?n1(full,'store has','stores have'):'No store has'} the full range.`,carts?`${n1(carts,'carton')} received across ${n1(dl,'visit')}.`:'No ELSADA delivery arrived during the visits.'];
 if(!none&&worst.length)facts.push(`Least available: ${worst.slice(0,3).map(i=>i.k.en).join(', ')}.`);
 t(s,facts.map((f,i)=>({text:f,options:{bullet:true,breakLine:i<facts.length-1}})),.6,3.55,5.9,1.6,{fontSize:15,valign:'top',paraSpaceAfter:8});
 s.addShape('rect',{x:.6,y:5.3,w:5.9,h:1.4,fill:{color:L}});t(s,'Next step',.8,5.4,5.5,.35,{fontSize:15,bold:true,color:B});
 t(s,none?(carts?'Our team places the received items on shelf at the next visit.':'Please share the delivery date for each store, so our team can place the range as soon as it arrives.'):worst.length?'Replenish the items marked in red and amber on the next page.':'Keep the full range on shelf at every visit.',.8,5.75,5.5,.8,{valign:'top'});
 t(s,'By region',7,3.1,5.7,.4,{fontSize:18,bold:true,color:D});
 s.addTable([head(['Region','Stores','Availability','Cartons']),...[...new Set(last.map(v=>v.region))].map(r=>{const l=last.filter(v=>v.region===r);return[cell(rg(r)),cell(l.length),cell(rate(l)+'%'),cell(cart(visits.filter(v=>v.region===r)))]})],{x:7,y:3.6,w:5.73,colW:[1.9,1.13,1.5,1.2],rowH:.45,border:line});
 // items, in shelf order
 s=page(none?`All ${SKUS.length} items are still missing in every store visited`:'Availability by item');
 t(s,`Number of stores where the item was on shelf, out of ${N} visited`,.6,1.02,9,.35,{color:M});
 for(let i=0;i<items.length;i++){const{k,n}=items[i],x=.6+(i%6)*2.04,y=1.5+Math.floor(i/6)*1.82;s.addShape('rect',{x,y,w:1.94,h:1.7,fill:{color:L}});
  if(k.img)try{const m=await cut(k.img,1.3),f=Math.min(1,.62/m.w),w=m.w*f,h=m.h*f;s.addImage({data:m.data,altText:k.en,x:x+.08+(.62-w)/2,y:y+(1.7-h)/2,w,h})}catch(e){}
  t(s,k.en,x+.78,y+.1,1.1,1.02,{fontSize:10,valign:'top'});t(s,`${n} of ${N}`,x+.78,y+1.2,1.1,.4,{fontSize:15,bold:true,color:tone(n,N)})}
 // store overview
 for(let i=0;i<N;i+=12){s=page('Store overview'+(N>12?` (${i/12+1} of ${Math.ceil(N/12)})`:''));s.addTable([head(['Store','City','Region','Visit','Items on shelf','Cartons received']),...last.slice(i,i+12).map(v=>{const q=of(v),n=on(v).length;return[cell(nm(q),{bold:true}),cell(q?.city_en||q?.city||''),cell(rg(v.region)),cell(`${fd(v.visit_date,{day:'numeric',month:'short'})}, ${tm(v.in_at)} to ${tm(v.out_at)}`),cell(`${n} of ${SKUS.length}`,{bold:true,color:tone(n,SKUS.length)}),cell(v.cartons||0)]})],{x:.6,y:1.35,w:12.13,colW:[3.2,1.9,1.5,2.53,1.5,1.5],rowH:.42,border:line})}
 // photos, two stores per page
 for(let i=0;i<N;i+=2){const pair=last.slice(i,i+2);s=page(`Store photos (${i/2+1} of ${Math.ceil(N/2)})`);
  for(let j=0;j<pair.length;j++){const v=pair[j],q=of(v),x=.6+j*6.24,w=5.89,has=on(v),miss=SKUS.filter(k=>!v.osa[k.id]);s.addShape('rect',{x,y:1.35,w,h:5.45,fill:{color:L}});
   t(s,nm(q),x+.2,1.45,w-.4,.42,{fontSize:18,bold:true,color:D});t(s,`${q?.city_en||q?.city||''} · ${fd(v.visit_date,{day:'numeric',month:'long'})} · ${tm(v.in_at)} to ${tm(v.out_at)}`,x+.2,1.85,w-.4,.32,{fontSize:12,color:M});
   const placed=has.length>0||v.delivery,pick=k=>v.photos.filter(a=>a.kind===k),shots=[['Before',pick('before').pop()],['After',pick('after').pop()],[v.delivery?'Delivery':'Stock check',pick('delivery')[0]||pick('warehouse').pop()]];
   for(let z=0;z<3;z++){const px=x+.2+z*1.87,py=placed?2.65:2.3,ht=placed?2.2:2.6,ph=shots[z][1];if(placed)t(s,shots[z][0],px,2.3,1.75,.3,{fontSize:12,bold:true,color:B});if(ph)try{s.addImage({data:await pic(await photo(ph),1.75,ht,620,.08),altText:`${nm(q)}: ${placed?shots[z][0]:'store photo'}`,x:px,y:py,w:1.75,h:ht})}catch(e){t(s,'Photo unavailable',px,py,1.75,ht,{fontSize:12,color:M,align:'center'})}}
   t(s,[{text:`${has.length} of ${SKUS.length}`,options:{bold:true,fontSize:22,color:tone(has.length,SKUS.length)}},{text:'  items on shelf',options:{fontSize:14,color:K}}],x+.2,5,w-.4,.45);
   const few=has.length&&has.length<miss.length;t(s,[{text:v.delivery?`${n1(v.cartons||0,'carton')} received.`:'No delivery during the visit.',options:{breakLine:true}},{text:!has.length?'None of the ELSADA items is on shelf yet.':!miss.length?'The full range is on shelf.':few?'On shelf: '+has.map(k=>k.en).join(', '):'Missing: '+miss.map(k=>k.en).join(', ')}],x+.2,5.5,w-.4,1.2,{fontSize:miss.length&&has.length>3?11:13,valign:'top',paraSpaceAfter:4})}}
 await p.writeFile({fileName:`ELSADA-Store-Visits-${from===date?date:from+'_'+date}.pptx`})};
