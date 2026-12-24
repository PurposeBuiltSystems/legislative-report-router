"use strict";
const assert=require('node:assert/strict'),fs=require('node:fs'),vm=require('node:vm'),{JSDOM}=require('jsdom'),F=require('../src/feed'),W=require('../src/watch-window');
const dom=new JSDOM(''),Parser=dom.window.DOMParser,options={url:'https://legislature.test/feed',identifiers:['HB','SB','A','S']};
const rss='<rss version="2.0"><channel><item><title>HB 123: Road funding</title><description><![CDATA[<p>Transportation &amp; grants</p>]]></description><link>/bills/HB123</link><pubDate>Wed, 28 Oct 2026 09:00:00 -0400</pubDate></item><item><title>SB 9</title><pubDate>2026-10-28T14:00:00Z</pubDate><link>javascript:alert(1)</link></item><item><title>Meeting notice</title><pubDate>2026-10-28</pubDate></item><item><title>HB 8</title><pubDate>2026-10-28T09:00:00</pubDate></item></channel></rss>';
const parsed=F.parseCustomFeed(rss,options,Parser);assert.equal(parsed.total,4);assert.equal(parsed.skipped,2);assert.deepEqual(parsed.entries.map(e=>e.bill),['SB9','HB123']);assert.equal(parsed.entries[0].link,'');assert.equal(parsed.entries[1].link,'https://legislature.test/bills/HB123');assert.equal(parsed.entries[1].pubDate.toISOString(),'2026-10-28T13:00:00.000Z');assert.doesNotMatch(parsed.entries[1].description,/<p>/);
const atom='<feed xmlns="http://www.w3.org/2005/Atom"><entry><title>A 234 — Vehicle registration</title><link rel="self" href="https://legislature.test/api/item"/><link rel="alternate" href="/bills/A234"/><summary>Renewals</summary><updated>2026-10-28T10:00:00-07:00</updated></entry></feed>';
assert.equal(F.parseCustomFeed(atom,options,Parser).entries[0].bill,'A234');assert.equal(F.parseCustomFeed(atom,options,Parser).entries[0].link,'https://legislature.test/bills/A234');
for(const bad of ['<html><body>Sign in</body></html>','<rss><channel>','<!DOCTYPE rss><rss/>','<rss><channel><item><title>XYZ12</title><pubDate>2026-10-28</pubDate></item></channel></rss>'])assert.throws(()=>F.parseCustomFeed(bad,options,Parser));
const texasHouse='https://capitol.texas.gov/MyTLO/RSS/RSS.aspx?Type=todaysfiledhouse',texasSenate='https://capitol.texas.gov/MyTLO/RSS/RSS.aspx?Type=todaysfiledsenate';
function texasXml(chamber,date,itemDate=''){return '<rss><channel><title>Texas Legislature - Today\'s Filed Bills in the '+chamber+'</title><description>Bills filed on '+date+'.</description><item><title>'+(chamber==='House'?'HB 1606':'SB 618')+' Introduced</title>'+itemDate+'</item></channel></rss>';}
for(const [chamber,url,bill] of [['House',texasHouse,'HB1606'],['Senate',texasSenate,'SB618']]){
 const parsed=F.parseCustomFeed(texasXml(chamber,'12/22/2026'),{...options,url},Parser);
 assert.equal(parsed.skipped,0);assert.equal(parsed.entries[0].bill,bill);assert.equal(parsed.entries[0].pubDate.toISOString(),'2026-12-22T00:00:00.000Z');
}
assert.equal(F.parseCustomFeed(texasXml('House','12/22/2026','<pubDate>2026-12-23T13:00:00Z</pubDate>'),{...options,url:texasHouse},Parser).entries[0].pubDate.toISOString(),'2026-12-23T13:00:00.000Z');
assert.equal(F.parseCustomFeed(texasXml('House','2/29/2028'),{...options,url:texasHouse},Parser).entries[0].pubDate.toISOString(),'2028-02-29T00:00:00.000Z');
for(const xml of [texasXml('House','2/29/2026'),texasXml('House','12/22/2026').replace('</description>',' Bills filed on 12/23/2026.</description>'),texasXml('House','12/22/2026').replace('</rss>','<channel><title>Second channel</title></channel></rss>')])assert.throws(()=>F.parseCustomFeed(xml,{...options,url:texasHouse},Parser),/No usable bill entries/);
for(const [xml,url] of [[texasXml('House','2/30/2026'),texasHouse],[texasXml('House','12/22/2026'),options.url],[texasXml('House','12/22/2026'),texasSenate],[texasXml('House','12/22/2026','<pubDate>2026-12-22T09:00:00</pubDate>'),texasHouse],[texasXml('House','12/22/2026').replace('Bills filed on','Data downloaded on'),texasHouse]])assert.throws(()=>F.parseCustomFeed(xml,{...options,url},Parser),/No usable bill entries/);
for(const bad of ['http://legislature.test/feed','https://name:secret@legislature.test/feed','javascript:alert(1)'])assert.throws(()=>F.feedUrl(bad));assert.equal(F.feedUrl(' https://legislature.test/feed '),options.url);
const html=fs.readFileSync('src/taskpane/taskpane.html','utf8'),raw=fs.readFileSync('src/taskpane/taskpane.js','utf8'),end=raw.lastIndexOf('})();');
const ui=new JSDOM(html),document=ui.window.document;let calls=[],response=rss,block=false;
const context={self:{},document,URL,TextEncoder,AbortController,setTimeout,clearTimeout,TypeError,LrrFeed:{...F,parseCustomFeed:(xml,opts)=>F.parseCustomFeed(xml,opts,Parser)},LrrWatch:W,Office:{onReady(){}},fetch:async(url,opts)=>{calls.push({url,opts});if(block)throw new TypeError('Failed to fetch');return {ok:true,text:async()=>response};}};
vm.runInNewContext(raw.slice(0,end)+'\nofficialFeedCatalog=[];self.api={state,loadCustomFeed,loadScreeningEntries,loadFeedEntries,loadFilings,renderOfficialFeeds,chooseOfficialFeed,setCatalog:rows=>officialFeedCatalog=rows};\n'+raw.slice(end),context);
let stored={};context.Office={onReady(){},AsyncResultStatus:{Succeeded:'ok'},context:{roamingSettings:{get:k=>stored[k],set:(k,v)=>{stored[k]=v;},saveAsync:cb=>cb({status:'ok'})}}};context.GraphData={getToken:async()=>'offline',listItems:async()=>[]};context.LrrScreening=require('../src/screening');context.LrrChapters=require('../src/chapters');context.LrrRouting=require('../src/routing');
const el=id=>document.getElementById(id);el('customFeedUrl').value=options.url;el('identifiers').value='HB, SB, A, S';context.LrrAmendments={};
(async()=>{const a=context.self.api;assert.equal((await a.loadCustomFeed()).length,2);assert.equal(calls[0].opts.credentials,'omit');assert.equal(calls[0].opts.referrerPolicy,'no-referrer');assert.match(el('customFeedInfo').textContent,/2 skipped/);
a.state.site={siteId:'test',auditListId:'audit'};await a.loadFilings();assert.equal(el('markWatchReviewed').disabled,true,'skipped entries cannot certify complete coverage');assert.match(el('status').textContent,/skipped 2 unsupported/);const last=stored['lrr.watchWindow'];
block=true;await a.loadFilings();assert.equal(stored['lrr.watchWindow'],last,'failed custom feeds do not advance coverage');await assert.rejects(a.loadFeedEntries(),/CORS/);assert.equal(calls.length,4,'failed custom source never falls back to a different state');
const config={stateName:'Test',terms:[],tracked:[],feedUrl:options.url,identifiers:['HB']};assert.notEqual(await W.scope(config),await W.scope({...config,feedUrl:'https://other.test/rss'}));assert.notEqual(await W.scope(config),await W.scope({...config,identifiers:['SB']}));
const catalog=JSON.parse(fs.readFileSync('feeds/official-sources.json','utf8'));
const states=JSON.parse(fs.readFileSync('feeds/official-feed-status.json','utf8'));
for(const row of catalog){
 const status=states[row.id];assert.ok(status && typeof status.ok==='boolean','official source has an availability record: '+row.id);
 if(status.ok){
  const actual=F.parseCustomFeed(fs.readFileSync('feeds/'+row.file,'utf8'),{url:row.url,identifiers:require('../src/presets').presetFor(row.state).identifiers,emptyTitles:row.emptyTitles},Parser);
  assert.equal(actual.skipped,0,'available official source parses without silently skipped entries: '+row.id);
  assert.equal(actual.total,status.items,'available official source count matches mirror metadata: '+row.id);
 }
}
a.setCatalog(catalog);el('stateName').innerHTML='<option>Kansas</option><option>Texas</option>';el('stateName').value='Kansas';el('identifiers').value='HB, SB';await a.renderOfficialFeeds();assert.equal(el('officialFeedChoice').options.length,3);el('officialFeedChoice').value='kansas-bills';a.chooseOfficialFeed();assert.equal(el('customFeedUrl').value,catalog.find(r=>r.id==='kansas-bills').url);assert.match(el('officialFeedCoverage').textContent,/200 entries/);assert.equal(JSON.parse(stored['lrr.settings']).customFeedUrl,el('customFeedUrl').value);
// Both Texas mirrors can retain older XML when an upstream fetch fails.
for(const row of catalog.filter(row=>row.state==='Texas')){
 let reads=0,available=true;
 el('customFeedUrl').value=row.url;el('identifiers').value=require('../src/presets').presetFor('Texas').identifiers.join(', ');
 const chamber=row.id==='texas-house'?'House':'Senate',bill=chamber==='House'?'HB1606':'SB618';
 context.fetch=async(url,opts)=>{assert.equal(opts.credentials,'omit');assert.equal(opts.referrerPolicy,'no-referrer');if(url.includes('official-feed-status'))return {ok:true,json:async()=>({[row.id]:{ok:available,fetchedAt:new Date().toISOString()}})};assert.ok(available,'Failed mirror XML must not be fetched');assert.ok(url.includes(row.file+'?ts='));reads++;return {ok:true,text:async()=>texasXml(chamber,'12/22/2026')};};
 const entries=await a.loadCustomFeed();assert.equal(entries.length,1);assert.equal(entries[0].bill,bill);assert.equal(entries[0].pubDate.toISOString(),'2026-12-22T00:00:00.000Z');assert.equal(entries.feedSkipped,0);assert.match(el('customFeedInfo').textContent,/Mirror fetched/);
 available=false;
 await assert.rejects(a.loadCustomFeed(),/unavailable or stale/);assert.equal(reads,1,'failed Texas mirror must not use retained XML: '+row.id);assert.match(el('customFeedInfo').textContent,/unavailable or stale/);
}
el('customFeedUrl').value=catalog.find(row=>row.id==='kansas-bills').url;el('identifiers').value='HB, SB';
let mirrorOk=true,mirrorDate=new Date().toISOString(),mirrorReads=0;
context.fetch=async(url,opts)=>{if(url.includes('official-feed-status'))return {ok:true,json:async()=>({'kansas-bills':{ok:mirrorOk,fetchedAt:mirrorDate}})};assert.match(url,/official-kansas-bills.xml/);mirrorReads++;return {ok:true,text:async()=>'<rss><channel><item><title>HB 12</title><pubDate>2026-10-28</pubDate></item></channel></rss>'};};
assert.equal((await a.loadCustomFeed()).length,1);assert.equal(mirrorReads,1,'known sources use the managed same-origin mirror');mirrorOk=false;await assert.rejects(a.loadCustomFeed(),/unavailable or stale/);assert.equal(mirrorReads,1,'failed upstream status never serves retained stale XML');mirrorOk=true;mirrorDate='2020-01-01T00:00:00Z';await assert.rejects(a.loadCustomFeed(),/unavailable or stale/);
el('stateName').value='Texas';await a.renderOfficialFeeds();assert.equal(el('officialFeedChoice').options.length,4);el('officialFeedChoice').value='texas-house';a.chooseOfficialFeed();assert.match(el('officialFeedCoverage').textContent,/House filings for today only/);
console.log('Custom RSS/Atom: identifiers, dates, safe links, unsupported formats, omitted credentials, visible CORS failure, no fallback, and source-scoped review history passed.');dom.window.close();ui.window.close();})().catch(e=>{console.error(e);process.exitCode=1;dom.window.close();ui.window.close();});
