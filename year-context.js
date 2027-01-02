/* GESMS V12.0 - calendar-year isolation, Korea time. Production release. */
(function(){
  'use strict';
  const today=()=>new Intl.DateTimeFormat('sv-SE',{timeZone:'Asia/Seoul',year:'numeric',month:'2-digit',day:'2-digit'}).format(new Date());
  const realYear=Number(today().slice(0,4));
  const params=new URLSearchParams(location.search);
  const requested=Number(params.get('year'));
  const maxYear=Math.max(2027,realYear);
  const selected=params.get('asof')===String(realYear)&&Number.isInteger(requested)&&requested>=2026&&requested<=maxYear?requested:realYear;
  const year=Math.max(2026,selected), first=year+'-01-01', last=year+'-12-31';
  const ref=()=>year<realYear?last:year>realYear?first:today();
  const directory=year===2026?'./':'./years/'+year+'/';
  const base=new URL('./',location.href);
  const m=location.hostname.match(/^([a-z0-9-]+)\.github\.io$/i);
  const parts=base.pathname.split('/').filter(Boolean);
  // GitHub Pages project repository, including the existing gesms-v10 production site.
  const repo=m&&parts.length===1?{owner:m[1],name:parts[0]}:null;
  const Y=window.GESMS_YEAR={year,realYear,first,last,directory,repo,today,ref,hasDate:d=>typeof d==='string'&&d>=first&&d<=last,month:()=>ref().slice(0,7),archive:year<realYear,
    file:name=>directory+encodeURIComponent(name),
    annualScript:name=>{document.write('<script src="'+directory+name+'?v=12.0-stable"><\/script>')},
    select:y=>{const u=new URL(location.href);u.searchParams.set('year',String(y));u.searchParams.set('asof',String(realYear));location.assign(u.href)},
    init:()=>{
      const s=document.getElementById('gesmsYearSelect');
      if(s){for(let y=2026;y<=maxYear;y++)s.add(new Option(y+'년'+(y===realYear?' (현재)':''),String(y)));s.value=String(year);s.onchange=()=>Y.select(Number(s.value));}
      const badge=document.getElementById('gesmsYearInfo');
      if(badge)badge.textContent=year<realYear?year+'년 보관 자료':year===realYear?year+'년 운영 자료':year+'년 신규 자료';
      const rollover=()=>{if(Number(today().slice(0,4))!==realYear){const u=new URL(location.href);u.searchParams.delete('year');u.searchParams.delete('asof');location.replace(u.href)}};
      window.addEventListener('focus',rollover);document.addEventListener('visibilitychange',rollover);setInterval(rollover,30000);
    }
  };
})();
