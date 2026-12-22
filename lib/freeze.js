/* Camera freezes, for the timers that stop on one body (speed gates, start timer, gated and split sprint).
   The detector sees a runner for about 0.1 s around the line, so a freeze can hide the whole crossing. This looks only at
   frames where the detector itself did not trigger, and never changes a crossing it did time. */
const FZ_MS=40; /* longer than one skipped frame at 60 fps */
const FZ_MAX=110; /* from here on a recovered time can be 70 ms or more out: warn, don't time */
let fzMs=0; /* the freeze behind the crossing freezeCheck has just timed */
let fzOld=null,fzLast=null,fzBorn=null; /* the approach's last two sightings, and a body first seen right after a freeze */
/* on: this phone is timing. appr: the detector's approach as it was before this frame. now(): rows lit in this frame alone, for one
   side of the line (-1 before, 1 past), as distances from it [nearest, farthest], or null. prev: when the last frame came.
   Returns {tc,ms} for a crossing to time, {ms} for one that may be lost, or null. */
function freezeCheck(on,t,prev,appr,now,edge){
 fzMs=0;
 const hit=(tc,ms)=>{ms=Math.round(ms);if(ms>=FZ_MAX)return{ms};fzMs=ms;return{tc,ms}};
 if(!on){fzOld=fzLast=fzBorn=null;return null}
 const dt=t-prev,skip=dt>FZ_MS;
 if(appr!==fzLast){fzOld=appr&&fzLast&&fzLast.s===appr.s?fzLast:null;fzLast=appr}
 if(fzBorn){ /* first seen right after a freeze: moving away from the line means it crossed in the freeze */
  const b=fzBorn,n=now(b.s),out=()=>{fzBorn=null};
  if(!n&&skip){out();return hit(b.t,t-b.from)} /* seen once between two freezes: it crossed in one of them */
  if(!n||n[0]>=b.n[0]+3){out();return hit(Math.max(b.from,b.t-b.n[1]*(t-b.t)/((n?n[0]:edge+1)-b.n[0])),b.t-b.from)}
  if(n[0]<b.n[0]){fzBorn=null;return null} /* coming closer: still on its approach */
  if(t-b.t>150){out();return{ms:Math.round(b.t-b.from)}}
  return null;
 }
 if(!skip)return null;
 const ms=Math.round(dt);
 if(appr&&appr.t===prev){ /* it was coming; no longer on that side means it crossed in the freeze, unless it was turning back */
  if(now(appr.s))return null;
  const v=fzOld?(appr.u-fzOld.u)/(appr.t-fzOld.t):null;
  if(v===null)return hit((prev+t)/2,dt);
  return v>0&&appr.u+v*dt>0?hit(appr.t-appr.u/v,dt):{ms};
 }
 const a=now(-1),b=now(1);
 if(!a!==!b){fzBorn={t,from:prev,s:a?-1:1,n:a||b};return null}
 return dt>75||dt>60&&(a||b)?{ms}:null; /* 75 ms: long enough to cross the whole band unseen at full speed */
}
/* how long the camera was frozen around the crossing being timed right now, 0 if it wasn't. Saved with the run, which then stays out of
   PRs and rankings. peak: the detector's list of [frame time, score], this frame last (it keeps one second) */
function freezeGap(peak){const n=peak.length,g=n>1?peak[n-1][0]-peak[n-2][0]:1000;return fzMs||(g>FZ_MS?Math.round(g):0)}
function freezeNote(list,status,m){
 const got=!!m.got,txt=(typeof m.w==='string'?m.w.slice(0,20):'A gate')+': the camera froze for '+(+m.ms||0)+' ms'+(got?' at the line, so this time is less certain and does not count as a PR. Check the photo.':'. A crossing may be missing. If the clock keeps running, cancel and run again.');
 const l=document.getElementById(list),e=document.createElement('li'),k=document.createElement('small');e.style.listStyle='none';k.style.color='var(--amb)';k.textContent=txt;e.append(k);
 if(!got){if(l.firstChild&&l.firstChild.dataset.lost)l.firstChild.remove();e.dataset.lost=1} /* waiting for a runner can take minutes: keep only the latest */
 l.prepend(e);
 if(!got){const s=document.getElementById(status);s.textContent=txt;s.className='st warn'}
}
