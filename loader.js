/* TV360 loading screen: ring closes 0->360, logo, הפקה | שיווק | הצלחה. Shared by all pages. ?noload skips it. */
(function(){
  var MARKUP="<div id=\"loader\" role=\"status\" aria-label=\"טוען\">\n  <div class=\"ld-stage\">\n    <svg class=\"ring\" viewBox=\"0 0 240 240\" fill=\"none\" aria-hidden=\"true\">\n      <defs><linearGradient id=\"ldGrad\" x1=\"0\" y1=\"0\" x2=\"1\" y2=\"1\"><stop offset=\"0\" stop-color=\"#0096ff\"/><stop offset=\"1\" stop-color=\"#00d4ff\"/></linearGradient></defs>\n      <circle class=\"ld-track\" cx=\"120\" cy=\"120\" r=\"108\" stroke-width=\"5\"/>\n      <circle class=\"ld-prog\" id=\"ldProg\" cx=\"120\" cy=\"120\" r=\"108\" stroke-width=\"5\" stroke-dasharray=\"678.58\" stroke-dashoffset=\"678.58\"/>\n      <circle class=\"ld-node\" id=\"ldN0\" cx=\"120\" cy=\"12\" r=\"5\"/>\n      <circle class=\"ld-node\" id=\"ldN1\" cx=\"213.53\" cy=\"174\" r=\"5\"/>\n      <circle class=\"ld-node\" id=\"ldN2\" cx=\"26.47\" cy=\"174\" r=\"5\"/>\n      <g id=\"ldOrbit\" style=\"transform-origin:120px 120px\"><circle class=\"ld-dot\" cx=\"120\" cy=\"12\" r=\"6\"/></g>\n    </svg>\n    <div class=\"ld-core\">\n      <img class=\"ld-logo\" src=\"assets/logo-white-192.png\" alt=\"TV Production\" width=\"1420\" height=\"1090\">\n      <div class=\"ld-deg\" id=\"ldDeg\">0°</div>\n    </div>\n  </div>\n  <div class=\"ld-words\" aria-hidden=\"true\"><span id=\"ldW0\">הפקה</span><i>|</i><span id=\"ldW1\">שיווק</span><i>|</i><span id=\"ldW2\">הצלחה</span></div>\n</div>";
  (function(){
  var root=document.documentElement;
  var reduce0=window.matchMedia&&matchMedia("(prefers-reduced-motion: reduce)").matches;
  if(reduce0||/[?&]noload/.test(location.search)){window.__loaderDone=true;return;}
  document.body.insertAdjacentHTML("afterbegin",MARKUP);
  var L=document.getElementById("loader");
  var reduce=window.matchMedia&&matchMedia("(prefers-reduced-motion: reduce)").matches;
  if(reduce||/[?&]noload/.test(location.search)){L.remove();return;}
  root.classList.add("loading");
  var prog=document.getElementById("ldProg"),orb=document.getElementById("ldOrbit"),deg=document.getElementById("ldDeg"),C=678.58,
      nodes=[0,1,2].map(function(i){return document.getElementById("ldN"+i)}),words=[0,1,2].map(function(i){return document.getElementById("ldW"+i)}),
      DUR=2400,t0=null,pageReady=document.readyState==="complete",finished=false;
  if(!pageReady)window.addEventListener("load",function(){pageReady=true});
  var ease=function(t){return t<.5?4*t*t*t:1-Math.pow(-2*t+2,3)/2};
  function finish(){
    if(finished)return;finished=true;
    L.classList.add("closed");
    setTimeout(function(){L.classList.add("out");root.classList.remove("loading");setTimeout(function(){L.remove();window.__loaderDone=true;document.dispatchEvent(new Event("loader-done"))},800)},550);
  }
  function frame(now){
    if(t0===null)t0=now;
    var p=Math.min((now-t0)/DUR,1),a=ease(p)*360;
    prog.style.strokeDashoffset=C*(1-a/360);
    orb.style.transform="rotate("+a+"deg)";
    deg.textContent=Math.round(a)+"°";
    [0,120,240].forEach(function(th,i){var on=a>=th+(i?0:4);nodes[i].classList.toggle("on",on);words[i].classList.toggle("on",on)});
    if(p<1)return requestAnimationFrame(frame);
    // wait (max ~2s extra) for the page to finish loading, then close the circle
    var waited=0;(function wait(){if(pageReady||waited>2000)return finish();waited+=100;setTimeout(wait,100)})();
  }
  requestAnimationFrame(frame);
  setTimeout(function(){root.classList.remove("loading");finish()},7000); // safety net
})();
})();
