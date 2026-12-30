// Pengganti google.script.run: meneruskan panggilan ke Supabase
(function(){
  function runner(ok,fail){return new Proxy({},{get:function(_,name){
    if(name==='withSuccessHandler')return function(f){return runner(f,fail);};
    if(name==='withFailureHandler')return function(f){return runner(ok,f);};
    return function(){
      var args=[].slice.call(arguments);
      fetch(window.API_URL+'?forceFunctionRegion=ap-southeast-1',{method:'POST',headers:{'content-type':'application/json','x-session':sessionStorage.getItem('mr')||''},body:JSON.stringify({fn:name,args:args})})
      .then(function(r){return r.json().then(function(j){
        if(r.status===401){alert('Sesi habis, silakan login ulang.');location.reload();return;}
        if(j.error)throw new Error(j.error);
        if(j.token)sessionStorage.setItem('mr',j.token);
        if(ok)ok(j.result);});})
      .catch(function(e){if(fail)fail(e);else console.error(e);});
    };
  }});}
  window.google={script:{get run(){return runner();}}};
})();
