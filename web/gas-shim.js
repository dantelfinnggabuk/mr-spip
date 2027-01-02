// Pengganti google.script.run: meneruskan panggilan ke Supabase
(function(){
  // Hasil baca disimpan di memori 60 detik. Setiap simpan/hapus, login,
  // atau klik "Segarkan" mengosongkannya.
  var TTL=60000, cache={}, pending={};
  function clear(){cache={};pending={};}
  var URL_=window.API_URL+'?forceFunctionRegion=ap-southeast-1';
  function send(body){
    return fetch(URL_,{method:'POST',headers:{'content-type':'application/json','x-session':sessionStorage.getItem('mr')||''},body:body})
    .then(function(r){return r.json().then(function(j){
      if(r.status===401){alert('Sesi habis, silakan login ulang.');location.reload();return new Promise(function(){});}
      if(j.error)throw new Error(j.error);
      if(j.token)sessionStorage.setItem('mr',j.token);
      return JSON.stringify(j);});});
  }
  function call(name,args){
    var body=JSON.stringify({fn:name,args:args});
    if(!/^(get|load|cek)/.test(name)){
      if(/^(diagnostik|generate)/.test(name))return send(body);
      clear();
      return send(body).then(function(t){clear();return t;},function(e){clear();throw e;});
    }
    var key=(sessionStorage.getItem('mr')||'')+body, hit=cache[key];
    if(hit&&Date.now()-hit.at<TTL)return Promise.resolve(hit.text);
    if(pending[key])return pending[key]; // permintaan sama yang sedang berjalan dipakai bersama
    var store=cache, wait=pending;
    return wait[key]=send(body).then(function(t){
      delete wait[key];
      var res=JSON.parse(t).result;
      if(!(res&&res.ok===false))store[key]={at:Date.now(),text:t};
      return t;
    },function(e){delete wait[key];throw e;});
  }
  function runner(ok,fail){return new Proxy({},{get:function(_,name){
    if(name==='withSuccessHandler')return function(f){return runner(f,fail);};
    if(name==='withFailureHandler')return function(f){return runner(ok,f);};
    return function(){
      call(name,[].slice.call(arguments))
      .then(function(t){if(ok)ok(JSON.parse(t).result);})
      .catch(function(e){if(fail)fail(e);else console.error(e);});
    };
  }});}
  window.google={script:{get run(){return runner();}}};
  document.addEventListener('click',function(e){
    var b=e.target.closest&&e.target.closest('button');
    if(b&&b.textContent.trim()==='Segarkan')clear();
  },true);
  // "Bangunkan" server saat halaman dibuka supaya login tidak menunggu.
  fetch(URL_,{mode:'no-cors'}).catch(function(){});
})();
