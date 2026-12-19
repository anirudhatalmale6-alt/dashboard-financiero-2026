/* ============================================================
   DASHBOARD FINANCIERO - DISEÑO 2 (pestañas)
   Usa exactamente los mismos datos y calculos del dash original:
   solo reacomoda las secciones en pestañas y cambia el estilo.
   ============================================================ */
(function(){
  document.documentElement.classList.add('v2');
  document.documentElement.removeAttribute('data-theme');
  // Este diseño no guarda nada en el navegador: asi no cambia lo que el dash original
  // recuerda como abierto/cerrado.
  window.plegGuardar=function(){};

  var TABS=[
    {k:'mes',t:'Mes',ic:'cal'},
    {k:'a27',t:'Año 2027',ic:'chart'},
    {k:'a26',t:'Año 2026',ic:'calendar'},
    {k:'acum',t:'Acumulado',ic:'acum'},
    {k:'cuotas',t:'Cuotas y Compromisos',ic:'fact'},
    {k:'ingresos',t:'Ingresos',ic:'dollar'},
    {k:'modulos',t:'Módulos',ic:'office'},
    {k:'balance',t:'Balance y Patrimonio',ic:'bal'}
  ];
  // Que seccion va en que pestaña (por el id del titulo o del bloque).
  var MAP={secCuotasUnif:'cuotas',secIngresosTotales:'ingresos',secResumenAnio27:'a27',secResumenAnio:'a26',
    secResumenHistorico:'acum',histBody:'acum',kpis:'acum',secAcumuladoAnual:'acum',acumBody:'acum',
    secDetalleIngresos:'ingresos',secGraficosIngresos:'ingresos',secGraficos:'ingresos',secRanking:'ingresos',
    secModulos:'modulos',modBody:'modulos',
    secCuotas:'cuotas',secCuotasPesos:'cuotas',secVentaDolares:'cuotas',panelSections:'cuotas',
    secGastosInv:'balance',secInvBalance:'balance',invSection:'balance'};
  var FIJOS=['teamButtonsBar','teamDashView','printFilterInfo'];
  var main,cur=null,armado=false;

  function claveDe(el){
    if(el.id&&MAP[el.id])return MAP[el.id];
    if(el.id&&el.id.indexOf('plegw_')===0){var k=el.id.slice(6);if(MAP[k])return MAP[k];}
    for(var id in MAP){if(el.querySelector&&el.querySelector('#'+id))return MAP[id];}
    if(el.querySelector&&el.querySelector('#mesActualLabel'))return 'mes';
    return null;
  }
  function esFijo(el){return el.classList.contains('header')||el.classList.contains('print-header')||FIJOS.indexOf(el.id)>=0||el.id==='v2Tabs';}
  function asignar(){
    var t='mes';
    [].slice.call(main.children).forEach(function(c){
      if(esFijo(c)||c.tagName==='SCRIPT')return;
      var k=claveDe(c);if(k)t=k;
      c.setAttribute('data-v2tab',t);
    });
  }
  function abrirTodo(){
    try{Object.keys(PLEG_TITULO).forEach(function(id){setPlegable(id,true,true);});}catch(e){}
  }
  function icono(k){return '<img src="ic/'+k+'.png" alt="">';}
  function barra(){
    var b=document.createElement('div');b.id='v2Tabs';
    TABS.forEach(function(tb){
      var x=document.createElement('button');x.type='button';x.setAttribute('data-k',tb.k);
      x.innerHTML=icono(tb.ic)+'<span>'+tb.t+'</span>';
      x.onclick=function(){ir(tb.k);};
      b.appendChild(x);
    });
    var sep=document.createElement('div');sep.className='v2-sep';b.appendChild(sep);
    var hdr=main.querySelector('.header');
    main.insertBefore(b,hdr?hdr.nextSibling:main.firstChild);
  }
  function porModulo(){
    if(document.getElementById('v2PorModulo'))return;
    var mr=document.getElementById('kpiModulesRow');if(!mr)return;
    var h=document.createElement('div');h.id='v2PorModulo';h.setAttribute('data-v2tab','mes');
    h.innerHTML='<h3>Detalle por módulo</h3><span>apoyá el cursor en cualquier número para ver de dónde sale · tocá VER DASHBOARD para entrar a cada módulo</span>';
    main.insertBefore(h,mr);
  }
  function ir(k){
    if(typeof _teamDashActive!=='undefined'&&_teamDashActive&&typeof exitTeamDash==='function'){try{_exitOrig();}catch(e){}}
    cur=k;main.setAttribute('data-v2cur',k);
    [].slice.call(document.querySelectorAll('#v2Tabs button')).forEach(function(x){x.classList.toggle('on',x.getAttribute('data-k')===k);});
    try{history.replaceState(null,'','#'+k);}catch(e){}
    window.scrollTo(0,0);
    // Los graficos que estaban en una pestaña oculta se redibujan con el tamaño correcto.
    setTimeout(function(){window.dispatchEvent(new Event('resize'));},60);
  }
  // Vista de cada modulo (VER DASHBOARD): se muestra sola, con la barra de pestañas arriba.
  var _showOrig,_exitOrig;
  function envolverModulo(){
    if(typeof showTeamDash!=='function'||showTeamDash._v2)return;
    _showOrig=showTeamDash;_exitOrig=exitTeamDash;
    window.showTeamDash=function(n){
      main.setAttribute('data-v2cur','');
      [].slice.call(document.querySelectorAll('#v2Tabs button')).forEach(function(x){x.classList.remove('on');});
      var r=_showOrig.apply(this,arguments);
      var tb=document.getElementById('v2Tabs');if(tb)tb.style.display='';
      window.scrollTo(0,0);return r;
    };
    window.showTeamDash._v2=true;
    window.exitTeamDash=function(){var r=_exitOrig.apply(this,arguments);ir(cur||'mes');return r;};
  }
  function armar(){
    main=document.querySelector('main.main');if(!main||armado)return;
    armado=true;
    abrirTodo();
    barra();
    porModulo();
    asignar();
    envolverModulo();
    // Lo que el dash agrega despues (tarjetas de totales, etc.) queda en la misma pestaña
    // que el bloque que tiene arriba.
    new MutationObserver(function(ms){
      ms.forEach(function(m){[].slice.call(m.addedNodes).forEach(function(n){
        if(n.nodeType!==1||n.parentNode!==main||esFijo(n)||n.hasAttribute('data-v2tab'))return;
        var k=claveDe(n);
        if(!k){var p=n.previousElementSibling;while(p&&!p.hasAttribute('data-v2tab'))p=p.previousElementSibling;k=p?p.getAttribute('data-v2tab'):'mes';}
        n.setAttribute('data-v2tab',k);
      });});
    }).observe(main,{childList:true});
    var h=(location.hash||'').replace('#','');
    ir(TABS.some(function(t){return t.k===h;})?h:'mes');
  }
  function listo(){
    // Espera a que el dash original arme sus secciones plegables.
    var n=0;(function esperar(){
      var m=document.querySelector('main.main');
      if(m&&(m._plegArmado||n>40)){armar();return;}
      n++;setTimeout(esperar,150);
    })();
  }
  if(document.readyState==='loading')document.addEventListener('DOMContentLoaded',listo);else listo();
})();
