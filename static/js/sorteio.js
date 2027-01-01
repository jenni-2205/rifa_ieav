(function () {
  var form = document.getElementById('form-sorteio');
  if (!form) return;
  var btn = document.getElementById('btn-sortear');
  var visor = document.getElementById('visor');
  var num = document.getElementById('visor-num');
  var box = document.getElementById('ganhador');
  var elegiveis = document.getElementById('elegiveis');
  var reduzir = window.matchMedia('(prefers-reduced-motion: reduce)').matches;

  function aleatorio() {
    return String(Math.floor(Math.random() * 10000)).padStart(4, '0');
  }

  form.addEventListener('submit', function (ev) {
    ev.preventDefault();
    btn.disabled = true;
    box.hidden = true;
    visor.classList.remove('revelado');
    visor.classList.add('girando');
    var giro = reduzir ? null : setInterval(function () { num.textContent = aleatorio(); }, 60);
    var pedido = fetch(form.getAttribute('action') || '/sorteio/sortear', {
      method: 'POST',
      body: new FormData(form),
      headers: { 'X-CSRF': form.querySelector('[name=csrf]').value }
    }).then(function (r) { return r.json().then(function (d) { return { ok: r.ok, d: d }; }); });
    var espera = new Promise(function (res) { setTimeout(res, reduzir ? 0 : 3200); });
    Promise.all([pedido, espera]).then(function (v) {
      clearInterval(giro);
      visor.classList.remove('girando');
      if (!v[0].ok) {
        num.textContent = '----';
        alert(v[0].d.erro || 'Não foi possível sortear.');
        btn.disabled = false;
        return;
      }
      var d = v[0].d;
      num.textContent = d.numero;
      visor.classList.add('revelado');
      document.getElementById('g-premio').textContent = d.premio ? 'Prêmio: ' + d.premio : '';
      document.getElementById('g-nome').textContent = d.comprador;
      document.getElementById('g-resp').textContent = 'Responsável: ' + d.responsavel;
      document.getElementById('g-contato').textContent = d.contato ? 'Contato: ' + d.contato : '';
      box.hidden = false;
      elegiveis.textContent = d.restantes + (d.restantes === 1 ? ' número disponível' : ' números disponíveis') + ' para sortear';
      btn.disabled = d.restantes === 0;
    }).catch(function () {
      clearInterval(giro);
      visor.classList.remove('girando');
      alert('Falha de conexão. Tente de novo.');
      btn.disabled = false;
    });
  });
})();
