    </main>

    <!-- ================= REPRODUCTOR GLOBAL ================= -->
    <footer class="pm-player">
        <div class="pm-repro-info">
            <img class="pm-repro-portada" id="pmPortada" src="SongFilesAndImages_resources/PlaylistImages/default.jpg" alt="portada">
            <div class="pm-repro-textos">
                <div class="pm-repro-titulo" id="pmTitulo">Sin reproducci&oacute;n</div>
                <div class="pm-repro-artista" id="pmArtista">Selecciona una canci&oacute;n</div>
            </div>
        </div>

        <div class="pm-repro-centro">
            <div class="pm-controles">
                <button class="pm-btn-icono" id="pmBtnAnterior" title="Anterior">
                    <svg viewBox="0 0 24 24" fill="currentColor"><path d="M6 6h2v12H6zm3.5 6 8.5 6V6z"/></svg>
                </button>
                <button class="pm-btn-play" id="pmBtnPlay" title="Reproducir / Pausar">
                    <svg id="pmIconoPlay" viewBox="0 0 24 24" fill="currentColor"><path d="M8 5v14l11-7z"/></svg>
                </button>
                <button class="pm-btn-icono" id="pmBtnSiguiente" title="Siguiente">
                    <svg viewBox="0 0 24 24" fill="currentColor"><path d="M16 6h2v12h-2zM6 18l8.5-6L6 6z"/></svg>
                </button>
                <button class="pm-btn-icono" id="pmBtnAleatorio" title="Aleatorio">
                    <svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round"><path d="M16 3h5v5M4 20 21 3M21 16v5h-5M15 15l6 6M4 4l5 5"/></svg>
                </button>
                <button class="pm-btn-icono" id="pmBtnRepetir" title="Repetir">
                    <svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><path d="m17 2 4 4-4 4"/><path d="M3 11v-1a4 4 0 0 1 4-4h14"/><path d="m7 22-4-4 4-4"/><path d="M21 13v1a4 4 0 0 1-4 4H3"/></svg>
                </button>
            </div>

            <div class="pm-barra-wrap">
                <span class="pm-tiempo" id="pmTiempoActual">0:00</span>
                <div class="pm-barra" id="pmBarra">
                    <div class="pm-barra-progreso" id="pmProgreso"></div>
                </div>
                <span class="pm-tiempo" id="pmTiempoTotal">0:00</span>
            </div>
        </div>

        <div class="pm-repro-derecha">
            <button class="pm-btn-icono" id="pmBtnSilencio" title="Silenciar">
                <svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><path d="M11 5 6 9H2v6h4l5 4z"/><path d="M15.5 8.5a5 5 0 0 1 0 7"/><path d="M18.5 5.5a9 9 0 0 1 0 13"/></svg>
            </button>
            <div class="pm-volumen" id="pmVolumen">
                <div class="pm-volumen-nivel" id="pmVolumenNivel"></div>
            </div>
        </div>
    </footer>

</div>

<audio id="pmAudio" preload="metadata"></audio>

<script>
/* =====================================================================
   POLIMUSIC - Reproductor y efectos interactivos
   ===================================================================== */
(function () {
    'use strict';

    var audio    = document.getElementById('pmAudio');
    var btnPlay  = document.getElementById('pmBtnPlay');
    var icoPlay  = document.getElementById('pmIconoPlay');
    var barra    = document.getElementById('pmBarra');
    var progreso = document.getElementById('pmProgreso');
    var tActual  = document.getElementById('pmTiempoActual');
    var tTotal   = document.getElementById('pmTiempoTotal');
    var vol      = document.getElementById('pmVolumen');
    var volNivel = document.getElementById('pmVolumenNivel');
    var elTitulo = document.getElementById('pmTitulo');
    var elArtista= document.getElementById('pmArtista');
    var elPortada= document.getElementById('pmPortada');

    var cola      = [];      /* lista de reproduccion actual */
    var indice    = -1;
    var aleatorio = false;
    var repetir   = false;

    var SVG_PLAY  = '<path d="M8 5v14l11-7z"/>';
    var SVG_PAUSA = '<path d="M6 5h4v14H6zm8 0h4v14h-4z"/>';

    function fmt(s) {
        if (!isFinite(s) || s < 0) s = 0;
        var m = Math.floor(s / 60);
        var r = Math.floor(s % 60);
        return m + ':' + (r < 10 ? '0' : '') + r;
    }

    function pintar(icono) { if (icoPlay) icoPlay.innerHTML = icono; }

    /* ---------- Cargar y reproducir una pista ---------- */
    function cargar(pista, lista, ind) {
        if (!pista || !pista.src) return;
        if (lista && lista.length) { cola = lista.slice(); }
        if (typeof ind === 'number' && ind >= 0) { indice = ind; }

        audio.src = pista.src;
        if (elTitulo)  elTitulo.textContent  = pista.titulo  || 'Sin titulo';
        if (elArtista) elArtista.textContent = pista.artista || 'Artista desconocido';
        if (elPortada && pista.portada) elPortada.src = pista.portada;

        marcarSonando(pista.id);
        audio.volume = (volNivel ? parseFloat(volNivel.style.width) : 70) / 100 || 0.7;
        audio.play().catch(function () { pintar(SVG_PLAY); });
        registrarReproduccion(pista.id);
    }

    function marcarSonando(id) {
        document.querySelectorAll('.pm-fila').forEach(function (f) {
            f.classList.toggle('sonando', f.getAttribute('data-id') === String(id));
        });
    }

    /* ---------- Historial: incrementa PLAYS en el servidor ---------- */
    var registrados = {};
    function registrarReproduccion(id) {
        if (!id || registrados[id]) return;
        registrados[id] = true;
        fetch('api_reproducir.asp?id=' + encodeURIComponent(id), { credentials: 'same-origin' })
            .then(function (r) { return r.json(); })
            .then(function (d) {
                if (d && d.ok) {
                    document.querySelectorAll('.pm-fila[data-id="' + id + '"] .pm-fila-plays').forEach(function (c) {
                        c.textContent = d.plays + ' REP';
                    });
                }
            })
            .catch(function () {});
    }

    /* ---------- Controles ---------- */
    if (btnPlay) {
        btnPlay.addEventListener('click', function () {
            if (!audio.src) {
                var primera = document.querySelector('.pm-fila');
                if (primera) primera.click();
                return;
            }
            if (audio.paused) { audio.play().catch(function(){}); }
            else { audio.pause(); }
        });
    }

    if (barra) {
        barra.addEventListener('click', function (e) {
            var r = barra.getBoundingClientRect();
            if (audio.duration) audio.currentTime = ((e.clientX - r.left) / r.width) * audio.duration;
        });
    }

    if (vol) {
        vol.addEventListener('click', function (e) {
            var r = vol.getBoundingClientRect();
            var p = Math.max(0, Math.min(1, (e.clientX - r.left) / r.width));
            audio.volume = p;
            if (volNivel) volNivel.style.width = (p * 100) + '%';
        });
    }

    var btnSilencio = document.getElementById('pmBtnSilencio');
    if (btnSilencio) {
        btnSilencio.addEventListener('click', function () {
            audio.muted = !audio.muted;
            btnSilencio.style.color = audio.muted ? 'var(--pm-rojo)' : '';
        });
    }

    function vecino(paso) {
        if (!cola.length) return;
        if (aleatorio) {
            var n;
            do { n = Math.floor(Math.random() * cola.length); } while (cola.length > 1 && n === indice);
            indice = n;
        } else {
            indice = indice + paso;
            if (indice < 0) indice = cola.length - 1;
            if (indice >= cola.length) indice = 0;
        }
        var p = cola[indice];
        if (p) { audio.src = p.src; if (elTitulo) elTitulo.textContent = p.titulo; if (elArtista) elArtista.textContent = p.artista; if (elPortada && p.portada) elPortada.src = p.portada; marcarSonando(p.id); audio.play().catch(function(){}); registrarReproduccion(p.id); }
    }

    var bAnt = document.getElementById('pmBtnAnterior');
    var bSig = document.getElementById('pmBtnSiguiente');
    var bAle = document.getElementById('pmBtnAleatorio');
    var bRep = document.getElementById('pmBtnRepetir');

    if (bAnt) bAnt.addEventListener('click', function () { vecino(-1); });
    if (bSig) bSig.addEventListener('click', function () { vecino(1); });
    if (bAle) bAle.addEventListener('click', function () {
        aleatorio = !aleatorio;
        bAle.style.color = aleatorio ? 'var(--pm-rojo)' : '';
        bAle.style.borderColor = aleatorio ? 'var(--pm-rojo)' : '';
    });
    if (bRep) bRep.addEventListener('click', function () {
        repetir = !repetir;
        bRep.style.color = repetir ? 'var(--pm-rojo)' : '';
        bRep.style.borderColor = repetir ? 'var(--pm-rojo)' : '';
    });

    /* ---------- Eventos del audio ---------- */
    audio.addEventListener('timeupdate', function () {
        if (audio.duration) {
            if (progreso) progreso.style.width = (audio.currentTime / audio.duration * 100) + '%';
            if (tActual)  tActual.textContent  = fmt(audio.currentTime);
        }
    });
    audio.addEventListener('loadedmetadata', function () {
        if (tTotal) tTotal.textContent = fmt(audio.duration);
    });
    audio.addEventListener('play',  function () { pintar(SVG_PAUSA); });
    audio.addEventListener('pause', function () { pintar(SVG_PLAY);  });
    audio.addEventListener('ended', function () {
        if (repetir) { audio.currentTime = 0; audio.play().catch(function(){}); }
        else { vecino(1); }
    });

    /* ---------- Delegacion: clic en cualquier fila de cancion ---------- */
    document.addEventListener('click', function (e) {
        var fila = e.target.closest && e.target.closest('.pm-fila');
        if (!fila || !fila.getAttribute('data-src')) return;
        var todas = Array.prototype.slice.call(document.querySelectorAll('.pm-fila[data-src]'));
        var lista = todas.map(function (f) {
            return {
                id: f.getAttribute('data-id'),
                src: f.getAttribute('data-src'),
                titulo: f.getAttribute('data-titulo'),
                artista: f.getAttribute('data-artista'),
                portada: f.getAttribute('data-portada')
            };
        });
        var pos = todas.indexOf(fila);
        var p = lista[pos];
        cargar(p, lista, pos);
    });

    /* ---------- Efectos: reloj, particulas, hamburguesa ---------- */
    var reloj = document.getElementById('pmReloj');
    if (reloj) {
        setInterval(function () {
            var d = new Date();
            var p = function (n) { return (n < 10 ? '0' : '') + n; };
            reloj.textContent = p(d.getHours()) + ':' + p(d.getMinutes()) + ':' + p(d.getSeconds());
        }, 1000);
    }

    var hamb = document.getElementById('pmHamburguesa');
    var side = document.getElementById('pmSidebar');
    if (hamb && side) {
        hamb.addEventListener('click', function () { side.classList.toggle('abierto'); });
        document.addEventListener('click', function (e) {
            if (window.innerWidth <= 860 && side.classList.contains('abierto') &&
                !side.contains(e.target) && !hamb.contains(e.target)) {
                side.classList.remove('abierto');
            }
        });
    }

    /* Ondas de impacto tipo OSU! al hacer clic */
    document.addEventListener('click', function (e) {
        var o = document.createElement('span');
        o.style.cssText = 'position:fixed;left:' + e.clientX + 'px;top:' + e.clientY +
            'px;width:14px;height:14px;margin:-7px 0 0 -7px;border:2px solid #FF0033;border-radius:50%;' +
            'pointer-events:none;z-index:100000;box-shadow:0 0 14px rgba(255,0,51,.8);';
        document.body.appendChild(o);
        o.animate(
            [{ transform: 'scale(.35)', opacity: 1 }, { transform: 'scale(3.4)', opacity: 0 }],
            { duration: 480, easing: 'cubic-bezier(.22,.61,.36,1)' }
        ).onfinish = function () { o.remove(); };
    });

    /* Efecto tilt 3D en tarjetas */
    document.querySelectorAll('.pm-tarjeta').forEach(function (t) {
        t.addEventListener('mousemove', function (e) {
            var r = t.getBoundingClientRect();
            var x = (e.clientX - r.left) / r.width - .5;
            var y = (e.clientY - r.top) / r.height - .5;
            t.style.transform = 'translateY(-5px) perspective(760px) rotateY(' + (x * 5) + 'deg) rotateX(' + (-y * 5) + 'deg)';
        });
        t.addEventListener('mouseleave', function () { t.style.transform = ''; });
    });

    /* Buscador en vivo del catalogo */
    var buscador = document.getElementById('pmBuscar');
    if (buscador) {
        buscador.addEventListener('input', function () {
            var q = this.value.toLowerCase().trim();
            document.querySelectorAll('[data-buscar]').forEach(function (n) {
                var txt = (n.getAttribute('data-buscar') || '').toLowerCase();
                n.style.display = (!q || txt.indexOf(q) !== -1) ? '' : 'none';
            });
            var sinRes = document.getElementById('pmSinResultados');
            if (sinRes) {
                var visibles = document.querySelectorAll('[data-buscar]:not([style*="display: none"])').length;
                sinRes.classList.toggle('pm-oculto', visibles > 0);
            }
        });
    }

    window.PoliMusic = { cargar: cargar, audio: audio };
})();
</script>
</body>
</html>
