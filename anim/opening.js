/* Ribbon opening (replaces the key page). Two cream floral panels tied with a satin bow.
   Tap: the knot sparkles, the bow loosens and slips down off the screen, the panels slide apart
   showing warm golden light, the light grows, then the invitation appears (same handoff as the key page).
   RibbonGate.play() runs it; window.RIBBON_DONE_AT is when (ms) the light fills the screen. */
(function () {
  var root = document.documentElement, st = document.getElementById('stage');
  if (!st) return;
  (function () { var h = document.getElementById('rgHint'); if (h) document.body.appendChild(h); })();   /* 'Tap to open' sits at the bottom of the real screen */
  var reduce = matchMedia('(prefers-reduced-motion: reduce)').matches;
  function $(id) { return document.getElementById(id); }

  /* entrance: wait for the panel picture, then fade in (never half-loaded) */
  var img = new Image(), shown = false;
  function entrance() {
    if (shown) return; shown = true;
    root.classList.add('ready', 'kready');
    if (window.gsap && !reduce) {
      gsap.fromTo('#bd1', { opacity: 0 }, { opacity: 1, duration: 1.2, ease: 'power2.out' });
      gsap.fromTo('#rgIn', { opacity: 0, scale: 1.03 }, { opacity: 1, scale: 1, duration: 1.3, ease: 'power2.out' });
      gsap.fromTo('#rgBow', { y: -8, opacity: 0 }, { y: 0, opacity: 1, duration: 1.1, delay: .35, ease: 'power2.out' });

    }
  }
  img.onload = img.onerror = entrance; img.src = 'assets/ribbon_door.jpg?v=6';
  setTimeout(entrance, 3500);

  function sparkles() {
    if (!window.gsap) return;
    for (var i = 0; i < 26; i++) {
      var d = document.createElement('i'); d.className = 'rgS'; st.appendChild(d);
      var a = Math.random() * 6.283, r = 30 + Math.random() * 150;
      gsap.fromTo(d, { x: 195, y: 422, opacity: 1, scale: .5 + Math.random() },
        { x: 195 + Math.cos(a) * r, y: 422 + Math.sin(a) * r, opacity: 0, duration: .9 + Math.random() * .8, delay: Math.random() * .3, ease: 'power2.out',
          onComplete: function () { this.targets()[0].remove(); } });
    }
  }

  /* opens like the door video: a sparkle at the knot, the bow parts down the middle, each half slips
     outward and falls away to its side, then the two panels slide open onto the invitation */
  function play() {
    var hint = $('rgHint'); if (hint) hint.style.opacity = '0';
    if (!window.gsap || reduce) { $('rgBow').style.opacity = 0; return; }
    var W = 390, H = 844, half = W * .5;
    gsap.timeline()
      .add(sparkles, 0)
      .fromTo('#rgBow', { filter: 'brightness(1)' }, { filter: 'brightness(1.2)', duration: .25, yoyo: true, repeat: 1, ease: 'sine.inOut' }, 0)
      .to('#rgHL', { x: -W * .025, rotation: -2, duration: .3, ease: 'sine.out', transformOrigin: '50% 40%' }, .35)
      .to('#rgHR', { x: W * .025, rotation: 2, duration: .3, ease: 'sine.out', transformOrigin: '50% 40%' }, .38)
      .to('#rgHL', { y: H * .55, x: -W * .09, rotation: -13, duration: 1.1, ease: 'power2.in' }, .62)
      .to('#rgHR', { y: H * .55, x: W * .09, rotation: 13, duration: 1.1, ease: 'power2.in' }, .68)
      .to('#rgHL,#rgHR', { opacity: 0, duration: .55, ease: 'sine.in' }, 1.15)
      .to('#rgL', { x: -half, duration: 1.5, ease: 'power2.inOut' }, 1.45)
      .to('#rgR', { x: half, duration: 1.5, ease: 'power2.inOut' }, 1.45)
      .to('#rgSL,#rgSR', { opacity: 1, duration: 1.2, ease: 'sine.inOut' }, 1.45)
      .fromTo('#rgLight', { scale: 1.12 }, { scale: 1, duration: 2, ease: 'power1.out' }, 1.45)
      .to('#stage', { opacity: 0, duration: .7, ease: 'sine.inOut' }, 3.4);
  }
  window.RIBBON_DONE_AT = 3450;
  window.RibbonGate = { play: play };
})();
