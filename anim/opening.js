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

  /* entrance: wait until the panels AND the bow have arrived, then show everything together in one soft fade */
  var need = ['assets/ribbon_door.jpg?v=6', 'assets/ribbon_full.webp?v=3', 'assets/intro_page.jpg?v=1'], left = need.length, shown = false;
  function entrance() {
    if (shown) return; shown = true;
    root.classList.add('ready', 'kready');
    if (window.gsap && !reduce) {
      gsap.fromTo('#stage', { opacity: 0 }, { opacity: 1, duration: .9, ease: 'power2.out' });
      gsap.fromTo('#rgHint', { opacity: 0 }, { opacity: 1, duration: .6, delay: .7, ease: 'sine.out' });
    }
  }
  ['assets/intro_clean.jpg?v=1','assets/ibf0.png?v=1','assets/ibf1.png?v=1','assets/ibf2.png?v=1','assets/ibf3.png?v=1'].forEach(function (s) { new Image().src = s; });   /* warm the cache for the intro page */
  need.forEach(function (src) { var im = new Image(); im.onload = im.onerror = function () { if (--left === 0) entrance(); }; im.src = src; });
  setTimeout(entrance, 4000);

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
      .to('#rgHL', { x: -W * .025, rotation: -2, duration: .3, ease: 'sine.out', transformOrigin: '50% 40%' }, .1)
      .to('#rgHR', { x: W * .025, rotation: 2, duration: .3, ease: 'sine.out', transformOrigin: '50% 40%' }, .12)
      /* the bow drops for 3 seconds, landing on the change in the music */
      .to('#rgHL', { y: H * .62, x: -W * .1, rotation: -14, duration: 3, ease: 'power1.in' }, .4)
      .to('#rgHR', { y: H * .62, x: W * .1, rotation: 14, duration: 3, ease: 'power1.in' }, .4)
      .to('#rgHL,#rgHR', { opacity: 0, duration: .8, ease: 'sine.in' }, 2.6)
      /* behind the panels is the real invitation card itself: clear the stage backdrop so they open straight onto it */
      .add(function () { ['rgBack', 'rgLight', 'rgGlow', 'rgRays'].forEach(function (id) { var e = $(id); if (e) e.style.display = 'none'; }); st.style.background = 'transparent'; }, 2.95)
      .to('#rgL', { x: -half, duration: 1.5, ease: 'power2.inOut' }, 3.0)
      .to('#rgR', { x: half, duration: 1.5, ease: 'power2.inOut' }, 3.0)
      .to('#rgSL,#rgSR', { opacity: 1, duration: 1.2, ease: 'sine.inOut' }, 3.0)
      .to('#stage', { opacity: 0, duration: .7, ease: 'sine.inOut' }, 4.95);
  }
  window.RIBBON_DONE_AT = 5000;
  window.RibbonGate = { play: play };
})();
