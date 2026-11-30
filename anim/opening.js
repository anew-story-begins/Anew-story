/* Ribbon opening (replaces the key page). Two cream floral panels tied with a satin bow.
   Tap: the knot sparkles, the bow loosens and slips down off the screen, the panels slide apart
   showing warm golden light, the light grows, then the invitation appears (same handoff as the key page).
   RibbonGate.play() runs it; window.RIBBON_DONE_AT is when (ms) the light fills the screen. */
(function () {
  var root = document.documentElement, st = document.getElementById('stage');
  if (!st) return;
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
      gsap.to('#rgBowIn', { scale: 1.012, duration: 2.6, yoyo: true, repeat: -1, ease: 'sine.inOut', transformOrigin: '50% 58%' });
    }
  }
  img.onload = img.onerror = entrance; img.src = 'assets/ribbon_door.jpg?v=6';
  setTimeout(entrance, 3500);

  function sparkles() {
    if (!window.gsap) return;
    for (var i = 0; i < 26; i++) {
      var d = document.createElement('i'); d.className = 'rgS'; st.appendChild(d);
      var a = Math.random() * 6.283, r = 30 + Math.random() * 150;
      gsap.fromTo(d, { x: 195, y: 427, opacity: 1, scale: .5 + Math.random() },
        { x: 195 + Math.cos(a) * r, y: 427 + Math.sin(a) * r, opacity: 0, duration: .9 + Math.random() * .8, delay: Math.random() * .3, ease: 'power2.out',
          onComplete: function () { this.targets()[0].remove(); } });
    }
  }

  function play() {
    var hint = $('rgHint'); if (hint) hint.style.opacity = '0';
    if (!window.gsap || reduce) { $('rgBow').style.opacity = 0; $('rgGlow').style.opacity = 1; return; }
    gsap.killTweensOf('#rgBowIn');
    /* timed to the reference video (tap = 0s):
       0.35-1.05 the loops tighten   1.05-1.75 they pull through and collapse into the knot
       1.05-2.45 one long loose end slides down and hangs   2.45-3.10 everything dissolves into the invitation */
    var O = '50% 39.6%';

    /* the whole bow moves as one piece while it can be seen, so nothing ever comes apart on screen */
    gsap.set('#rgBow', { transformOrigin: '50% 39.6%' });
    gsap.timeline()
      .add(sparkles, .05)
      /* a little tug on the knot ... */
      .to('#rgBow', { scale: .965, rotation: -1.2, duration: .22, ease: 'sine.inOut' }, .3)
      /* ... then the bow slackens and starts to open */
      .to('#rgBow', { scaleX: 1.05, scaleY: .955, rotation: 1.4, y: 5, duration: .6, ease: 'sine.out' }, .52)
      .to('#rgBow', { scaleX: 1.09, scaleY: .92, rotation: -.8, y: 10, duration: .55, ease: 'sine.inOut' }, 1.12)
      /* the glow blooms from the knot and covers it ... */
      .add(sparkles, 1.15)
      .fromTo('#rgKG', { opacity: 0, scale: .08 }, { opacity: 1, scale: .95, duration: .55, ease: 'sine.out' }, 1.15)
      /* ... and inside the light the bow pulls through and is gone */
      .to('#rgBow', { scaleX: .5, scaleY: .75, duration: .35, ease: 'power1.in' }, 1.72)
      .to('#rgBow', { opacity: 0, duration: .3, ease: 'sine.in' }, 1.75)
      .to('#rgKG', { scale: 2.4, duration: .85, ease: 'sine.inOut' }, 1.95)
      .to('#stage', { opacity: 0, duration: .65, ease: 'sine.inOut' }, 2.65);
  }
  window.RIBBON_DONE_AT = 2650;
  window.RibbonGate = { play: play };
})();
