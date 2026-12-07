// v4 accessibility helpers (loaded last).
// Search boxes that only had a placeholder get a real accessible name, so screen readers announce them.
// Runs again when pages are re-rendered; it only touches inputs that still have no name.
(function () {
  function nameInputs(root) {
    (root || document).querySelectorAll('input[placeholder]:not([aria-label]):not([aria-labelledby])').forEach(function (el) {
      if (el.id && document.querySelector('label[for="' + el.id + '"]')) return;
      if (el.closest('label')) return;
      el.setAttribute('aria-label', el.getAttribute('placeholder').replace(/[.…]+$/, '').trim());
    });
  }
  function start() {
    nameInputs(document);
    var pending = false;
    new MutationObserver(function () {
      if (pending) return;
      pending = true;
      requestAnimationFrame(function () { pending = false; nameInputs(document); });
    }).observe(document.body, { childList: true, subtree: true });
  }
  if (document.readyState === 'loading') document.addEventListener('DOMContentLoaded', start); else start();
})();
