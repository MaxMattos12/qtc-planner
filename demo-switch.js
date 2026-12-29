/* switch whose screen the demo shows */
document.getElementById('demoAs').addEventListener('change', e => { demoKey = demoKeys[e.target.value]; seen = 0; vers = {}; me = null; loaded = false; S = clone(BLANK); J = {}; C = {}; F = {}; draft = null; fd = null; linkInfo = null; day = ''; keep.set('tab', null); document.body.classList.remove('editing'); pull(); });
