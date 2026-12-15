// Preencha somente com a URL pública /exec da implantação Apps Script. Nunca coloque chaves aqui.
const EPALIC_URL = 'https://script.google.com/macros/s/AKfycbyLIcmIXPE8KCFI-9FV2vaOwrKvXnmT2KJCF1nxzbhB54Pisj2KpTdyaRYOUO5SgMCA6w/exec';
const EPALIC_DISC = [['EEC0120','Sistemas de Gestão Ambiental'],['EEC0121','Avaliação de Impactos Ambientais'],['EEC0125','Geoprocessamento Aplicado à Estudos Ambientais']];
function epalicAbrir(d){if(!EPALIC_URL){alert('Configure EPALIC_URL em epalic-link.js após implantar o backend.');return;}location.href=EPALIC_URL+'?modo=professor&disc='+encodeURIComponent(d);}
function epalicAluno(){if(!EPALIC_URL){alert('O portal EPALIC ainda não foi configurado.');return;}location.href=EPALIC_URL;}
