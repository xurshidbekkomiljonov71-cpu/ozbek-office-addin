(() => {
  const $ = id => document.getElementById(id);
  const map = {"А":"A","Б":"B","В":"V","Г":"G","Д":"D","Е":"E","Ё":"Yo","Ж":"J","З":"Z","И":"I","Й":"Y","К":"K","Л":"L","М":"M","Н":"N","О":"O","П":"P","Р":"R","С":"S","Т":"T","У":"U","Ф":"F","Х":"X","Ц":"Ts","Ч":"Ç","Ш":"Ş","Щ":"Şç","Ъ":"ʼ","Ы":"I","Ь":"","Э":"E","Ю":"Yu","Я":"Ya","Ў":"Ö","Ғ":"Ğ","Қ":"Q","Ҳ":"H","а":"a","б":"b","в":"v","г":"g","д":"d","е":"e","ё":"yo","ж":"j","з":"z","и":"i","й":"y","к":"k","л":"l","м":"m","н":"n","о":"o","п":"p","р":"r","с":"s","т":"t","у":"u","ф":"f","х":"x","ц":"ts","ч":"ç","ш":"ş","щ":"şç","ъ":"ʼ","ы":"i","ь":"","э":"e","ю":"yu","я":"ya","ў":"ö","ғ":"ğ","қ":"q","ҳ":"h"};
  const cyr = /[А-Яа-яЁёЎўҒғҚқҲҳ]/;
  function cyrConvert(s){let o="";for(let i=0;i<s.length;i++){let ch=s[i],v=map[ch];if(v===undefined){o+=ch;continue;}if(ch===ch.toLowerCase()){o+=v;continue;}let n=s[i+1],all=n&&n===n.toUpperCase()&&n!==n.toLowerCase();o+=all?v.toUpperCase():v.charAt(0).toUpperCase()+v.slice(1).toLowerCase();}return o;}
  function latConvert(s){s=s.replace(/([oO])['’‘ʻʼ`´]/g,(_,c)=>c==='O'?'Ö':'ö').replace(/([gG])['’‘ʻʼ`´]/g,(_,c)=>c==='G'?'Ğ':'ğ').replace(/sh/gi,m=>m==='SH'?'Ş':m[0]==='S'?'Ş':'ş').replace(/ch/gi,m=>m==='CH'?'Ç':m[0]==='C'?'Ç':'ç');return s.replace(/([A-Za-zÖöĞğŞşÇç])['’‘ʻʼ`´]([A-Za-zÖöĞğŞşÇç])/g,'$1ʼ$2');}
  function convert(s,m){return (m==='auto'?(cyr.test(s)?'cyrillic':'latin'):m)==='cyrillic'?cyrConvert(s):latConvert(s);}
  $('convertPreview').onclick=()=>{$('resultText').value=convert($('sourceText').value,$('sourceMode').value);$('status').textContent='Konvertatsiya tayyor.';};
  $('copyResult').onclick=async()=>{if(!$('resultText').value){$('status').textContent='Avval konvertatsiya qiling.';return;}try{await navigator.clipboard.writeText($('resultText').value);$('status').textContent='Natija nusxalandi.';}catch(e){$('status').textContent='Nusxalash uchun HTTPS saytni oching yoki natijani qo‘lda belgilang.';}};
})();
