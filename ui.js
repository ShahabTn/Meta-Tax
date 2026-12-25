const $ = id => document.getElementById(id);
const list = names => { $('files').replaceChildren(...names.map(n => Object.assign(document.createElement('li'), { textContent: n }))); };
const rates = r => { $('rates').textContent = [r.ok ? `Kurse vorhanden bis ${r.until}` : 'Noch keine Kurse geladen.', r.error].filter(Boolean).join(' – '); };
$('pick').onclick = async () => list(await api.call('pick'));
$('clear').onclick = async () => list(await api.call('clear'));
$('dl').onclick = async () => { $('rates').textContent = 'Lade …'; rates(await api.call('rates-download')); };
$('rf').onclick = async () => rates(await api.call('rates-file'));
$('run').onclick = async () => {
  $('run').disabled = true; $('out').textContent = 'Starte …';
  const r = await api.call('run', { name: $('name').value.trim(), taxId: $('tax').value.trim(), year: Number($('year').value), offset: Number($('offset').value) || 0 });
  $('out').textContent = r.message; $('run').disabled = false;
};
api.onProgress(t => { $('out').textContent = t; });
// Angaben bleiben nur lokal auf diesem Mac gespeichert, nicht im Code
for (const id of ['name', 'tax']) {
  $(id).value = localStorage.getItem(id) || '';
  $(id).oninput = () => localStorage.setItem(id, $(id).value);
}
const auto = async () => { $('rates').textContent = 'Prüfe Kurse …'; rates(await api.call('rates-auto', Number($('year').value))); };
$('year').onchange = auto;
auto();
