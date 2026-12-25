const $ = id => document.getElementById(id);
const list = names => { $('files').replaceChildren(...names.map(n => Object.assign(document.createElement('li'), { textContent: n }))); };
const rates = r => { $('rates').textContent = r.ok ? `Kurse vorhanden bis ${r.until}` : (r.error || 'Noch keine Kurse geladen.'); };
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
api.call('rates-info').then(rates);
