const $ = id => document.getElementById(id);
const say = msg => { $('status').textContent = msg || ''; };
let editing = null; // {id, left, top} of the equation loaded for editing

function render() {
  const node = MathJax.tex2svg($('tex').value, { display: true });
  const svg = node.querySelector('svg');
  const error = svg.querySelector('[data-mml-node="merror"]');
  say(error ? 'Erreur LaTeX : ' + (error.getAttribute('title') || error.textContent) : '');
  const [, , w, h] = svg.getAttribute('viewBox').split(' ').map(Number);
  const size = Number($('size').value) || 24;
  const width = w / 1000 * size, height = h / 1000 * size; // MathJax: 1000 units = 1 em
  const out = svg.cloneNode(true);
  out.setAttribute('xmlns', 'http://www.w3.org/2000/svg');
  out.setAttribute('width', width + 'pt');
  out.setAttribute('height', height + 'pt');
  out.removeAttribute('style');
  const xml = new XMLSerializer().serializeToString(out).replace(/currentColor/g, $('color').value);
  $('preview').innerHTML = xml;
  return { xml, width, height, error: !!error };
}

function insertSvg(eq, position) {
  return new Promise((resolve, reject) => {
    const options = { coercionType: Office.CoercionType.XmlSvg, imageWidth: eq.width, imageHeight: eq.height };
    if (position) { options.imageLeft = position.left; options.imageTop = position.top; }
    Office.context.document.setSelectedDataAsync(eq.xml, options, r =>
      r.status === Office.AsyncResultStatus.Succeeded ? resolve() : reject(new Error(r.error.message)));
  });
}

const canTag = () => Office.context.requirements.isSetSupported('PowerPointApi', '1.5');

async function shapeIds() {
  return PowerPoint.run(async ctx => {
    const shapes = ctx.presentation.getSelectedSlides().getItemAt(0).shapes;
    shapes.load('items/id');
    await ctx.sync();
    return shapes.items.map(s => s.id);
  });
}

// Stores the source on the new picture so that it can be edited later.
async function tagNewShape(before, data) {
  await PowerPoint.run(async ctx => {
    const shapes = ctx.presentation.getSelectedSlides().getItemAt(0).shapes;
    shapes.load('items/id');
    await ctx.sync();
    const added = shapes.items.filter(s => !before.includes(s.id));
    if (added.length !== 1) throw new Error('image introuvable');
    added[0].tags.add('LATEX', JSON.stringify(data));
    await ctx.sync();
  });
}

async function insert(replacing) {
  const eq = render();
  if (eq.error) return false;
  const data = { tex: $('tex').value, size: $('size').value, color: $('color').value };
  let before = null;
  if (canTag()) { try { before = await shapeIds(); } catch (e) { before = null; } }
  try { await insertSvg(eq, replacing); } catch (e) { say('Insertion impossible : ' + e.message); return false; }
  if (!before) { say('Insérée, mais la source n\'est pas enregistrée.'); return true; }
  try { await tagNewShape(before, data); }
  catch (e) { say('Insérée, mais la source n\'est pas enregistrée : ' + e.message); }
  return true;
}

async function load() {
  if (!canTag()) return say('Modification non prise en charge ici.');
  try {
    await PowerPoint.run(async ctx => {
      const shapes = ctx.presentation.getSelectedShapes();
      shapes.load('items/id,items/left,items/top');
      await ctx.sync();
      if (shapes.items.length !== 1) return say('Sélectionnez une seule équation.');
      const shape = shapes.items[0];
      const tag = shape.tags.getItemOrNullObject('LATEX');
      tag.load('value');
      await ctx.sync();
      if (tag.isNullObject) return say('Aucune source LaTeX sur cet objet.');
      const data = JSON.parse(tag.value);
      $('tex').value = data.tex; $('size').value = data.size; $('color').value = data.color;
      editing = { id: shape.id, left: shape.left, top: shape.top };
      render();
    });
  } catch (e) { say('Lecture impossible : ' + e.message); }
}

async function replace() {
  if (!editing) return say('Chargez d\'abord une équation.');
  const old = editing;
  try {
    // Deselect first, so the new picture does not overwrite the selection.
    await PowerPoint.run(async ctx => { ctx.presentation.getSelectedSlides().getItemAt(0).setSelectedShapes([]); await ctx.sync(); });
    if (!await insert(old)) return;
    await PowerPoint.run(async ctx => {
      ctx.presentation.getSelectedSlides().getItemAt(0).shapes.getItem(old.id).delete();
      await ctx.sync();
    });
    editing = null;
  } catch (e) { say('Remplacement impossible : ' + e.message); }
}

// Follow Office's theme when it reports one, otherwise the system setting.
function applyTheme() {
  const bg = Office.context.officeTheme && Office.context.officeTheme.bodyBackgroundColor;
  let dark = window.matchMedia('(prefers-color-scheme: dark)').matches;
  if (/^#[0-9a-f]{6}$/i.test(bg || '')) {
    const [r, g, b] = [1, 3, 5].map(i => parseInt(bg.slice(i, i + 2), 16));
    dark = r + g + b < 384;
  }
  document.documentElement.classList.toggle('dark', dark);
}

Office.onReady(() => MathJax.startup.promise.then(() => {
  applyTheme();
  ['tex', 'size', 'color'].forEach(id => $(id).addEventListener('input', render));
  $('tex').addEventListener('keydown', e => { if (e.key === 'Enter' && (e.ctrlKey || e.metaKey)) { e.preventDefault(); insert(); } });
  $('insert').onclick = () => insert();
  $('load').onclick = load;
  $('replace').onclick = replace;
  render();
}));
