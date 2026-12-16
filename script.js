const projects = [
  { name: 'Istoria antică', file: 'Istoria antică.pptx', kind: 'pptx', size: 37223499, included: true }
];

const grid = document.querySelector('#project-grid');
const empty = document.querySelector('#empty-state');
const search = document.querySelector('#search-input');
const fileInput = document.querySelector('#file-input');
const viewerDialog = document.querySelector('#viewer-dialog');
let activeViewer = null;
let pendingPreviewName = null;
const databasePromise = new Promise((resolve, reject) => {
  const request = indexedDB.open('slideuri-library', 1);
  request.onupgradeneeded = () => request.result.createObjectStore('projects', { keyPath: 'id' });
  request.onsuccess = () => resolve(request.result);
  request.onerror = () => reject(request.error);
});

async function loadSavedProjects() {
  try {
    const db = await databasePromise;
    const saved = await new Promise((resolve, reject) => {
      const request = db.transaction('projects', 'readonly').objectStore('projects').getAll();
      request.onsuccess = () => resolve(request.result);
      request.onerror = () => reject(request.error);
    });
    for (const project of saved) {
      const restored = { ...project, url: URL.createObjectURL(project.blob) };
      const existing = projects.find(item => item.id === project.id || (!item.id && item.name === project.name));
      if (existing) Object.assign(existing, restored);
      else projects.push(restored);
    }
    render();
  } catch {
    showStorageMessage();
  }
}

async function saveProject(project, blob) {
  const db = await databasePromise;
  await new Promise((resolve, reject) => {
    const request = db.transaction('projects', 'readwrite').objectStore('projects').put({
      id: project.id, name: project.name, file: project.file, kind: project.kind, size: project.size, blob
    });
    request.onsuccess = () => resolve();
    request.onerror = () => reject(request.error);
  });
}

function showStorageMessage() {
  let message = document.querySelector('#storage-message');
  if (!message) {
    message = document.createElement('p');
    message.id = 'storage-message';
    message.className = 'storage-message';
    message.setAttribute('role', 'status');
    document.querySelector('.library').prepend(message);
  }
  message.textContent = 'Browserul nu a putut salva prezentările. Deschide pagina în Chrome sau Edge și încearcă din nou.';
}

function formatSize(bytes) {
  if (!bytes) return 'Prezentare PowerPoint';
  return bytes > 1024 * 1024 ? `${(bytes / (1024 * 1024)).toFixed(1)} MB` : `${Math.max(1, Math.round(bytes / 1024))} KB`;
}

function render() {
  const query = search.value.trim().toLocaleLowerCase('ro');
  const filtered = projects.filter(project => project.name.toLocaleLowerCase('ro').includes(query));
  document.querySelector('#project-count').textContent = projects.length;
  empty.hidden = filtered.length > 0;
  grid.innerHTML = filtered.map((project, index) => `
    <article class="project-card" style="--delay:${index * 55}ms">
      <div class="slide-preview" aria-hidden="true"><div class="preview-sheet"><span class="preview-kicker">${project.kind.toUpperCase()}</span><span class="preview-heading"></span><span class="preview-subheading"></span><span class="preview-image"></span><span class="preview-foot"></span></div><span class="preview-number">${String(index + 1).padStart(2, '0')}</span><span class="preview-spark">✳</span></div>
      <div class="card-content"><div class="file-type">POWERPOINT <span>·</span> ${project.kind.toUpperCase()}</div><h3 title="${escapeHtml(project.name)}">${escapeHtml(project.name)}</h3><div class="card-bottom"><span class="file-size">${formatSize(project.size)}</span><button class="open-link" type="button" data-project="${escapeHtml(project.id || '')}" data-name="${escapeHtml(project.name)}" aria-label="Deschide ${escapeHtml(project.name)} în site">Deschide <span>↗</span></button></div></div>
    </article>`).join('');
}

function escapeHtml(value) {
  return value.replace(/[&<>"']/g, char => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' })[char]);
}

document.querySelector('#add-button').addEventListener('click', () => { pendingPreviewName = null; fileInput.click(); });
fileInput.addEventListener('change', async event => {
  let previewFile = null;
  for (const file of event.target.files) {
    const extension = file.name.split('.').pop().toLowerCase();
    if (!['ppt', 'pptx', 'pps', 'ppsx'].includes(extension)) continue;
    const name = file.name.replace(/\.(pptx?|ppsx?)$/i, '');
    if (pendingPreviewName === name) previewFile = file;
    const id = `${name.toLocaleLowerCase('ro')}|${file.size}|${file.lastModified}`;
    const project = { id, name, file: file.name, kind: extension, size: file.size, url: URL.createObjectURL(file) };
    const existing = projects.find(item => item.id === id || (!item.id && item.name === name));
    if (existing) Object.assign(existing, project);
    else projects.push(project);
    try {
      await saveProject(project, file);
    } catch {
      showStorageMessage();
    }
  }
  event.target.value = '';
  render();
  if (previewFile) openPresentation({ name: pendingPreviewName }, previewFile);
  pendingPreviewName = null;
});
grid.addEventListener('click', event => {
  const button = event.target.closest('[data-project]');
  if (!button) return;
  const project = projects.find(item => item.id === button.dataset.project && item.id) || projects.find(item => item.name === button.dataset.name);
  if (!project) return;
  if (project.url) openPresentation(project, project.url);
  else openPresentation(project, project.file);
});

async function openPresentation(project, source) {
  viewerDialog.showModal();
  document.querySelector('#viewer-title').textContent = project.name;
  document.querySelector('#viewer-message').textContent = 'Se pregătește prezentarea…';
  document.querySelector('#viewer-message').hidden = false;
  document.querySelector('#slide-viewer').replaceChildren();
  try {
    if (!window.PPTXjs?.PptxViewer) throw new Error('Viewer indisponibil');
    activeViewer = new PPTXjs.PptxViewer('#slide-viewer', { mode: 'slideshow', scale: 'contain', keyboard: true });
    activeViewer.on('load', ({ presentation }) => {
      document.querySelector('#viewer-message').hidden = true;
      document.querySelector('#slide-count').textContent = `${presentation.slides.length} diapozitive`;
    });
    activeViewer.on('error', () => { document.querySelector('#viewer-message').textContent = 'Nu am putut afișa acest fișier. Încearcă să-l adaugi din nou ca .pptx.'; });
    await activeViewer.load(source);
  } catch {
    document.querySelector('#viewer-message').textContent = 'Nu am putut deschide prezentarea. Verifică conexiunea la internet și încearcă din nou.';
  }
}

document.querySelector('#viewer-close').addEventListener('click', () => viewerDialog.close());
viewerDialog.addEventListener('click', event => { if (event.target === viewerDialog) viewerDialog.close(); });
document.querySelector('#previous-slide').addEventListener('click', () => activeViewer?.previous());
document.querySelector('#next-slide').addEventListener('click', () => activeViewer?.next());
search.addEventListener('input', render);
render();
loadSavedProjects();
