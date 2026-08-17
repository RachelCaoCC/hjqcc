const $ = (selector) => document.querySelector(selector);
const input = $('#messageInput');
const fileInput = $('#fileInput');
const fileChip = $('#fileChip');
const fileName = $('#fileName');
const conversation = $('#conversation');
const dropZone = $('#dropZone');
const dropHint = $('#dropHint');
let selectedFile = null;

function showToast(message) { const toast = $('#toast'); toast.textContent = message; toast.classList.add('show'); setTimeout(() => toast.classList.remove('show'), 2400); }
function setFile(file) {
  if (!file) { selectedFile = null; fileChip.hidden = true; fileInput.value = ''; return; }
  const allowed = /\.(xlsx|xls|csv)$/i.test(file.name);
  if (!allowed) return showToast('请上传 Excel 或 CSV 格式的文件');
  selectedFile = file; fileName.textContent = file.name; fileChip.hidden = false;
}
function appendMessage(text, type) { const item = document.createElement('div'); item.className = `message ${type}`; item.textContent = text; conversation.append(item); conversation.scrollTop = conversation.scrollHeight; }
function sendMessage() {
  const text = input.value.trim();
  if (!text && !selectedFile) return showToast('请输入问题或添加一个 Excel 文件');
  const display = [text, selectedFile ? `已附加文件：${selectedFile.name}` : ''].filter(Boolean).join('\n');
  appendMessage(display, 'user'); input.value = ''; input.style.height = ''; setFile(null);
  setTimeout(() => appendMessage('已收到您的请求。接入模型后，我将基于您提供的数据生成分析结果与排产建议。', 'assistant'), 420);
}
input.addEventListener('input', () => { input.style.height = 'auto'; input.style.height = `${Math.min(input.scrollHeight, 105)}px`; });
input.addEventListener('keydown', (event) => { if (event.key === 'Enter' && !event.shiftKey) { event.preventDefault(); sendMessage(); } });
$('#sendButton').addEventListener('click', sendMessage);
fileInput.addEventListener('change', (event) => setFile(event.target.files[0]));
$('#removeFile').addEventListener('click', () => setFile(null));
['dragenter','dragover'].forEach(name => dropZone.addEventListener(name, event => { event.preventDefault(); dropZone.classList.add('dragging'); dropHint.classList.add('visible'); }));
['dragleave','drop'].forEach(name => dropZone.addEventListener(name, event => { event.preventDefault(); dropZone.classList.remove('dragging'); dropHint.classList.remove('visible'); }));
dropZone.addEventListener('drop', event => setFile(event.dataTransfer.files[0]));

const modal = $('#settingsModal');
function openModal() { modal.hidden = false; $('#apiToken').focus(); }
function closeModal() { modal.hidden = true; }
$('#settingsButton').addEventListener('click', openModal); $('#closeSettings').addEventListener('click', closeModal); $('#cancelSettings').addEventListener('click', closeModal);
modal.addEventListener('click', event => { if (event.target === modal) closeModal(); });
$('#settingsForm').addEventListener('submit', event => { event.preventDefault(); const config = { provider: $('#provider').value, model: $('#modelName').value.trim(), baseUrl: $('#baseUrl').value.trim() }; localStorage.setItem('aiAnalystConfig', JSON.stringify(config)); closeModal(); showToast('模型配置已保存'); });
const saved = JSON.parse(localStorage.getItem('aiAnalystConfig') || 'null');
if (saved) { $('#provider').value = saved.provider || 'openai'; $('#modelName').value = saved.model || ''; $('#baseUrl').value = saved.baseUrl || ''; }
