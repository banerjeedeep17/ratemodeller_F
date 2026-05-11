function initSettings() {
  var apiKeyEl   = document.getElementById('apiKey');
  var toggleKey  = document.getElementById('toggleKey');
  var modelEl    = document.getElementById('modelSelect');
  var tokensEl   = document.getElementById('maxTokens');
  var promptEl   = document.getElementById('systemPrompt');
  var saveBtn    = document.getElementById('saveSettings');
  var clearBtn   = document.getElementById('clearSettings');
  var saveStatus = document.getElementById('saveStatus');

  apiKeyEl.value = localStorage.getItem('rm_api_key') || '';
  modelEl.value  = localStorage.getItem('rm_model') || 'claude-sonnet-4-20250514';
  tokensEl.value = localStorage.getItem('rm_max_tokens') || '4096';
  promptEl.value = localStorage.getItem('rm_system_prompt') || '';

  toggleKey.addEventListener('click', function() {
    var show = apiKeyEl.type === 'password';
    apiKeyEl.type = show ? 'text' : 'password';
    toggleKey.textContent = show ? 'Hide' : 'Show';
  });

  saveBtn.addEventListener('click', function() {
    var k = apiKeyEl.value.trim();
    if (k && !k.startsWith('sk-ant-')) {
      showStatus('API key should start with sk-ant-', 'error'); return;
    }
    localStorage.setItem('rm_api_key', k);
    localStorage.setItem('rm_model', modelEl.value);
    localStorage.setItem('rm_max_tokens', tokensEl.value);
    localStorage.setItem('rm_system_prompt', promptEl.value.trim());
    showStatus('Settings saved successfully!', 'success');
  });

  clearBtn.addEventListener('click', function() {
    if (!confirm('Clear all saved settings?')) return;
    ['rm_api_key','rm_model','rm_max_tokens','rm_system_prompt'].forEach(function(k) {
      localStorage.removeItem(k);
    });
    apiKeyEl.value = ''; modelEl.value = 'claude-sonnet-4-20250514';
    tokensEl.value = '4096'; promptEl.value = '';
    showStatus('All settings cleared.', 'success');
  });

  function showStatus(msg, type) {
    saveStatus.textContent = msg;
    saveStatus.className = 'save-status ' + type;
    saveStatus.classList.remove('hidden');
    setTimeout(function() { saveStatus.classList.add('hidden'); }, 3000);
  }
}
document.addEventListener('DOMContentLoaded', initSettings);