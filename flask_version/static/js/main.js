for (const [inputId, labelSelector] of [['file', '.file-name'], ['filejs', '.file-name-j']]) {
  const input = document.getElementById(inputId);
  const label = document.querySelector(labelSelector);
  input?.addEventListener('change', () => {
    const [file] = input.files;
    label.textContent = file ? `${file.name} - ${(file.size / 1000).toFixed(2)} KB` : '';
  });
}
