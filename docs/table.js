function labelDataTable(table) {
  const headers = [...table.querySelectorAll('thead th')].map(cell => cell.textContent.trim());
  table.querySelectorAll('tbody tr').forEach(row => {
    [...row.cells].forEach((cell, index) => {
      if (!cell.hasAttribute('data-label') && headers[index]) cell.dataset.label = headers[index];
    });
  });
}

document.querySelectorAll('table.data-table').forEach(table => {
  labelDataTable(table);
  const body = table.tBodies[0];
  if (body) new MutationObserver(() => labelDataTable(table)).observe(body, { childList: true, subtree: true });
});
