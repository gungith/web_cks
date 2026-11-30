(function () {
  const apiBase = "https://script.google.com/macros/s/AKfycbxUyxZ1wMOqrZL84yNoA-4w2ynCJpKUniYlb2ijW76eAZj3sUTVzxsUF9tyfe_KuyLwsw/exec";
  const dbName = "TemplateStorageKhoiPhuc";
  const storeName = "files";
  const templateKey = "mau_khoi_phuc";
  let databasePromise;

  async function getJson(url) {
    const response = await fetch(url, { cache: "no-store" });
    if (!response.ok) throw new Error(`Request failed: ${response.status}`);
    return response.json();
  }

  function send(payload) {
    return fetch(`${apiBase}?sheet=KHOIPHUC`, {
      method: "POST",
      mode: "no-cors",
      headers: { "Content-Type": "text/plain" },
      body: JSON.stringify(payload)
    });
  }

  function openTemplateDatabase() {
    if (!databasePromise) {
      databasePromise = new Promise((resolve, reject) => {
        const request = indexedDB.open(dbName, 1);
        request.onupgradeneeded = event => {
          const database = event.target.result;
          if (!database.objectStoreNames.contains(storeName)) {
            database.createObjectStore(storeName);
          }
        };
        request.onsuccess = event => resolve(event.target.result);
        request.onerror = event => reject(event.target.error);
      });
    }
    return databasePromise;
  }

  async function getTemplate() {
    const database = await openTemplateDatabase();
    return new Promise((resolve, reject) => {
      const request = database.transaction([storeName], "readonly")
        .objectStore(storeName)
        .get(templateKey);
      request.onsuccess = () => resolve(request.result || null);
      request.onerror = event => reject(event.target.error);
    });
  }

  async function saveTemplate(name, data) {
    const database = await openTemplateDatabase();
    return new Promise((resolve, reject) => {
      const transaction = database.transaction([storeName], "readwrite");
      transaction.objectStore(storeName).put({ name, data }, templateKey);
      transaction.oncomplete = () => resolve();
      transaction.onerror = event => reject(event.target.error);
      transaction.onabort = event => reject(event.target.error || new Error("Template save was aborted."));
    });
  }

  async function deleteTemplate() {
    const database = await openTemplateDatabase();
    return new Promise((resolve, reject) => {
      const transaction = database.transaction([storeName], "readwrite");
      transaction.objectStore(storeName).delete(templateKey);
      transaction.oncomplete = () => resolve();
      transaction.onerror = event => reject(event.target.error);
      transaction.onabort = event => reject(event.target.error || new Error("Template deletion was aborted."));
    });
  }

  window.KhoiPhucData = {
    getRecords: (fresh = false) => getJson(
      `${apiBase}?sheet=KHOIPHUC${fresh ? `&cacheBust=${Date.now()}` : ""}`
    ),
    getRecordActionCapabilities: () => getJson(`${apiBase}?capabilities=records&_=${Date.now()}`),
    getOrganizations: () => getJson(`${apiBase}?sheet=DANHSACHCOQUAN`),
    createRecord: send,
    updateRecord: send,
    getTemplate,
    saveTemplate,
    deleteTemplate
  };
})();
