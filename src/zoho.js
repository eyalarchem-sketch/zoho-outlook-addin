// Zoho CRM API wrapper

const Zoho = (() => {
  async function apiFetch(path, options = {}) {
    const token = await Auth.ensureToken();
    const url = `${CONFIG.zohoBaseUrl}/crm/v6/${path}`;

    const res = await fetch(url, {
      ...options,
      headers: {
        Authorization: `Zoho-oauthtoken ${token}`,
        "Content-Type": "application/json",
        ...(options.headers || {}),
      },
    });

    if (!res.ok) {
      const text = await res.text();
      throw new Error(`Zoho API ${res.status}: ${text}`);
    }

    if (res.status === 204) return null;
    return res.json();
  }

  async function getOrgId() {
    const cached = localStorage.getItem("zoho_org_id");
    if (cached) return cached;
    try {
      const data = await apiFetch("org");
      const id = String(data?.org?.[0]?.zgid || "");
      if (id) localStorage.setItem("zoho_org_id", id);
      return id;
    } catch {
      return "";
    }
  }

  function caseUrl(caseId, orgId) {
    return orgId
      ? `https://crm.zoho.com/crm/org${orgId}/tab/Cases/${caseId}`
      : `https://crm.zoho.com/crm/tab/Cases/${caseId}`;
  }

  async function findContactByEmail(email) {
    if (!email) return null;
    const criteria = `((Email:equals:${email}))`;
    const data = await apiFetch(
      `Contacts/search?criteria=${encodeURIComponent(criteria)}&fields=id,Full_Name,Email,Account_Name`
    );
    return data?.data?.[0] ?? null;
  }

  async function searchContacts(query) {
    if (!query || query.length < 2) return [];
    try {
      const isEmail = query.includes("@");
      const criteria = isEmail
        ? `((Email:equals:${query}))`
        : `((Full_Name:starts_with:${query}))`;
      const data = await apiFetch(
        `Contacts/search?criteria=${encodeURIComponent(criteria)}&fields=id,Full_Name,Email,Account_Name&per_page=5`
      );
      return data?.data ?? [];
    } catch {
      return [];
    }
  }

  async function searchDeals(query) {
    if (!query || query.length < 2) return [];
    const data = await apiFetch(
      `Deals/search?word=${encodeURIComponent(query)}&fields=id,Deal_Name,Account_Name&per_page=5`
    );
    return data?.data ?? [];
  }

  async function attachFileToDealRaw(dealId, fileName, blob) {
    const token = await Auth.ensureToken();
    const url = `${CONFIG.zohoBaseUrl}/crm/v6/Deals/${dealId}/Attachments`;
    const form = new FormData();
    form.append("file", blob, fileName);
    const res = await fetch(url, {
      method: "POST",
      headers: { Authorization: `Zoho-oauthtoken ${token}` },
      body: form,
    });
    if (!res.ok) {
      const text = await res.text();
      throw new Error(`Deal attachment upload failed (${res.status}): ${text}`);
    }
  }

  async function addDealAssociationNote(dealId, messageId) {
    const body = {
      data: [{ Note_Title: "_outlook_assoc_", Note_Content: messageId }],
    };
    await apiFetch(`Deals/${dealId}/Notes`, { method: "POST", body: JSON.stringify(body) });
  }

  async function searchCases(query) {
    if (!query || query.length < 2) return [];
    const data = await apiFetch(
      `Cases/search?word=${encodeURIComponent(query)}&fields=id,Subject,Case_Number&per_page=5`
    );
    return data?.data ?? [];
  }

  async function addNoteToCase(caseId, noteTitle, noteContent) {
    const body = { data: [{ Note_Title: noteTitle, Note_Content: noteContent }] };
    const result = await apiFetch(`Cases/${caseId}/Notes`, {
      method: "POST",
      body: JSON.stringify(body),
    });
    const item = result?.data?.[0];
    if (item?.status !== "success") {
      throw new Error(item?.message || "Failed to add note");
    }
    return item.details.id;
  }

  async function searchAccounts(query) {
    if (!query || query.length < 2) return [];
    const data = await apiFetch(
      `Accounts/search?word=${encodeURIComponent(query)}&fields=id,Account_Name&per_page=5`
    );
    return data?.data ?? [];
  }

  async function getContactsByAccount(accountId) {
    if (!accountId) return [];
    try {
      const data = await apiFetch(
        `Accounts/${accountId}/Contacts?fields=id,Full_Name,Title,Email&per_page=50`
      );
      return data?.data ?? [];
    } catch {
      return [];
    }
  }

  async function createCase({ subject, description, contactId, accountId, supplierId, supplierContactId, type, status, priority }) {
    const record = {
      Subject: subject,
      Description: description,
      Status: status || "New",
      Priority: priority || "Normal",
      Case_Origin: "Email",
    };

    if (contactId)         record.Related_To        = { id: contactId };
    if (accountId)         record.Account_Name       = { id: accountId };
    if (supplierId)        record.Supplier           = { id: supplierId };
    if (supplierContactId) record.Supplier_Contact   = { id: supplierContactId };
    if (type && type !== "-None-") record.Type       = type;

    const body = { data: [record] };
    const result = await apiFetch("Cases", {
      method: "POST",
      body: JSON.stringify(body),
    });

    const item = result?.data?.[0];
    if (item?.status !== "success") {
      throw new Error(item?.message || "Failed to create case");
    }

    const caseId = item.details.id;
    const orgId  = await getOrgId();
    return { id: caseId, url: caseUrl(caseId, orgId) };
  }

  async function attachFileToCaseRaw(caseId, fileName, blob) {
    const token = await Auth.ensureToken();
    const url = `${CONFIG.zohoBaseUrl}/crm/v6/Cases/${caseId}/Attachments`;

    const form = new FormData();
    form.append("file", blob, fileName);

    const res = await fetch(url, {
      method: "POST",
      headers: { Authorization: `Zoho-oauthtoken ${token}` },
      body: form,
    });

    if (!res.ok) {
      const text = await res.text();
      throw new Error(`Attachment upload failed (${res.status}): ${text}`);
    }
  }

  async function createTaskForCase(caseId, subject, dueDateStr) {
    const body = {
      data: [{
        Subject: subject,
        Due_Date: dueDateStr,
        Status: "Not Started",
        What_Id: { id: caseId },
        $se_module: "Cases",
      }],
    };
    const result = await apiFetch("Tasks", { method: "POST", body: JSON.stringify(body) });
    const item = result?.data?.[0];
    if (item?.status !== "success") {
      throw new Error(item?.message || "Failed to create task");
    }
    return item.details.id;
  }

  async function addNoteToDeal(dealId, noteTitle, noteContent) {
    const body = { data: [{ Note_Title: noteTitle, Note_Content: noteContent }] };
    const result = await apiFetch(`Deals/${dealId}/Notes`, {
      method: "POST",
      body: JSON.stringify(body),
    });
    const item = result?.data?.[0];
    if (item?.status !== "success") {
      throw new Error(item?.message || "Failed to add note");
    }
    return item.details.id;
  }

  async function createTaskForDeal(dealId, subject, dueDateStr) {
    const body = {
      data: [{
        Subject: subject,
        Due_Date: dueDateStr,
        Status: "Not Started",
        What_Id: { id: dealId },
        $se_module: "Deals",
      }],
    };
    const result = await apiFetch("Tasks", { method: "POST", body: JSON.stringify(body) });
    const item = result?.data?.[0];
    if (item?.status !== "success") {
      throw new Error(item?.message || "Failed to create task");
    }
    return item.details.id;
  }

  async function getDealUrl(dealId) {
    const orgId = await getOrgId();
    return orgId
      ? `https://crm.zoho.com/crm/org${orgId}/tab/Potentials/${dealId}`
      : `https://crm.zoho.com/crm/tab/Potentials/${dealId}`;
  }

  async function addAssociationNote(caseId, messageId) {
    const body = {
      data: [{ Note_Title: "_outlook_assoc_", Note_Content: messageId }],
    };
    await apiFetch(`Cases/${caseId}/Notes`, { method: "POST", body: JSON.stringify(body) });
  }

  async function findCaseByMessageId(messageId) {
    if (!messageId) return null;
    try {
      const escaped = messageId.replace(/\\/g, "\\\\").replace(/'/g, "\\'");
      const query = `SELECT id, Parent_Id FROM Notes WHERE Note_Title = '_outlook_assoc_' and Note_Content like '%${escaped}%' LIMIT 1`;
      const data = await apiFetch("coql", {
        method: "POST",
        body: JSON.stringify({ select_query: query }),
      });
      const note = data?.data?.[0];
      if (!note) return null;
      const caseId = note.Parent_Id?.id || note.Parent_Id;
      if (!caseId) return null;
      const caseData = await apiFetch(`Cases/${caseId}?fields=id,Subject,Case_Number`);
      const c = caseData?.data?.[0];
      if (!c) return null;
      const orgId = await getOrgId();
      return { caseId: c.id, caseNumber: c.Case_Number, subject: c.Subject, url: caseUrl(c.id, orgId) };
    } catch {
      return null;
    }
  }

  async function getCaseUrl(caseId) {
    const orgId = await getOrgId();
    return caseUrl(caseId, orgId);
  }

  return { findContactByEmail, searchContacts, searchAccounts, getContactsByAccount, searchCases, addNoteToCase, createTaskForCase, createCase, attachFileToCaseRaw, getCaseUrl, addAssociationNote, findCaseByMessageId, searchDeals, attachFileToDealRaw, addDealAssociationNote, addNoteToDeal, createTaskForDeal, getDealUrl };
})();