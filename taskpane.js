// ============================================================
// MUSST Outlook Add-in — Task Pane Logic
// ============================================================
// What this file does:
// 1. Reads the email currently open in Outlook (sender, subject, body)
// 2. Auto-fills the form with sender info
// 3. Authenticates with Microsoft Graph via SSO (no popup login)
// 4. On Save: writes to MUSST Contacts (SharePoint), Outlook Contacts,
//    and optionally MUSST Intelligence
// ============================================================

// ---------- CONFIG ----------
// IDs from the Entra app registration (Stage 1 of build)
const CLIENT_ID = "962d4f1a-231d-44e7-bee1-afc51e9872e7";
const TENANT_ID = "ffe943f3-0798-40cb-bdd4-81b59dd01631";

// SharePoint site that hosts the MUSST lists
const SHAREPOINT_HOSTNAME = "musst.sharepoint.com";
const SHAREPOINT_SITE_PATH = "/sites/RADAR";

// List display names (we look up internal names at runtime)
const CONTACTS_LIST_NAME = "MUSST Contacts";
const INTELLIGENCE_LIST_NAME = "MUSST Intelligence";

// Graph API scopes we need
const GRAPH_SCOPES = [
    "User.Read",
    "Mail.Read",
    "Contacts.ReadWrite",
    "Sites.ReadWrite.All"
];

// ---------- STATE ----------
const state = {
    accessToken: null,
    siteId: null,
    contactsListId: null,
    contactsFieldMap: {},
    intelligenceListId: null,
    intelligenceFieldMap: {},
    emailContext: null
};

// ---------- OFFICE.JS INITIALIZATION ----------
Office.onReady((info) => {
    if (info.host === Office.HostType.Outlook) {
        initialize().catch(err => {
            console.error("Initialisation failed:", err);
            showStatus(`Failed to initialise: ${err.message}`, "error");
            document.getElementById("loading").classList.remove("visible");
            document.getElementById("main-form").style.display = "block";
        });
    }
});

async function initialize() {
    document.getElementById("loading").classList.add("visible");

    // Read the current email
    state.emailContext = await readCurrentEmail();

    // Get an access token for Microsoft Graph
    state.accessToken = await getGraphAccessToken();

    // Look up the SharePoint site and list metadata
    await loadSharePointMetadata();

    // Pre-fill the form with email sender info
    prefillForm(state.emailContext);

    // Wire up event handlers
    wireUpHandlers();

    // Show the form
    document.getElementById("loading").classList.remove("visible");
    document.getElementById("main-form").style.display = "block";
}

// ---------- READ THE CURRENT EMAIL ----------
function readCurrentEmail() {
    return new Promise((resolve, reject) => {
        const item = Office.context.mailbox.item;
        if (!item) {
            reject(new Error("No email is currently open."));
            return;
        }

        const sender = item.from || item.sender || {};
        const senderEmail = sender.emailAddress || "";
        const senderName = sender.displayName || "";

        // Get the email body asynchronously
        item.body.getAsync(Office.CoercionType.Text, (result) => {
            if (result.status !== Office.AsyncResultStatus.Succeeded) {
                // Don't fail the whole flow if body can't be read — continue without it
                console.warn("Body read failed:", result.error);
                resolve({
                    senderName,
                    senderEmail,
                    subject: item.subject || "",
                    body: "",
                    receivedDate: item.dateTimeCreated || new Date(),
                    itemId: item.itemId
                });
                return;
            }
            resolve({
                senderName,
                senderEmail,
                subject: item.subject || "",
                body: result.value || "",
                receivedDate: item.dateTimeCreated || new Date(),
                itemId: item.itemId
            });
        });
    });
}

// ---------- AUTHENTICATION ----------
async function getGraphAccessToken() {
    // Try Office SSO first (silent — no popup)
    try {
        const ssoToken = await Office.auth.getAccessToken({
            allowSignInPrompt: true,
            allowConsentPrompt: true,
            forMSGraphAccess: true
        });
        return ssoToken;
    } catch (ssoError) {
        console.warn("SSO failed, falling back to MSAL popup:", ssoError);
        return await getTokenViaMsal();
    }
}

async function getTokenViaMsal() {
    const msalConfig = {
        auth: {
            clientId: CLIENT_ID,
            authority: `https://login.microsoftonline.com/${TENANT_ID}`,
            redirectUri: window.location.origin + window.location.pathname
        },
        cache: {
            cacheLocation: "sessionStorage"
        }
    };

    const msalInstance = new msal.PublicClientApplication(msalConfig);
    await msalInstance.initialize();

    const request = { scopes: GRAPH_SCOPES };
    let account = msalInstance.getActiveAccount();
    if (!account) {
        const accounts = msalInstance.getAllAccounts();
        if (accounts.length > 0) {
            account = accounts[0];
            msalInstance.setActiveAccount(account);
        }
    }

    if (account) {
        try {
            const result = await msalInstance.acquireTokenSilent({ ...request, account });
            return result.accessToken;
        } catch (e) {
            console.warn("Silent token failed, trying popup:", e);
        }
    }

    const result = await msalInstance.loginPopup(request);
    msalInstance.setActiveAccount(result.account);
    return result.accessToken;
}

// ---------- GRAPH API HELPER ----------
async function graphRequest(path, options = {}) {
    const url = path.startsWith("http") ? path : `https://graph.microsoft.com/v1.0${path}`;
    const response = await fetch(url, {
        ...options,
        headers: {
            "Authorization": `Bearer ${state.accessToken}`,
            "Content-Type": "application/json",
            ...(options.headers || {})
        }
    });

    if (!response.ok) {
        let errBody;
        try { errBody = await response.json(); } catch { errBody = { error: { message: response.statusText } }; }
        const msg = errBody.error?.message || response.statusText;
        throw new Error(`Graph API ${response.status}: ${msg}`);
    }

    if (response.status === 204) return null;
    return await response.json();
}

// ---------- SHAREPOINT METADATA ----------
async function loadSharePointMetadata() {
    // 1. Get the site ID
    const site = await graphRequest(`/sites/${SHAREPOINT_HOSTNAME}:${SHAREPOINT_SITE_PATH}`);
    state.siteId = site.id;

    // 2. Get all lists on the site
    const listsResponse = await graphRequest(`/sites/${state.siteId}/lists?$select=id,displayName`);
    const lists = listsResponse.value;

    const contactsList = lists.find(l => l.displayName === CONTACTS_LIST_NAME);
    if (!contactsList) {
        throw new Error(`List "${CONTACTS_LIST_NAME}" not found on site.`);
    }
    state.contactsListId = contactsList.id;

    const intelList = lists.find(l => l.displayName === INTELLIGENCE_LIST_NAME);
    if (!intelList) {
        console.warn(`List "${INTELLIGENCE_LIST_NAME}" not found — intelligence saving will be disabled.`);
    } else {
        state.intelligenceListId = intelList.id;
    }

    // 3. Get column metadata for both lists (so we know internal field names)
    state.contactsFieldMap = await loadFieldMap(state.contactsListId);
    if (state.intelligenceListId) {
        state.intelligenceFieldMap = await loadFieldMap(state.intelligenceListId);
    }
}

async function loadFieldMap(listId) {
    const response = await graphRequest(
        `/sites/${state.siteId}/lists/${listId}/columns?$select=name,displayName`
    );
    const map = {};
    for (const col of response.value) {
        // Map by both display name and internal name for flexibility
        map[col.displayName] = col.name;
        map[col.name] = col.name;
    }
    return map;
}

// Get the internal field name from a display name, with fallback
function fieldName(map, displayName, fallback) {
    return map[displayName] || fallback || displayName;
}

// ---------- FORM HANDLING ----------
function prefillForm(email) {
    document.getElementById("name").value = email.senderName || "";
    document.getElementById("email").value = email.senderEmail || "";

    // Try to extract firm from email domain (e.g. "j.smith@apollo.com" → "Apollo")
    if (email.senderEmail) {
        const domain = email.senderEmail.split("@")[1] || "";
        const firmGuess = domain.split(".")[0];
        if (firmGuess && !["gmail", "yahoo", "outlook", "hotmail", "icloud"].includes(firmGuess.toLowerCase())) {
            document.getElementById("firm").value = capitalise(firmGuess);
        }
    }
}

function capitalise(str) {
    if (!str) return "";
    return str.charAt(0).toUpperCase() + str.slice(1);
}

function wireUpHandlers() {
    // Investor toggle reveals/hides investor fields
    document.getElementById("is-investor").addEventListener("change", (e) => {
        const section = document.getElementById("investor-section");
        if (e.target.checked) {
            section.classList.add("visible");
        } else {
            section.classList.remove("visible");
        }
    });

    // Intelligence toggle
    document.getElementById("save-intelligence").addEventListener("change", (e) => {
        const section = document.getElementById("intelligence-section");
        if (e.target.checked) {
            section.classList.add("visible");
        } else {
            section.classList.remove("visible");
        }
    });

    // Save button
    document.getElementById("save-btn").addEventListener("click", handleSave);

    // Cancel button
    document.getElementById("cancel-btn").addEventListener("click", () => {
        // Just clear status; closing the pane is up to the user via the X button
        showStatus("Cancelled. Make changes and click Save again, or close this panel.", "info");
    });
}

// ---------- SAVE ----------
async function handleSave() {
    const saveBtn = document.getElementById("save-btn");
    const cancelBtn = document.getElementById("cancel-btn");
    saveBtn.disabled = true;
    cancelBtn.disabled = true;

    try {
        // Gather form data
        const formData = {
            name: document.getElementById("name").value.trim(),
            email: document.getElementById("email").value.trim(),
            firm: document.getElementById("firm").value.trim(),
            role: document.getElementById("role").value.trim(),
            linkedin: document.getElementById("linkedin").value.trim(),
            isInvestor: document.getElementById("is-investor").checked,
            capitalProfile: document.getElementById("capital-profile").value.trim(),
            investmentFocus: document.getElementById("investment-focus").value.trim(),
            sectorSpecialism: document.getElementById("sector-specialism").value.trim(),
            saveIntelligence: document.getElementById("save-intelligence").checked,
            intelligenceNotes: document.getElementById("intelligence-notes").value.trim()
        };

        // Basic validation
        if (!formData.name) throw new Error("Name is required.");
        if (!formData.email) throw new Error("Email is required.");

        showStatus("Checking for duplicates…", "info");

        // 1. Check for duplicate in MUSST Contacts (by email)
        const existing = await findContactByEmail(formData.email);
        if (existing) {
            showStatus(
                `A contact with email ${formData.email} already exists in MUSST Contacts. Open MUSST Contacts to update.`,
                "warning"
            );
            saveBtn.disabled = false;
            cancelBtn.disabled = false;
            return;
        }

        // 2. Create MUSST Contacts row
        showStatus("Adding to MUSST Contacts…", "info");
        const newContact = await createContactRow(formData);

        // 3. Create Outlook Contact (warn-and-skip if duplicate)
        showStatus("Adding to Outlook Contacts…", "info");
        try {
            await createOutlookContact(formData);
        } catch (oe) {
            console.warn("Outlook contact creation failed (continuing):", oe);
        }

        // 4. Create Intelligence entry if requested
        if (formData.saveIntelligence && state.intelligenceListId) {
            showStatus("Saving as Intelligence…", "info");
            await createIntelligenceRow(formData, newContact.id);
        }

        showStatus(
            `✓ Saved. ${formData.name} added to MUSST Contacts${formData.saveIntelligence && state.intelligenceListId ? " and Intelligence" : ""}.`,
            "success"
        );

        // Disable save to avoid double-submit; user can close pane
        saveBtn.textContent = "Saved ✓";
    } catch (err) {
        console.error("Save failed:", err);
        showStatus(`Error: ${err.message}`, "error");
        saveBtn.disabled = false;
        cancelBtn.disabled = false;
    }
}

// ---------- DUPLICATE CHECK ----------
async function findContactByEmail(email) {
    // Use the Email field — falls back to filtering all rows if the field name isn't found
    const emailField = fieldName(state.contactsFieldMap, "Email", "Email");
    try {
        const escaped = email.replace(/'/g, "''");
        const response = await graphRequest(
            `/sites/${state.siteId}/lists/${state.contactsListId}/items?$expand=fields($select=${emailField})&$filter=fields/${emailField} eq '${escaped}'`,
            {
                headers: { "Prefer": "HonorNonIndexedQueriesWarningMayFailRandomly" }
            }
        );
        return (response.value && response.value.length > 0) ? response.value[0] : null;
    } catch (e) {
        // If filtering fails (e.g. column not indexed), don't block save — let it through
        console.warn("Duplicate check failed (continuing without check):", e);
        return null;
    }
}

// ---------- CREATE CONTACT ROW ----------
async function createContactRow(formData) {
    const fm = state.contactsFieldMap;
    const fields = {
        // The "Title" field is the main name display field on most lists.
        // On MUSST Contacts, Title was repurposed as Firm — we keep that.
        Title: formData.firm || "(Firm unknown)",
    };

    // Map form fields to SharePoint field names using the runtime-discovered map
    setIfExists(fields, fm, "Contact", formData.name);
    setIfExists(fields, fm, "Email", formData.email);
    setIfExists(fields, fm, "Firm", formData.firm);
    setIfExists(fields, fm, "Role", formData.role);
    setIfExists(fields, fm, "LinkedIn", formData.linkedin);
    setIfExists(fields, fm, "LinkedIn URL", formData.linkedin);
    setIfExists(fields, fm, "Last Contacted", new Date().toISOString());

    if (formData.isInvestor) {
        setIfExists(fields, fm, "Capital Profile", formData.capitalProfile);
        setIfExists(fields, fm, "Current Investment Focus", formData.investmentFocus);
        setIfExists(fields, fm, "Sector Specialism", formData.sectorSpecialism);
    }

    const result = await graphRequest(
        `/sites/${state.siteId}/lists/${state.contactsListId}/items`,
        {
            method: "POST",
            body: JSON.stringify({ fields })
        }
    );
    return result;
}

function setIfExists(fields, fieldMap, displayName, value) {
    if (!value) return;
    const internalName = fieldMap[displayName];
    if (internalName) {
        fields[internalName] = value;
    }
}

// ---------- CREATE OUTLOOK CONTACT ----------
async function createOutlookContact(formData) {
    const [givenName, ...rest] = formData.name.split(" ");
    const surname = rest.join(" ");

    const body = {
        givenName: givenName || formData.name,
        surname: surname || "",
        emailAddresses: [
            { address: formData.email, name: formData.name }
        ],
        companyName: formData.firm || undefined,
        jobTitle: formData.role || undefined
    };

    return await graphRequest("/me/contacts", {
        method: "POST",
        body: JSON.stringify(body)
    });
}

// ---------- CREATE INTELLIGENCE ROW ----------
async function createIntelligenceRow(formData, contactItemId) {
    const fm = state.intelligenceFieldMap;
    const email = state.emailContext;

    // Build a clean body — strip excessive whitespace, truncate
    let body = (email.body || "").replace(/\s+\n/g, "\n").trim();
    if (body.length > 5000) {
        body = body.substring(0, 5000) + "\n\n…[truncated]";
    }

    const fields = {
        Title: email.subject || `Email from ${formData.name}`
    };

    setIfExists(fields, fm, "Intelligence Type", "Email forward");
    setIfExists(fields, fm, "Type", "Email forward"); // fallback if not renamed
    setIfExists(fields, fm, "Date", new Date(email.receivedDate).toISOString());
    setIfExists(fields, fm, "Capture Date", new Date(email.receivedDate).toISOString());
    setIfExists(fields, fm, "Source", `Email from ${formData.email}`);
    setIfExists(fields, fm, "Body", body);

    // Notes (editorial overlay) — append to body if a Notes field doesn't exist separately
    if (formData.intelligenceNotes) {
        const notesFieldName = fm["Notes"] || fm["Editorial Notes"];
        if (notesFieldName) {
            fields[notesFieldName] = formData.intelligenceNotes;
        } else {
            // Prepend the notes to the body so they aren't lost
            const existingBody = fields[fm["Body"]] || "";
            fields[fm["Body"] || "Body"] = `[Notes: ${formData.intelligenceNotes}]\n\n${existingBody}`;
        }
    }

    // Linked Contacts is a lookup field — try to set it, but don't fail the whole save if it doesn't work
    const linkedContactsField = fm["Linked Contacts"];
    if (linkedContactsField && contactItemId) {
        // SharePoint multi-lookup format
        fields[`${linkedContactsField}LookupId`] = [parseInt(contactItemId)];
    }

    try {
        return await graphRequest(
            `/sites/${state.siteId}/lists/${state.intelligenceListId}/items`,
            {
                method: "POST",
                body: JSON.stringify({ fields })
            }
        );
    } catch (e) {
        // If the linked-contact lookup format fails, retry without it
        if (linkedContactsField) {
            console.warn("Intelligence save failed with linked contact, retrying without:", e);
            delete fields[`${linkedContactsField}LookupId`];
            return await graphRequest(
                `/sites/${state.siteId}/lists/${state.intelligenceListId}/items`,
                {
                    method: "POST",
                    body: JSON.stringify({ fields })
                }
            );
        }
        throw e;
    }
}

// ---------- STATUS DISPLAY ----------
function showStatus(message, type) {
    const el = document.getElementById("status-message");
    el.textContent = message;
    el.className = type;
}
