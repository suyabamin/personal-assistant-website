import { 
    initGoogleApi, 
    handleAuthClick, 
    handleSignoutClick, 
    setApiConfig,
    getOrCreateSpreadsheet,
    appendToSheet,
    getSheetValues,
    updateSheetRow,
    clearSheetRow,
    uploadFileToDrive,
    listFilesFromDrive,
    deleteFileFromDrive
} from './googleApi.js';

/**
 * Main Application Logic
 */
class App {
    constructor() {
        this.state = {
            isAuthenticated: false,
            currentSection: 'dashboard',
            user: null,
            notes: [],
            urls: [],
            files: [],
            spreadsheetId: null,
            config: {
                clientId: localStorage.getItem('spa_client_id') || '',
                apiKey: localStorage.getItem('spa_api_key') || ''
            }
        };

        this.init();
    }

    async init() {
        this.bindEvents();
        this.render();

        if (this.state.config.clientId && this.state.config.apiKey) {
            setApiConfig(this.state.config.clientId, this.state.config.apiKey);
            try {
                await initGoogleApi(this.onAuthChange.bind(this));
            } catch (e) {
                console.error("API Init failed", e);
                this.showToast("Failed to initialize Google API. Check your credentials.", "error");
            }
        } else {
            this.showSetupModal();
        }
    }

    onAuthChange(isSignedIn) {
        this.state.isAuthenticated = isSignedIn;
        if (isSignedIn) {
            const user = gapi.client.getToken();
            // In a real app, we'd fetch user profile. For now, we'll just show signed in state.
            document.getElementById('btn-login').classList.add('hidden');
            document.getElementById('user-info').classList.remove('hidden');
            this.loadInitialData();
        } else {
            document.getElementById('btn-login').classList.remove('hidden');
            document.getElementById('user-info').classList.add('hidden');
        }
        this.render();
    }

    async loadInitialData() {
        this.showLoader(true);
        try {
            this.state.spreadsheetId = await getOrCreateSpreadsheet('Smart Assistant Data');
            await this.refreshAllData();
        } catch (e) {
            console.error("Data load failed", e);
            this.showToast("Failed to load data from Google.", "error");
        } finally {
            this.showLoader(false);
        }
    }

    async refreshAllData() {
        const [notes, urls] = await Promise.all([
            getSheetValues(this.state.spreadsheetId, 'Notes!A2:E'),
            getSheetValues(this.state.spreadsheetId, 'URLs!A2:D')
        ]);

        this.state.notes = notes.map(row => ({
            id: row[0],
            title: row[1],
            content: row[2],
            timestamp: row[3],
            category: row[4]
        })).filter(n => n.id);

        this.state.urls = urls.map(row => ({
            id: row[0],
            name: row[1],
            url: row[2],
            category: row[3]
        })).filter(u => u.id);
    }

    bindEvents() {
        // Navigation
        document.querySelectorAll('.feature-card').forEach(card => {
            card.addEventListener('click', () => {
                const section = card.dataset.section;
                this.navigateTo(section);
            });
        });

        document.getElementById('logo-home').addEventListener('click', () => this.navigateTo('dashboard'));
        document.getElementById('btn-back').addEventListener('click', () => this.navigateTo('dashboard'));

        // Auth
        document.getElementById('btn-login').addEventListener('click', handleAuthClick);
        document.getElementById('btn-logout').addEventListener('click', () => {
            handleSignoutClick();
            window.location.reload();
        });

        // Chat
        document.getElementById('btn-toggle-chat').addEventListener('click', () => {
            document.getElementById('chat-window').classList.toggle('hidden');
        });
        document.getElementById('btn-close-chat').addEventListener('click', () => {
            document.getElementById('chat-window').classList.add('hidden');
        });
        document.getElementById('chat-form').addEventListener('submit', (e) => {
            e.preventDefault();
            this.handleChatSubmit();
        });

        // Modal close
        document.getElementById('modal-overlay').addEventListener('click', (e) => {
            if (e.target.id === 'modal-overlay') this.closeModal();
        });
    }

    navigateTo(section) {
        if (!this.state.isAuthenticated && section !== 'dashboard') {
            this.showToast("Please sign in first!", "warning");
            return;
        }

        this.state.currentSection = section;
        const dashboard = document.getElementById('section-dashboard');
        const feature = document.getElementById('section-feature');

        if (section === 'dashboard') {
            dashboard.classList.remove('hidden');
            feature.classList.add('hidden');
        } else {
            dashboard.classList.add('hidden');
            feature.classList.remove('hidden');
            this.renderFeature(section);
        }
    }

    renderFeature(section) {
        const title = document.getElementById('feature-title');
        const content = document.getElementById('feature-content');
        content.innerHTML = '';

        switch (section) {
            case 'notes':
                title.innerText = 'Notes Manager';
                this.renderNotes(content);
                break;
            case 'pdfs':
                title.innerText = 'PDF Documents';
                this.renderFiles(content, "application/pdf");
                break;
            case 'images':
                title.innerText = 'Image Gallery';
                this.renderFiles(content, "image/");
                break;
            case 'videos':
                title.innerText = 'Video Vault';
                this.renderFiles(content, "video/");
                break;
            case 'urls':
                title.innerText = 'URL Manager';
                this.renderUrls(content);
                break;
            case 'chat':
                title.innerText = 'AI Agent Chat';
                content.innerHTML = '<div class="p-8 text-center text-slate-500">Use the floating chat button in the bottom right to talk to the AI Agent.</div>';
                break;
        }
    }

    /**
     * Notes Feature
     */
    renderNotes(container) {
        container.innerHTML = `
            <div class="grid grid-cols-1 lg:grid-cols-3 gap-8 animate-fade-in">
                <div class="lg:col-span-1 space-y-4">
                    <div class="bg-white p-4 rounded-xl border border-slate-200 shadow-sm">
                        <input type="text" id="note-search" placeholder="Search notes..." class="input-field mb-4">
                        <div id="notes-list" class="space-y-2 max-h-[500px] overflow-y-auto pr-2">
                            <!-- Notes list items -->
                        </div>
                        <button id="btn-add-note" class="btn-primary w-full mt-4 flex items-center justify-center gap-2">
                            <svg xmlns="http://www.w3.org/2000/svg" width="18" height="18" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><path d="M5 12h14"/><path d="M12 5v14"/></svg>
                            New Note
                        </button>
                    </div>
                </div>
                <div class="lg:col-span-2">
                    <div id="note-editor" class="bg-white rounded-xl border border-slate-200 shadow-sm overflow-hidden flex flex-col h-[600px] hidden">
                        <div class="p-4 border-b border-slate-100 flex items-center justify-between bg-slate-50">
                            <input type="text" id="note-title" placeholder="Note Title" class="bg-transparent font-bold text-lg focus:outline-none flex-1">
                            <div class="flex items-center gap-2">
                                <button id="btn-save-note" class="btn-primary text-sm">Save Note</button>
                                <button id="btn-delete-note" class="p-2 text-red-500 hover:bg-red-50 rounded">
                                    <svg xmlns="http://www.w3.org/2000/svg" width="20" height="20" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><path d="M3 6h18"/><path d="M19 6v14c0 1-1 2-2 2H7c-1 0-2-1-2-2V6"/><path d="M8 6V4c0-1 1-2 2-2h4c1 0 2 1 2 2v2"/></svg>
                                </button>
                            </div>
                        </div>
                        <div class="p-2 border-b border-slate-100 flex items-center gap-1 bg-white overflow-x-auto">
                            <button class="rich-editor-btn" data-command="bold" title="Bold"><svg xmlns="http://www.w3.org/2000/svg" width="18" height="18" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><path d="M6 4h8a4 4 0 0 1 4 4 4 4 0 0 1-4 4H6z"/><path d="M6 12h9a4 4 0 0 1 4 4 4 4 0 0 1-4 4H6z"/></svg></button>
                            <button class="rich-editor-btn" data-command="italic" title="Italic"><svg xmlns="http://www.w3.org/2000/svg" width="18" height="18" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><line x1="19" y1="4" x2="10" y2="4"/><line x1="14" y1="20" x2="5" y2="20"/><line x1="15" y1="4" x2="9" y2="20"/></svg></button>
                            <button class="rich-editor-btn" data-command="underline" title="Underline"><svg xmlns="http://www.w3.org/2000/svg" width="18" height="18" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><path d="M6 3v7a6 6 0 0 0 6 6 6 6 0 0 0 6-6V3"/><line x1="4" y1="21" x2="20" y2="21"/></svg></button>
                            <div class="w-px h-6 bg-slate-200 mx-1"></div>
                            <select id="font-size" class="text-xs bg-slate-100 rounded px-2 py-1 focus:outline-none">
                                <option value="3">Small</option>
                                <option value="4" selected>Normal</option>
                                <option value="5">Large</option>
                                <option value="6">Extra Large</option>
                            </select>
                        </div>
                        <div id="note-body" contenteditable="true" class="flex-1 p-6 focus:outline-none overflow-y-auto prose prose-slate max-w-none"></div>
                        <div class="p-3 bg-slate-50 border-t border-slate-100 text-[10px] text-slate-400 flex justify-between">
                            <span id="note-status">Draft</span>
                            <span id="note-timestamp"></span>
                        </div>
                    </div>
                    <div id="note-placeholder" class="bg-slate-50 rounded-xl border-2 border-dashed border-slate-200 h-[600px] flex flex-col items-center justify-center text-slate-400">
                        <svg xmlns="http://www.w3.org/2000/svg" width="48" height="48" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1" stroke-linecap="round" stroke-linejoin="round" class="mb-4"><path d="M14.5 2H6a2 2 0 0 0-2 2v16a2 2 0 0 0 2 2h12a2 2 0 0 0 2-2V7.5L14.5 2z"/><polyline points="14 2 14 8 20 8"/></svg>
                        <p>Select a note or create a new one to start editing</p>
                    </div>
                </div>
            </div>
        `;

        this.updateNotesList();
        this.bindNotesEvents();
    }

    updateNotesList(filter = '') {
        const list = document.getElementById('notes-list');
        const filtered = this.state.notes.filter(n => 
            n.title.toLowerCase().includes(filter.toLowerCase()) || 
            n.content.toLowerCase().includes(filter.toLowerCase())
        );

        list.innerHTML = filtered.map(note => `
            <div class="p-3 rounded-lg hover:bg-slate-50 border border-transparent hover:border-slate-200 cursor-pointer transition-all group" data-id="${note.id}">
                <h4 class="font-semibold text-sm truncate text-slate-800">${note.title || 'Untitled Note'}</h4>
                <p class="text-xs text-slate-400 mt-1">${new Date(note.timestamp).toLocaleDateString()}</p>
            </div>
        `).join('');

        list.querySelectorAll('[data-id]').forEach(el => {
            el.addEventListener('click', () => this.editNote(el.dataset.id));
        });
    }

    bindNotesEvents() {
        document.getElementById('note-search').addEventListener('input', (e) => this.updateNotesList(e.target.value));
        document.getElementById('btn-add-note').addEventListener('click', () => this.editNote(null));
        document.getElementById('btn-save-note').addEventListener('click', () => this.saveNote());
        document.getElementById('btn-delete-note').addEventListener('click', () => this.deleteNote());

        document.querySelectorAll('.rich-editor-btn').forEach(btn => {
            btn.addEventListener('click', () => {
                const command = btn.dataset.command;
                document.execCommand(command, false, null);
                btn.classList.toggle('active');
            });
        });

        document.getElementById('font-size').addEventListener('change', (e) => {
            document.execCommand('fontSize', false, e.target.value);
        });
    }

    editNote(id) {
        const editor = document.getElementById('note-editor');
        const placeholder = document.getElementById('note-placeholder');
        editor.classList.remove('hidden');
        placeholder.classList.add('hidden');

        if (id) {
            const note = this.state.notes.find(n => n.id === id);
            this.state.currentNote = { ...note };
            document.getElementById('note-title').value = note.title;
            document.getElementById('note-body').innerHTML = note.content;
            document.getElementById('note-timestamp').innerText = `Last saved: ${new Date(note.timestamp).toLocaleString()}`;
            document.getElementById('note-status').innerText = 'Saved';
        } else {
            this.state.currentNote = { id: Date.now().toString(), title: '', content: '', timestamp: new Date().toISOString() };
            document.getElementById('note-title').value = '';
            document.getElementById('note-body').innerHTML = '';
            document.getElementById('note-timestamp').innerText = '';
            document.getElementById('note-status').innerText = 'New Note';
        }
    }

    async saveNote() {
        const title = document.getElementById('note-title').value;
        const content = document.getElementById('note-body').innerHTML;
        
        if (!title) {
            this.showToast("Please enter a title", "warning");
            return;
        }

        this.showLoader(true);
        try {
            const note = {
                id: this.state.currentNote.id,
                title,
                content,
                timestamp: new Date().toISOString(),
                category: 'General'
            };

            const existingIndex = this.state.notes.findIndex(n => n.id === note.id);
            if (existingIndex > -1) {
                // Update in Sheet - we need to find the row. For simplicity, we'll overwrite the whole sheet or find row by ID
                // In a real app, we'd use a more robust row finding logic.
                // Here we'll just append if new, or we'd need to fetch all and rewrite.
                // Let's implement a simple "Rewrite all" for notes for now.
                this.state.notes[existingIndex] = note;
            } else {
                this.state.notes.push(note);
            }

            // Sync to Sheets
            const values = this.state.notes.map(n => [n.id, n.title, n.content, n.timestamp, n.category]);
            await updateSheetRow(this.state.spreadsheetId, 'Notes!A2', values); // This overwrites from A2 downwards

            this.showToast("Note saved successfully!");
            this.updateNotesList();
            this.editNote(note.id);
        } catch (e) {
            console.error(e);
            this.showToast("Failed to save note", "error");
        } finally {
            this.showLoader(false);
        }
    }

    async deleteNote() {
        if (!confirm("Are you sure you want to delete this note?")) return;

        this.showLoader(true);
        try {
            this.state.notes = this.state.notes.filter(n => n.id !== this.state.currentNote.id);
            
            // Clear sheet and rewrite
            await clearSheetRow(this.state.spreadsheetId, 'Notes!A2:E100');
            const values = this.state.notes.map(n => [n.id, n.title, n.content, n.timestamp, n.category]);
            if (values.length > 0) {
                await updateSheetRow(this.state.spreadsheetId, 'Notes!A2', values);
            }

            this.showToast("Note deleted");
            this.updateNotesList();
            document.getElementById('note-editor').classList.add('hidden');
            document.getElementById('note-placeholder').classList.remove('hidden');
        } catch (e) {
            this.showToast("Failed to delete note", "error");
        } finally {
            this.showLoader(false);
        }
    }

    /**
     * Files Feature (PDF, Image, Video)
     */
    async renderFiles(container, mimePrefix) {
        container.innerHTML = `
            <div class="space-y-6 animate-fade-in">
                <div class="flex flex-col md:flex-row gap-4 items-center justify-between bg-white p-4 rounded-xl border border-slate-200 shadow-sm">
                    <div class="flex-1 w-full">
                        <input type="text" id="file-search" placeholder="Search files..." class="input-field">
                    </div>
                    <div class="flex items-center gap-2 w-full md:w-auto">
                        <input type="file" id="file-upload-input" class="hidden" accept="${mimePrefix === 'application/pdf' ? '.pdf' : mimePrefix + '*'}">
                        <button id="btn-upload-file" class="btn-primary flex-1 md:flex-none flex items-center justify-center gap-2">
                            <svg xmlns="http://www.w3.org/2000/svg" width="18" height="18" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><path d="M21 15v4a2 2 0 0 1-2 2H5a2 2 0 0 1-2-2v-4"/><polyline points="17 8 12 3 7 8"/><line x1="12" y1="3" x2="12" y2="15"/></svg>
                            Upload
                        </button>
                    </div>
                </div>

                <div id="files-grid" class="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-4 gap-6">
                    <!-- Files will be listed here -->
                </div>

                <div id="files-empty" class="hidden py-20 text-center text-slate-400 bg-slate-50 rounded-2xl border-2 border-dashed border-slate-200">
                    <p>No files found. Start by uploading one!</p>
                </div>
            </div>
        `;

        this.bindFilesEvents(mimePrefix);
        await this.loadFiles(mimePrefix);
    }

    async loadFiles(mimePrefix) {
        this.showLoader(true);
        try {
            const query = `mimeType contains '${mimePrefix}' and trashed = false`;
            const files = await listFilesFromDrive(query);
            this.state.files = files;
            this.updateFilesGrid(files, mimePrefix);
        } catch (e) {
            this.showToast("Failed to load files", "error");
        } finally {
            this.showLoader(false);
        }
    }

    updateFilesGrid(files, mimePrefix) {
        const grid = document.getElementById('files-grid');
        const empty = document.getElementById('files-empty');

        if (files.length === 0) {
            grid.innerHTML = '';
            empty.classList.remove('hidden');
            return;
        }

        empty.classList.add('hidden');
        grid.innerHTML = files.map(file => {
            let preview = '';
            if (mimePrefix.startsWith('image/')) {
                preview = `<img src="${file.thumbnailLink || 'https://via.placeholder.com/150'}" class="w-full h-40 object-cover rounded-lg mb-3">`;
            } else if (mimePrefix.startsWith('video/')) {
                preview = `<div class="w-full h-40 bg-slate-900 rounded-lg mb-3 flex items-center justify-center text-white">
                    <svg xmlns="http://www.w3.org/2000/svg" width="48" height="48" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><circle cx="12" cy="12" r="10"/><polygon points="10 8 16 12 10 16 10 8"/></svg>
                </div>`;
            } else {
                preview = `<div class="w-full h-40 bg-red-50 rounded-lg mb-3 flex items-center justify-center text-red-500">
                    <svg xmlns="http://www.w3.org/2000/svg" width="48" height="48" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><path d="M14.5 2H6a2 2 0 0 0-2 2v16a2 2 0 0 0 2 2h12a2 2 0 0 0 2-2V7.5L14.5 2z"/><polyline points="14 2 14 8 20 8"/><path d="M9 15h6"/><path d="M9 19h6"/></svg>
                </div>`;
            }

            return `
                <div class="bg-white p-4 rounded-xl border border-slate-200 shadow-sm hover:shadow-md transition-all group">
                    ${preview}
                    <h4 class="font-semibold text-sm truncate text-slate-800 mb-1" title="${file.name}">${file.name}</h4>
                    <p class="text-[10px] text-slate-400 mb-4">${new Date(file.createdTime).toLocaleDateString()}</p>
                    <div class="flex items-center gap-2">
                        <button class="btn-view-file flex-1 text-xs py-1.5 bg-slate-100 text-slate-600 rounded hover:bg-slate-200 transition-colors" data-id="${file.id}" data-link="${file.webViewLink}">View</button>
                        <button class="btn-delete-file p-1.5 text-red-500 hover:bg-red-50 rounded transition-colors" data-id="${file.id}">
                            <svg xmlns="http://www.w3.org/2000/svg" width="16" height="16" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><path d="M3 6h18"/><path d="M19 6v14c0 1-1 2-2 2H7c-1 0-2-1-2-2V6"/><path d="M8 6V4c0-1 1-2 2-2h4c1 0 2 1 2 2v2"/></svg>
                        </button>
                    </div>
                </div>
            `;
        }).join('');

        grid.querySelectorAll('.btn-view-file').forEach(btn => {
            btn.addEventListener('click', () => {
                if (mimePrefix.startsWith('video/')) {
                    this.showVideoModal(btn.dataset.id);
                } else if (mimePrefix.startsWith('image/')) {
                    this.showImageModal(btn.dataset.id);
                } else {
                    window.open(btn.dataset.link, '_blank');
                }
            });
        });

        grid.querySelectorAll('.btn-delete-file').forEach(btn => {
            btn.addEventListener('click', () => this.handleDeleteFile(btn.dataset.id, mimePrefix));
        });
    }

    bindFilesEvents(mimePrefix) {
        const uploadBtn = document.getElementById('btn-upload-file');
        const fileInput = document.getElementById('file-upload-input');
        const searchInput = document.getElementById('file-search');

        uploadBtn.addEventListener('click', () => fileInput.click());
        fileInput.addEventListener('change', (e) => this.handleFileUpload(e.target.files[0], mimePrefix));
        searchInput.addEventListener('input', (e) => {
            const filtered = this.state.files.filter(f => f.name.toLowerCase().includes(e.target.value.toLowerCase()));
            this.updateFilesGrid(filtered, mimePrefix);
        });
    }

    async handleFileUpload(file, mimePrefix) {
        if (!file) return;
        this.showLoader(true);
        try {
            await uploadFileToDrive(file, { name: file.name });
            this.showToast("File uploaded successfully!");
            await this.loadFiles(mimePrefix);
        } catch (e) {
            this.showToast("Upload failed", "error");
        } finally {
            this.showLoader(false);
            document.getElementById('file-upload-input').value = '';
        }
    }

    async handleDeleteFile(id, mimePrefix) {
        if (!confirm("Delete this file permanently?")) return;
        this.showLoader(true);
        try {
            await deleteFileFromDrive(id);
            this.showToast("File deleted");
            await this.loadFiles(mimePrefix);
        } catch (e) {
            this.showToast("Delete failed", "error");
        } finally {
            this.showLoader(false);
        }
    }

    /**
     * URL Manager Feature
     */
    renderUrls(container) {
        container.innerHTML = `
            <div class="space-y-6 animate-fade-in">
                <div class="bg-white p-6 rounded-xl border border-slate-200 shadow-sm">
                    <form id="url-form" class="grid grid-cols-1 md:grid-cols-4 gap-4">
                        <div class="md:col-span-1">
                            <input type="text" id="url-name" placeholder="Name (e.g. Google)" class="input-field" required>
                        </div>
                        <div class="md:col-span-2">
                            <input type="url" id="url-link" placeholder="URL (https://...)" class="input-field" required>
                        </div>
                        <div class="md:col-span-1">
                            <button type="submit" class="btn-primary w-full">Add Link</button>
                        </div>
                    </form>
                </div>

                <div class="bg-white rounded-xl border border-slate-200 shadow-sm overflow-hidden">
                    <div class="p-4 border-b border-slate-100 bg-slate-50 flex items-center justify-between">
                        <h4 class="font-bold text-slate-800">Saved Links</h4>
                        <input type="text" id="url-search" placeholder="Search links..." class="px-3 py-1 text-sm bg-white border border-slate-200 rounded-lg focus:outline-none focus:ring-2 focus:ring-blue-500">
                    </div>
                    <div class="overflow-x-auto">
                        <table class="w-full text-left text-sm">
                            <thead class="bg-slate-50 text-slate-500 uppercase text-[10px] font-bold">
                                <tr>
                                    <th class="px-6 py-3">Name</th>
                                    <th class="px-6 py-3">URL</th>
                                    <th class="px-6 py-3 text-right">Actions</th>
                                </tr>
                            </thead>
                            <tbody id="urls-table-body" class="divide-y divide-slate-100">
                                <!-- URL rows -->
                            </tbody>
                        </table>
                    </div>
                    <div id="urls-empty" class="hidden py-10 text-center text-slate-400">
                        No links saved yet.
                    </div>
                </div>
            </div>
        `;

        this.updateUrlsTable();
        this.bindUrlsEvents();
    }

    updateUrlsTable(filter = '') {
        const body = document.getElementById('urls-table-body');
        const empty = document.getElementById('urls-empty');
        const filtered = this.state.urls.filter(u => 
            u.name.toLowerCase().includes(filter.toLowerCase()) || 
            u.url.toLowerCase().includes(filter.toLowerCase())
        );

        if (filtered.length === 0) {
            body.innerHTML = '';
            empty.classList.remove('hidden');
            return;
        }

        empty.classList.add('hidden');
        body.innerHTML = filtered.map(url => `
            <tr class="hover:bg-slate-50 transition-colors group">
                <td class="px-6 py-4 font-medium text-slate-900">${url.name}</td>
                <td class="px-6 py-4 text-blue-600 truncate max-w-xs">
                    <a href="${url.url}" target="_blank" class="hover:underline">${url.url}</a>
                </td>
                <td class="px-6 py-4 text-right">
                    <button class="btn-delete-url p-2 text-red-500 hover:bg-red-50 rounded transition-colors" data-id="${url.id}">
                        <svg xmlns="http://www.w3.org/2000/svg" width="16" height="16" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><path d="M3 6h18"/><path d="M19 6v14c0 1-1 2-2 2H7c-1 0-2-1-2-2V6"/><path d="M8 6V4c0-1 1-2 2-2h4c1 0 2 1 2 2v2"/></svg>
                    </button>
                </td>
            </tr>
        `).join('');

        body.querySelectorAll('.btn-delete-url').forEach(btn => {
            btn.addEventListener('click', () => this.handleDeleteUrl(btn.dataset.id));
        });
    }

    bindUrlsEvents() {
        document.getElementById('url-form').addEventListener('submit', (e) => {
            e.preventDefault();
            this.handleAddUrl();
        });
        document.getElementById('url-search').addEventListener('input', (e) => this.updateUrlsTable(e.target.value));
    }

    async handleAddUrl() {
        const name = document.getElementById('url-name').value;
        const urlLink = document.getElementById('url-link').value;

        this.showLoader(true);
        try {
            const newUrl = { id: Date.now().toString(), name, url: urlLink, category: 'General' };
            this.state.urls.push(newUrl);
            
            // Sync to Sheets
            const values = this.state.urls.map(u => [u.id, u.name, u.url, u.category]);
            await updateSheetRow(this.state.spreadsheetId, 'URLs!A2', values);

            this.showToast("Link saved!");
            this.updateUrlsTable();
            document.getElementById('url-form').reset();
        } catch (e) {
            this.showToast("Failed to save link", "error");
        } finally {
            this.showLoader(false);
        }
    }

    async handleDeleteUrl(id) {
        if (!confirm("Delete this link?")) return;
        this.showLoader(true);
        try {
            this.state.urls = this.state.urls.filter(u => u.id !== id);
            await clearSheetRow(this.state.spreadsheetId, 'URLs!A2:D100');
            const values = this.state.urls.map(u => [u.id, u.name, u.url, u.category]);
            if (values.length > 0) {
                await updateSheetRow(this.state.spreadsheetId, 'URLs!A2', values);
            }
            this.showToast("Link deleted");
            this.updateUrlsTable();
        } catch (e) {
            this.showToast("Delete failed", "error");
        } finally {
            this.showLoader(false);
        }
    }

    /**
     * Chatbot Logic
     */
    handleChatSubmit() {
        const input = document.getElementById('chat-input');
        const query = input.value.trim();
        if (!query) return;

        this.addChatMessage('user', query);
        input.value = '';

        // Simple local search logic
        setTimeout(() => {
            const response = this.processChatQuery(query.toLowerCase());
            this.addChatMessage('bot', response);
        }, 500);
    }

    addChatMessage(role, text) {
        const container = document.getElementById('chat-messages');
        const bubble = document.createElement('div');
        bubble.className = `chat-bubble ${role} animate-fade-in`;
        bubble.innerText = text;
        container.appendChild(bubble);
        container.scrollTop = container.scrollHeight;
    }

    processChatQuery(query) {
        if (query.includes('note')) {
            const found = this.state.notes.filter(n => n.title.toLowerCase().includes(query) || n.content.toLowerCase().includes(query));
            if (found.length > 0) {
                return `I found ${found.length} note(s) matching your query: "${found[0].title}". You can find them in the Notes section.`;
            }
            return "I couldn't find any notes matching that. Try searching for something else!";
        }

        if (query.includes('link') || query.includes('url')) {
            const found = this.state.urls.filter(u => u.name.toLowerCase().includes(query) || u.url.toLowerCase().includes(query));
            if (found.length > 0) {
                return `I found a link for you: ${found[0].name} (${found[0].url}). Check the URL Manager for more.`;
            }
            return "No matching links found in your URL Manager.";
        }

        if (query.includes('file') || query.includes('pdf') || query.includes('image')) {
            return "I can't search file contents yet, but you can browse your PDFs, Images, and Videos from the dashboard!";
        }

        if (query.includes('help') || query.includes('navigate')) {
            return "You can click on any card on the dashboard to manage your Notes, Files, or Links. I'm here to help you find things!";
        }

        return "I'm not sure how to help with that specifically. Try asking about your notes, links, or how to navigate the app!";
    }

    /**
     * UI Utilities
     */
    showLoader(show) {
        document.getElementById('global-loader').classList.toggle('hidden', !show);
    }

    showToast(message, type = 'success') {
        const toast = document.createElement('div');
        toast.className = `fixed top-20 right-4 px-6 py-3 rounded-xl shadow-2xl z-[110] animate-fade-in text-white font-medium ${type === 'success' ? 'bg-emerald-500' : type === 'error' ? 'bg-red-500' : 'bg-amber-500'}`;
        toast.innerText = message;
        document.body.appendChild(toast);
        setTimeout(() => toast.remove(), 3000);
    }

    showSetupModal() {
        const content = document.getElementById('modal-content');
        content.innerHTML = `
            <div class="p-8 space-y-6">
                <div class="text-center">
                    <h2 class="text-2xl font-bold text-slate-900">Initial Setup Required</h2>
                    <p class="text-slate-500 mt-2">To use this assistant, you need to provide your Google Cloud API credentials.</p>
                </div>
                <div class="space-y-4">
                    <div>
                        <label class="block text-sm font-semibold text-slate-700 mb-1">Google Client ID</label>
                        <input type="text" id="setup-client-id" class="input-field" placeholder="xxxx-xxxx.apps.googleusercontent.com" value="${this.state.config.clientId}">
                    </div>
                    <div>
                        <label class="block text-sm font-semibold text-slate-700 mb-1">Google API Key</label>
                        <input type="password" id="setup-api-key" class="input-field" placeholder="AIza..." value="${this.state.config.apiKey}">
                    </div>
                    <div class="bg-blue-50 p-4 rounded-lg text-xs text-blue-700 leading-relaxed">
                        <strong>How to get these?</strong><br>
                        1. Go to <a href="https://console.cloud.google.com" target="_blank" class="underline">Google Cloud Console</a><br>
                        2. Create a project and enable <strong>Google Drive API</strong> and <strong>Google Sheets API</strong>.<br>
                        3. Create <strong>OAuth 2.0 Client ID</strong> (Web Application) and an <strong>API Key</strong>.<br>
                        4. Add <code>${window.location.origin}</code> to Authorized JavaScript Origins.
                    </div>
                </div>
                <button id="btn-save-setup" class="btn-primary w-full py-3">Save and Initialize</button>
            </div>
        `;
        document.getElementById('modal-overlay').classList.remove('hidden');

        document.getElementById('btn-save-setup').addEventListener('click', () => {
            const clientId = document.getElementById('setup-client-id').value;
            const apiKey = document.getElementById('setup-api-key').value;
            
            if (!clientId || !apiKey) {
                alert("Both fields are required!");
                return;
            }

            localStorage.setItem('spa_client_id', clientId);
            localStorage.setItem('spa_api_key', apiKey);
            window.location.reload();
        });
    }

    closeModal() {
        document.getElementById('modal-overlay').classList.add('hidden');
    }

    showVideoModal(fileId) {
        const content = document.getElementById('modal-content');
        // Google Drive video player embed
        content.innerHTML = `
            <div class="p-4 border-b border-slate-100 flex items-center justify-between">
                <h3 class="font-bold">Video Player</h3>
                <button onclick="document.getElementById('modal-overlay').classList.add('hidden')" class="p-1 hover:bg-slate-100 rounded">
                    <svg xmlns="http://www.w3.org/2000/svg" width="20" height="20" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><path d="M18 6 6 18"/><path d="m6 6 12 12"/></svg>
                </button>
            </div>
            <div class="aspect-video bg-black">
                <iframe src="https://drive.google.com/file/d/${fileId}/preview" class="w-full h-full" allow="autoplay"></iframe>
            </div>
        `;
        document.getElementById('modal-overlay').classList.remove('hidden');
    }

    showImageModal(fileId) {
        const content = document.getElementById('modal-content');
        content.innerHTML = `
            <div class="p-4 border-b border-slate-100 flex items-center justify-between">
                <h3 class="font-bold">Image Preview</h3>
                <button onclick="document.getElementById('modal-overlay').classList.add('hidden')" class="p-1 hover:bg-slate-100 rounded">
                    <svg xmlns="http://www.w3.org/2000/svg" width="20" height="20" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><path d="M18 6 6 18"/><path d="m6 6 12 12"/></svg>
                </button>
            </div>
            <div class="p-4 flex items-center justify-center bg-slate-100 overflow-auto">
                <img src="https://drive.google.com/uc?id=${fileId}" class="max-w-full max-h-[70vh] shadow-2xl rounded-lg">
            </div>
        `;
        document.getElementById('modal-overlay').classList.remove('hidden');
    }

    render() {
        // Initial render logic if needed
    }
}

export default new App();
