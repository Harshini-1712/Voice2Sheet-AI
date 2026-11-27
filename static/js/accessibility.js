/**
 * Accessibility layer ("Voice-first mode") for the Voice-Controlled Excel Assistant.
 *
 * Makes the app usable without seeing the screen:
 *  - speaks every result aloud (browser speechSynthesis: instant, works offline)
 *  - listens hands-free: re-opens the microphone after each reply
 *  - sound cues (earcons) for listening / success / error
 *  - spoken help, repeat, speed control, "what did you hear"
 *  - asks for spoken confirmation before destructive commands
 *  - fixes spoken cell references ("a one" -> "a1")
 *  - screen-reader support: live regions, labels, keyboard shortcuts
 *
 * Keyboard: Alt+A mode on/off, Esc stop talking, Alt+R repeat, Alt+H help,
 *           Alt+P pause/resume mic, Alt+V built-in voice / screen reader,
 *           Alt+U choose file, Space start/stop mic (existing).
 */
class AccessibleVoice {
    constructor(app) {
        this.app = app;
        this.active = false;
        this.paused = false;          // user paused the microphone
        this.speaking = false;
        this.ttsEnabled = true;       // false => rely on a screen reader via live region
        this.rate = 1.0;
        this.lastSpoken = '';
        this.lastHeard = '';
        this.pendingConfirm = null;
        this.confirmedCmd = null;
        this.helpIndex = -1;
        this.micDenied = false;
        this.failStreak = 0;
        this.audioCtx = null;
        this.voice = null;
        this.speakTimer = null;

        this.helpPages = [
            'Voice help, page 1 of 6, reading the sheet. Say describe sheet for an overview. Say read all to hear the data ten rows at a time, then read more. Say read row 2, read column B, read cell A1, or read range A1 to B3. Say find followed by a word to locate it.',
            'Page 2 of 6, moving around. Say where am I, next row, previous row, next column, previous column, go to C5, go to row 7, top, or last row. After each move I read the cell.',
            'Page 3 of 6, entering data. Say write hello in cell A1, or set B2 to 100. Say clear cell B2, delete row 3, or insert row 5. I will ask you to say yes before I delete or clear anything.',
            'Page 4 of 6, calculations. Say sum column B, average of column C, sum A1 to A10 in cell A11, or maximum of B1 to B10. I will tell you the result.',
            'Page 5 of 6, sheets and files. Say create sample sales data, create new sheet named Report, switch to sheet Report, list all sheets, save the workbook, or download. To open a file from your computer press Alt and U.',
            'Page 6 of 6, controlling me. Say stop to silence me, repeat, what did you hear, speak faster, speak slower, pause listening, or turn off voice mode. Press Escape to stop me talking at any time. Say use screen reader if you already have a screen reader running.',
        ];

        this.buildLiveRegions();
        this.bindUI();
        this.decorateStaticMarkup();
        this.wrapAppHooks();
        this.loadVoice();
        this.restorePreferences();
        this.watchdog = setInterval(() => this.ensureListening(), 2500);
    }

    // ------------------------------------------------------------------ setup
    buildLiveRegions() {
        const mk = (id, role, live) => {
            let el = document.getElementById(id);
            if (!el) {
                el = document.createElement('div');
                el.id = id;
                el.className = 'sr-only';
                document.body.appendChild(el);
            }
            el.setAttribute('role', role);
            el.setAttribute('aria-live', live);
            el.setAttribute('aria-atomic', 'true');
            return el;
        };
        this.liveEl = mk('a11yLive', 'status', 'polite');
        this.alertEl = mk('a11yAlert', 'alert', 'assertive');

        // Visible caption bar: shows what was heard / said (low-vision users)
        this.caption = document.getElementById('a11yCaption');
        if (!this.caption) {
            this.caption = document.createElement('div');
            this.caption.id = 'a11yCaption';
            this.caption.className = 'a11y-caption';
            this.caption.setAttribute('aria-hidden', 'true');
            document.body.appendChild(this.caption);
        }
    }

    bindUI() {
        this.btn = document.getElementById('a11yBtn');
        this.btn?.addEventListener('click', () => this.toggle());

        document.addEventListener('keydown', (e) => {
            if (e.altKey && !e.ctrlKey && !e.metaKey) {
                const map = {
                    KeyA: () => this.toggle(),
                    KeyR: () => this.repeat(),
                    KeyH: () => this.help(true),
                    KeyP: () => this.togglePause(),
                    KeyV: () => this.toggleTTS(),
                    KeyU: () => this.app.fileInput?.click(),
                };
                if (map[e.code]) {
                    e.preventDefault();
                    this.unlockAudio();
                    map[e.code]();
                    return;
                }
            }
            if (e.key === 'Escape' && (this.speaking || this.active)) {
                this.stopSpeaking();
            }
        });

        // Make the (otherwise unfocusable) upload label usable from the keyboard
        const up = document.getElementById('uploadContent');
        if (up) {
            up.setAttribute('tabindex', '0');
            up.setAttribute('role', 'button');
            up.setAttribute('aria-label', 'Upload an Excel or CSV file. Press Enter to choose a file.');
            up.addEventListener('keydown', (e) => {
                if (e.key === 'Enter' || e.key === ' ') {
                    e.preventDefault();
                    this.app.fileInput?.click();
                }
            });
        }
    }

    decorateStaticMarkup() {
        const set = (id, attrs) => {
            const el = document.getElementById(id);
            if (el) Object.entries(attrs).forEach(([k, v]) => el.setAttribute(k, v));
        };
        set('voiceBtn', {
            'aria-label': 'Microphone. Press to start or stop listening. Shortcut: Space bar.',
            'aria-pressed': 'false',
        });
        set('commandInput', { 'aria-label': 'Type a command, then press Enter' });
        set('sendBtn', { 'aria-label': 'Send command' });
        set('closeChart', { 'aria-label': 'Close chart' });
        set('closeAssistant', { 'aria-label': 'Close assistant message' });
        set('closeModal', { 'aria-label': 'Close help' });
        set('toast', { 'aria-hidden': 'true' });          // results go through our live region
        set('helpModal', { role: 'dialog', 'aria-modal': 'true', 'aria-label': 'Voice command help' });
        set('excelTable', { 'aria-label': 'Spreadsheet preview' });
        set('voiceFeedback', { 'aria-label': 'Server voice feedback' });
        document.querySelectorAll('.action-btn').forEach(b => {
            if (!b.getAttribute('aria-label')) {
                b.setAttribute('aria-label', 'Quick action: ' + b.textContent.trim());
            }
        });
        document.querySelectorAll('svg').forEach(s => s.setAttribute('aria-hidden', 'true'));
        this.decorateTable();
    }

    decorateTable() {
        const table = document.getElementById('excelTable');
        if (!table) return;
        const rows = table.querySelectorAll('tbody tr').length;
        const sheet = document.querySelector('.sheet-tab.active')?.textContent.trim() || 'sheet';
        table.setAttribute('aria-label', `Spreadsheet preview, ${sheet}, ${rows} rows shown`);
        table.querySelectorAll('thead th').forEach(th => th.setAttribute('scope', 'col'));
    }

    /** Hook into the existing app without rewriting it. */
    wrapAppHooks() {
        const app = this.app;

        // Space / voice button / Alt+P all go through toggleListening
        const origToggle = app.toggleListening.bind(app);
        app.toggleListening = () => {
            this.unlockAudio();
            if (this.speaking) { this.stopSpeaking(); return; }   // Space while I talk = be quiet
            if (app.isListening) {
                this.paused = this.active;                         // manual stop pauses hands-free mode
            } else {
                this.paused = false; this.micDenied = false; this.failStreak = 0;
            }
            origToggle();
            this.syncMicState();
        };

        const origStart = app.startListening.bind(app);
        app.startListening = () => {
            if (this.speaking) return;                      // never listen to our own voice
            origStart();
        };

        const rec = app.recognition;
        if (rec) {
            const origErr = rec.onerror;
            rec.onerror = (ev) => {
                origErr?.(ev);
                if (!this.active) return;
                if (ev.error === 'not-allowed' || ev.error === 'service-not-allowed') {
                    this.micDenied = true;
                    this.say('The microphone is blocked. Allow microphone access in your browser, then reload the page. ' +
                             'You can still type commands: press Tab to reach the command box, then Enter.', { alert: true });
                    app.commandInput?.focus();
                } else if (ev.error === 'network') {
                    this.failStreak++;
                    if (this.failStreak === 1) {
                        this.say('Speech recognition needs an internet connection. Trying again.', { alert: true, noResume: true });
                    }
                } else if (ev.error === 'audio-capture') {
                    this.micDenied = true;
                    this.say('I cannot find a microphone. Plug one in, or type commands in the command box.', { alert: true });
                }
            };
            const origResult = rec.onresult;
            rec.onresult = (ev) => { this.failStreak = 0; origResult?.(ev); };
        }

        // keep aria-pressed on the mic button in sync
        const origStatus = app.updateStatus.bind(app);
        app.updateStatus = (text, status) => {
            origStatus(text, status);
            this.syncMicState();
            if (this.active) this.setCaption(status === 'listening' ? 'Listening…' : '');
        };
    }

    syncMicState() {
        document.getElementById('voiceBtn')?.setAttribute('aria-pressed', String(!!this.app.isListening));
    }

    loadVoice() {
        if (!('speechSynthesis' in window)) { this.ttsEnabled = false; return; }
        const pick = () => {
            const voices = speechSynthesis.getVoices();
            this.voice = voices.find(v => /^en[-_]IN/i.test(v.lang))
                || voices.find(v => /^en[-_](US|GB)/i.test(v.lang))
                || voices.find(v => /^en/i.test(v.lang)) || null;
        };
        pick();
        speechSynthesis.addEventListener?.('voiceschanged', pick);
    }

    restorePreferences() {
        try {
            const r = parseFloat(localStorage.getItem('a11y_rate'));
            if (r >= 0.5 && r <= 2) this.rate = r;
            if (localStorage.getItem('a11y_tts') === '0') this.ttsEnabled = false;
            const wantOn = localStorage.getItem('a11y_on') === '1' || /[?&]a11y=1/.test(location.search);
            if (wantOn) {
                // Browsers only allow audio/mic after a user gesture: start on first key or click.
                this.btn?.setAttribute('aria-label', 'Voice-first mode is saved as on. Press any key to start it.');
                this.setCaption('Press any key to start voice-first mode');
                const go = () => {
                    document.removeEventListener('keydown', go, true);
                    document.removeEventListener('pointerdown', go, true);
                    if (!this.active) this.activate(true);
                };
                document.addEventListener('keydown', go, true);
                document.addEventListener('pointerdown', go, true);
            }
        } catch (e) { /* storage unavailable */ }
    }

    // ------------------------------------------------------------ mode control
    toggle() { this.active ? this.deactivate() : this.activate(false); }

    activate(returning) {
        this.unlockAudio();
        this.active = true;
        this.paused = false;
        document.body.classList.add('a11y-mode');
        this.btn?.setAttribute('aria-pressed', 'true');
        this.btn?.setAttribute('aria-label', 'Voice-first mode is on. Press to turn off. Shortcut Alt A.');
        const lbl = this.btn?.querySelector('.a11y-label');
        if (lbl) lbl.textContent = 'Voice-first mode: ON';
        try { localStorage.setItem('a11y_on', '1'); } catch (e) {}
        this.earcon('on');

        let msg;
        if (!this.app.recognition) {
            msg = 'Voice-first mode is on, but this browser cannot hear you. Please use Google Chrome or Microsoft Edge. ' +
                  'Meanwhile, type commands in the command box and press Enter. I will read every answer aloud.';
        } else if (returning) {
            msg = 'Voice-first mode is on. I am listening after each reply. Say help for commands.';
        } else {
            msg = 'Voice-first mode is on. I will read every result aloud and listen again after I finish speaking. ' +
                  'Say help to hear what you can ask, stop to silence me, or turn off voice mode to exit. ' +
                  'To begin, try saying: create sample sales data, then describe sheet.';
        }
        this.say(msg, { interrupt: true });
    }

    deactivate() {
        this.stopSpeaking();
        this.active = false;
        document.body.classList.remove('a11y-mode');
        this.btn?.setAttribute('aria-pressed', 'false');
        this.btn?.setAttribute('aria-label', 'Voice-first mode is off. Press to turn on. Shortcut Alt A.');
        if (this.btn?.querySelector('.a11y-label')) this.btn.querySelector('.a11y-label').textContent = 'Voice-first mode: OFF';
        try { localStorage.setItem('a11y_on', '0'); } catch (e) {}
        this.app.stopListening();
        this.setCaption('');
        this.announce('Voice-first mode is off.');
        if (this.ttsEnabled) this.speakRaw('Voice-first mode is off.');
    }

    togglePause() {
        if (!this.active) { this.app.toggleListening(); return; }
        this.paused = !this.paused;
        if (this.paused) {
            this.app.stopListening();
            this.say('Listening paused. Press Alt P or the space bar to resume.', { noResume: true });
        } else {
            this.micDenied = false; this.failStreak = 0;
            this.say('Listening.', { interrupt: true });
        }
    }

    toggleTTS() {
        this.ttsEnabled = !this.ttsEnabled;
        try { localStorage.setItem('a11y_tts', this.ttsEnabled ? '1' : '0'); } catch (e) {}
        if (this.ttsEnabled) {
            this.say('Built-in voice on.');
        } else {
            this.stopSpeaking();
            this.announce('Screen reader mode. Results will be announced by your screen reader.');
        }
    }

    // ------------------------------------------------------------------ speech
    /** Make text sound right: "A1:B10" -> "A 1 to B 10", "=" -> "equals". */
    prepareForSpeech(text) {
        return String(text)
            .replace(/\b([A-Za-z]{1,2})(\d{1,5})\s*[:\-]\s*([A-Za-z]{1,2})(\d{1,5})\b/g, '$1 $2 to $3 $4')
            .replace(/\b([A-Z]{1,2})(\d{1,5})\b/g, '$1 $2')
            .replace(/=/g, ' equals ')
            .replace(/\s+/g, ' ')
            .trim();
    }

    chunk(text) {
        const parts = text.match(/[^.!?;]+[.!?;]*/g) || [text];
        const out = [];
        let cur = '';
        for (const p of parts) {
            if ((cur + p).length > 170 && cur) { out.push(cur.trim()); cur = p; } else { cur += p; }
        }
        if (cur.trim()) out.push(cur.trim());
        return out;
    }

    /**
     * Say something to the user.
     *  opts.interrupt  cut off current speech first
     *  opts.alert      use the assertive live region (errors)
     *  opts.noResume   do not reopen the mic when finished
     */
    say(text, opts = {}) {
        this.lastSpoken = text;
        this.setCaption(text);
        if (!this.ttsEnabled) {
            this.announce(text, opts.alert);
            if (!opts.noResume) this.ensureListening();
            return;
        }
        // In normal (non-voice-first) mode with TTS on we still use the live region
        // so screen-reader users hear results; the built-in voice is for active mode.
        if (!this.active && !this.app.voiceFeedback?.checked) { this.announce(text, opts.alert); return; }
        this.speakRaw(text, opts);
    }

    speakRaw(text, opts = {}) {
        if (!('speechSynthesis' in window)) { this.announce(text, opts.alert); return; }
        if (opts.interrupt !== false) speechSynthesis.cancel();
        clearTimeout(this.speakTimer);

        // The microphone must be off while we talk, or we would hear ourselves.
        this.speaking = true;
        try { this.app.recognition?.abort(); } catch (e) {}

        const chunks = this.chunk(this.prepareForSpeech(text));
        let i = 0;
        const done = () => {
            clearTimeout(this.speakTimer);
            this.speaking = false;
            this.setCaption('');
            if (!opts.noResume) setTimeout(() => this.ensureListening(), 250);
        };
        const next = () => {
            if (i >= chunks.length) return done();
            const u = new SpeechSynthesisUtterance(chunks[i++]);
            u.rate = this.rate;
            u.lang = (this.voice && this.voice.lang) || 'en-US';
            if (this.voice) u.voice = this.voice;
            u.onend = next;
            u.onerror = (e) => { if (e.error === 'interrupted' || e.error === 'canceled') return; next(); };
            try {
                speechSynthesis.speak(u);
            } catch (err) {
                // Speech engine unavailable: never leave the app stuck "speaking"
                console.warn('speechSynthesis failed, using live region instead', err);
                this.ttsEnabled = false;
                this.announce(text, opts.alert);
                done();
            }
        };
        // Safety net: some browsers never fire onend
        this.speakTimer = setTimeout(done, Math.min(120000, text.length * 110 / this.rate + 4000));
        next();
    }

    stopSpeaking() {
        try { speechSynthesis.cancel(); } catch (e) {}
        clearTimeout(this.speakTimer);
        const was = this.speaking;
        this.speaking = false;
        if (was) { this.setCaption(''); setTimeout(() => this.ensureListening(), 200); }
    }

    announce(text, assertive = false) {
        const el = assertive ? this.alertEl : this.liveEl;
        el.textContent = '';
        // Re-set on next tick so identical messages are announced again
        setTimeout(() => { el.textContent = text; }, 30);
    }

    setCaption(text) {
        if (!this.caption) return;
        this.caption.textContent = text || '';
        this.caption.classList.toggle('show', !!text && this.active);
    }

    repeat() {
        if (this.lastSpoken) this.say(this.lastSpoken, { interrupt: true });
        else this.say('There is nothing to repeat yet.');
    }

    help(restart) {
        if (restart || this.helpIndex < 0) this.helpIndex = 0; else this.helpIndex = (this.helpIndex + 1) % this.helpPages.length;
        const tail = this.helpIndex < this.helpPages.length - 1 ? ' Say more help for the next page.' : ' That is the end of help.';
        this.say(this.helpPages[this.helpIndex] + tail, { interrupt: true });
    }

    // ----------------------------------------------------------------- earcons
    unlockAudio() {
        try {
            if (!this.audioCtx) this.audioCtx = new (window.AudioContext || window.webkitAudioContext)();
            if (this.audioCtx.state === 'suspended') this.audioCtx.resume();
        } catch (e) {}
    }

    earcon(kind) {
        if (!this.audioCtx) return;
        const tones = {
            on: [[523, 0.09], [659, 0.09], [784, 0.12]],
            listen: [[880, 0.07]],
            done: [[660, 0.07], [880, 0.09]],
            error: [[220, 0.18], [175, 0.2]],
        }[kind] || [];
        let t = this.audioCtx.currentTime;
        tones.forEach(([f, d]) => {
            const o = this.audioCtx.createOscillator();
            const g = this.audioCtx.createGain();
            o.frequency.value = f;
            o.type = kind === 'error' ? 'square' : 'sine';
            g.gain.setValueAtTime(0.0001, t);
            g.gain.exponentialRampToValueAtTime(0.12, t + 0.01);
            g.gain.exponentialRampToValueAtTime(0.0001, t + d);
            o.connect(g).connect(this.audioCtx.destination);
            o.start(t); o.stop(t + d + 0.02);
            t += d + 0.02;
        });
    }

    // -------------------------------------------------------- hands-free mic loop
    ensureListening() {
        const a = this.app;
        if (!this.active || this.paused || this.micDenied) return;
        if (this.speaking || a.isListening || a.isProcessing || !a.recognition) return;
        if (this.failStreak >= 5) {
            this.failStreak = 0;
            this.paused = true;
            this.say('I stopped listening because I did not hear anything. Press the space bar or Alt P to resume, or type your command.', { noResume: true });
            return;
        }
        const firstTry = this.failStreak === 0;   // beep once after a reply, not on every idle restart
        this.failStreak++;                        // reset whenever speech is recognised
        if (firstTry) this.earcon('listen');
        setTimeout(() => { if (this.active && !this.speaking && !this.paused) a.startListening(); }, firstTry ? 150 : 0);
    }

    // ------------------------------------------------------ command interception
    normalizeRefs(t) {
        const words = { one: 1, two: 2, three: 3, four: 4, five: 5, six: 6, seven: 7, eight: 8, nine: 9, ten: 10 };
        const letters = { bee: 'b', be: 'b', see: 'c', sea: 'c', dee: 'd', gee: 'g', eff: 'f', ay: 'a' };
        t = t.replace(/\b(bee|be|see|sea|dee|gee|eff)\s*(\d{1,3})\b/gi, (m, l, n) => letters[l.toLowerCase()] + n);
        t = t.replace(/\b(column|col)\s+(bee|be|see|sea|dee|gee|eff|ay)\b/gi, (m, w, l) => w + ' ' + letters[l.toLowerCase()]);
        const guard = ['add', 'make', 'create', 'insert', 'new', 'write', 'put', 'is'];
        return t.replace(/\b([a-l])\s+(\d{1,3}|one|two|three|four|five|six|seven|eight|nine|ten)\b/gi,
            (m, l, n, off, str) => {
                if (l.toLowerCase() === 'a') {                     // the article "a": "add a 5"
                    const before = str.slice(0, off).trim().split(' ').pop().toLowerCase();
                    if (guard.includes(before)) return m;
                }
                const num = /^\d+$/.test(n) ? n : words[n.toLowerCase()];
                return l + num;
            });
    }

    /**
     * Called first thing in processCommand.
     * Returns { handled: true } when we answered locally, or { command } to continue.
     */
    beforeCommand(raw) {
        const heard = raw.trim();
        const c = heard.toLowerCase().replace(/[.,!?]+$/g, '').replace(/\s+/g, ' ');
        this.prevHeard = this.lastHeard;          // for "what did you hear"
        this.lastHeard = heard;

        // 1. a pending yes/no confirmation takes priority
        if (this.pendingConfirm) {
            const pending = this.pendingConfirm;
            this.pendingConfirm = null;
            if (/^(yes|yeah|yep|yup|confirm|confirmed|ok|okay|do it|go ahead|sure|affirmative)$/.test(c)) {
                this.confirmedCmd = pending;
                setTimeout(() => this.app.processCommand(pending), 0);
                return { handled: true };
            }
            if (/^(no|nope|cancel|stop|never mind|nevermind|don'?t|negative)$/.test(c)) {
                this.say('Cancelled. Nothing was changed.');
                return { handled: true };
            }
            // anything else: drop the pending command and treat this as a new one
        }

        if (!this.active) return { command: heard };

        // 2. commands about the assistant itself
        const local = this.localCommand(c);
        if (local) { if (!/^what did (you hear|i say)/.test(c)) this.lastHeard = this.prevHeard; return { handled: true }; }

        // 3. speech-recognition fix-ups, then confirm destructive actions
        const fixed = this.normalizeRefs(heard);
        return { command: fixed };
    }

    localCommand(c) {
        const app = this.app;
        let m;
        if (/^(stop|be quiet|quiet|silence|stop talking|shut up|enough|hush)$/.test(c)) {
            this.stopSpeaking(); return true;
        }
        if (/^(repeat|repeat that|say that again|say again|again|what did you say)$/.test(c)) {
            this.repeat(); return true;
        }
        if (/^(what did you hear|what did i say|what did you hear me say)$/.test(c)) {
            this.say(this.prevHeard ? `You said: ${this.prevHeard}` : 'I have not heard a command yet.');
            return true;
        }
        if (/^(more help|next help|help more|next page)$/.test(c)) { this.help(false); return true; }
        if (/^(help|voice help|what can i say|what can you do|list commands|commands|how do i use this)$/.test(c)) {
            this.help(true); return true;
        }
        if (/^(speak|talk|read) (faster|quicker)$|^faster$/.test(c)) {
            this.rate = Math.min(2, this.rate + 0.25); this.saveRate();
            this.say(`Speaking faster. Speed ${this.rate.toFixed(2)}.`); return true;
        }
        if (/^(speak|talk|read) slower$|^slower$/.test(c)) {
            this.rate = Math.max(0.5, this.rate - 0.25); this.saveRate();
            this.say(`Speaking slower. Speed ${this.rate.toFixed(2)}.`); return true;
        }
        if (/^(normal speed|reset speed|speak normally)$/.test(c)) {
            this.rate = 1; this.saveRate(); this.say('Normal speed.'); return true;
        }
        if (/^(pause|stop|mute) listening$|^(go to sleep|sleep|pause)$/.test(c)) {
            this.paused = true;
            this.say('Listening paused. Press the space bar or Alt P to resume.', { noResume: true });
            return true;
        }
        if (/^(turn off|exit|disable|leave|quit|close) (the )?(voice( first)?( mode)?|accessibility( mode)?|assistant)$|^goodbye$/.test(c)) {
            this.deactivate(); return true;
        }
        if (/^(use|switch to) (my |the )?screen reader( mode)?$|^screen reader mode$/.test(c)) {
            this.ttsEnabled = false;
            try { localStorage.setItem('a11y_tts', '0'); } catch (e) {}
            this.stopSpeaking();
            this.announce('Screen reader mode on. I will stop speaking and your screen reader will read results.');
            return true;
        }
        if (/^(use|switch to) (the )?(built.?in |your )?voice$/.test(c)) {
            this.ttsEnabled = true;
            try { localStorage.setItem('a11y_tts', '1'); } catch (e) {}
            this.say('Built-in voice on.'); return true;
        }
        if (/^(download|download (the )?(file|workbook|excel|spreadsheet)|save and download)$/.test(c)) {
            app.downloadFile();
            this.say('Downloading your workbook. Check your downloads folder.');
            return true;
        }
        if (/^(upload|open|choose|browse)( a| the| my)?( file| workbook| excel| spreadsheet)?$/.test(c) && /upload|file|workbook|excel|spreadsheet|choose|browse/.test(c)) {
            this.say('Press Alt and U to choose a file from your computer. I will read a summary when it loads.', { noResume: true });
            return true;
        }
        return false;
    }

    saveRate() { try { localStorage.setItem('a11y_rate', String(this.rate)); } catch (e) {} }

    // ------------------------------------------------------------ result hooks
    onResult(command, data) {
        this.decorateTable();
        let text = (data && data.message) || 'Done.';
        const ok = !!(data && data.success);

        if (data && data.action === 'unknown') {
            text = "Sorry, I didn't understand that. Try read all, describe sheet, or say help.";
        } else if (!ok) {
            text = 'Sorry, that did not work. ' + text;
        } else if (data && data.action && data.action.startsWith('chart_')) {
            text += '. Say describe chart to hear the summary again.';
        }
        this.earcon(ok ? 'done' : 'error');
        this.say(text, { interrupt: true, alert: !ok });
    }

    onError() {
        this.earcon('error');
        this.say('Sorry, something went wrong reaching the server. Please try again.', { interrupt: true, alert: true });
    }

    onUpload(data) {
        this.decorateTable();
        if (data && data.success) {
            this.say(`${data.message}. Say describe sheet for an overview.`, { interrupt: true });
            this.earcon('done');
        } else {
            this.say(`Upload failed. ${(data && data.message) || 'Please try another file.'}`, { interrupt: true, alert: true });
            this.earcon('error');
        }
    }
}

window.AccessibleVoice = AccessibleVoice;
