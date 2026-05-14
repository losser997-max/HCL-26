// ── Team name setup state ─────────────────────────────────────────────────────
// teamsNamed = true once all 6 names have been confirmed and frozen.
let teamsNamed  = JSON.parse(localStorage.getItem('auctionTeamsNamed') || 'false');
let setupStep   = 0;   // 0-5, which team we're currently naming
const TEAM_COUNT = 6;

const defaultTeams = [
    { id: 1, name: 'Team 1', credits: 150, roster: [] },
    { id: 2, name: 'Team 2', credits: 150, roster: [] },
    { id: 3, name: 'Team 3', credits: 150, roster: [] },
    { id: 4, name: 'Team 4', credits: 150, roster: [] },
    { id: 5, name: 'Team 5', credits: 150, roster: [] },
    { id: 6, name: 'Team 6', credits: 150, roster: [] }
];

let players      = JSON.parse(localStorage.getItem('auctionPlayers'))  || [];
let historyLog   = JSON.parse(localStorage.getItem('auctionHistory'))  || [];
let teams        = JSON.parse(localStorage.getItem('auctionTeams'))    || JSON.parse(JSON.stringify(defaultTeams));
let unsoldPool   = JSON.parse(localStorage.getItem('auctionUnsold'))   || [];
let undoStack    = JSON.parse(localStorage.getItem('auctionUndo'))     || [];

// ── Boot: show setup modal or go straight to dashboard ────────────────────────
if (!teamsNamed) {
    showSetupModal();
} else {
    closeSetupModal();
    updateUI();
}

// ── Setup Modal Logic ─────────────────────────────────────────────────────────

function showSetupModal() {
    const overlay = document.getElementById('setupOverlay');
    overlay.style.display = 'flex';
    setupStep = 0;
    renderSetupStep();
    // Auto-focus the input after the CSS animation settles
    setTimeout(() => document.getElementById('setupInput').focus(), 400);
}

function closeSetupModal() {
    const overlay = document.getElementById('setupOverlay');
    if (overlay) {
        overlay.classList.add('setup-overlay--exit');
        setTimeout(() => { overlay.style.display = 'none'; }, 500);
    }
}

function renderSetupStep() {
    const input      = document.getElementById('setupInput');
    const label      = document.getElementById('setupStepLabel');
    const heading    = document.getElementById('setupHeading');
    const nextBtn    = document.getElementById('setupNextBtn');
    const progressBar= document.getElementById('setupProgressBar');
    const entered    = document.getElementById('setupEntered');

    label.textContent   = `TEAM ${setupStep + 1} OF ${TEAM_COUNT}`;
    heading.textContent = `Enter name for Team ${setupStep + 1}`;
    nextBtn.textContent = setupStep < TEAM_COUNT - 1 ? 'NEXT TEAM →' : 'START AUCTION 🏏';

    // Progress bar
    progressBar.style.width = `${((setupStep) / TEAM_COUNT) * 100}%`;

    // Show names already entered
    entered.innerHTML = teams
        .slice(0, setupStep)
        .map((t, i) => `<div class="setup-entered-item">
            <span class="setup-entered-num">${i + 1}</span>
            <span class="setup-entered-name">${t.name}</span>
            <span class="setup-entered-check">✓</span>
        </div>`)
        .join('');

    // Clear + animate input
    input.value = '';
    input.classList.remove('setup-input--flash');
    void input.offsetWidth; // reflow
    input.classList.add('setup-input--flash');
    input.focus();
}

function nextTeamName() {
    const input = document.getElementById('setupInput');
    const raw   = input.value.trim();

    if (!raw) {
        // Shake the input to signal it's required
        input.classList.add('setup-input--error');
        setTimeout(() => input.classList.remove('setup-input--error'), 600);
        return;
    }

    // Save name into teams array
    teams[setupStep].name = raw;

    setupStep++;

    if (setupStep < TEAM_COUNT) {
        renderSetupStep();
    } else {
        // All 6 collected — finish
        progressBar_fill();
        teamsNamed = true;
        localStorage.setItem('auctionTeamsNamed', 'true');
        saveData();
        closeSetupModal();
        updateUI();
    }
}

function progressBar_fill() {
    const bar = document.getElementById('setupProgressBar');
    if (bar) bar.style.width = '100%';
}

// ── Helpers ───────────────────────────────────────────────────────────────────

function getRoleColorClass(role) {
    if (!role) return 'role-default';
    const r = role.toLowerCase();
    if (r.includes('bat'))                     return 'role-batsman';
    if (r.includes('bowl'))                    return 'role-bowler';
    if (r.includes('all') || r.includes('ar')) return 'role-allrounder';
    if (r.includes('wk') || r.includes('keep'))return 'role-wicketkeeper';
    return 'role-default';
}

function calculateMaxBid(team) {
    const neededPlayers   = Math.max(0, 15 - team.roster.length);
    const neededAfterCurrent = Math.max(0, neededPlayers - 1);
    return team.credits - (neededAfterCurrent * 2);
}

// ── Undo helpers ──────────────────────────────────────────────────────────────

/** Save a full snapshot before any destructive action so we can restore it. */
function pushUndoSnapshot() {
    const snapshot = {
        players:    JSON.parse(JSON.stringify(players)),
        historyLog: JSON.parse(JSON.stringify(historyLog)),
        teams:      JSON.parse(JSON.stringify(teams)),
        unsoldPool: JSON.parse(JSON.stringify(unsoldPool))
    };
    undoStack.push(snapshot);
    // Keep stack bounded to last 50 actions
    if (undoStack.length > 50) undoStack.shift();
    localStorage.setItem('auctionUndo', JSON.stringify(undoStack));
}

function undoLastAction() {
    if (undoStack.length === 0) return alert("Nothing to undo!");
    const snapshot = undoStack.pop();
    players    = snapshot.players;
    historyLog = snapshot.historyLog;
    teams      = snapshot.teams;
    unsoldPool = snapshot.unsoldPool;
    localStorage.setItem('auctionUndo', JSON.stringify(undoStack));
    saveData();
    updateUI();
}

// ── Load & Randomise ──────────────────────────────────────────────────────────

function loadExcel() {
    const fileInput = document.getElementById('fileInput');
    const file = fileInput.files[0];
    if (!file) return alert("Please select an Excel file first.");

    if (players.length > 0 || historyLog.length > 0) {
        if (!confirm("Are you sure you want to load a new list? This will replace the current player queue.")) return;
    }

    const reader = new FileReader();
    reader.onload = function(e) {
        const data     = new Uint8Array(e.target.result);
        const workbook = XLSX.read(data, { type: 'array' });
        const sheet    = workbook.Sheets[workbook.SheetNames[0]];
        let sheetData  = XLSX.utils.sheet_to_json(sheet);

        // Fisher-Yates shuffle
        for (let i = sheetData.length - 1; i > 0; i--) {
            const j = Math.floor(Math.random() * (i + 1));
            [sheetData[i], sheetData[j]] = [sheetData[j], sheetData[i]];
        }

        players    = sheetData;
        unsoldPool = [];           // clear unsold pool on fresh load
        undoStack  = [];
        saveData();
        updateUI();
        alert(`Successfully loaded and randomised ${players.length} players!`);
    };
    reader.readAsArrayBuffer(file);
}

// ── Team name ─────────────────────────────────────────────────────────────────

function updateTeamName(teamId, newName) {
    const team = teams.find(t => t.id === teamId);
    if (team && newName.trim() !== '') {
        team.name = newName.trim();
        saveData();
        updateUI();
    }
}

// ── Core auction actions ──────────────────────────────────────────────────────

function sellPlayer() {
    if (players.length === 0) return alert("No players left in the pool!");

    const teamId = parseInt(document.getElementById('teamSelect').value);
    const amount = parseInt(document.getElementById('bidAmount').value);
    const team   = teams.find(t => t.id === teamId);
    const maxBid = calculateMaxBid(team);

    if (amount > maxBid) {
        return alert(
            `TRANSACTION BLOCKED!\n\n${team.name} has ${team.credits} Cr left.\n` +
            `They must reserve at least ${team.credits - maxBid} Cr to fill their 15-player squad.\n\n` +
            `MAXIMUM ALLOWED BID: ${maxBid} Cr.`
        );
    }

    pushUndoSnapshot();

    const soldPlayer      = players.shift();
    soldPlayer.Sold_Price = amount;
    soldPlayer.Team       = team.name;

    team.credits -= amount;
    team.roster.push(soldPlayer);

    historyLog.unshift({
        player: soldPlayer,
        name:   soldPlayer.Name || soldPlayer.name || 'Unknown',
        status: 'SOLD',
        detail: `${team.name} (${amount} Cr)`
    });

    document.getElementById('bidAmount').value = 2;
    saveData();
    updateUI();
}

function passPlayer() {
    if (players.length === 0) return alert("No players left in the pool!");

    pushUndoSnapshot();

    const passedPlayer = players.shift();

    // ← NEW: keep a copy in the unsold holding pool
    unsoldPool.push(passedPlayer);

    historyLog.unshift({
        player: passedPlayer,
        name:   passedPlayer.Name || passedPlayer.name || 'Unknown',
        status: 'UNSOLD',
        detail: 'Passed'
    });

    document.getElementById('bidAmount').value = 2;
    saveData();
    updateUI();
}

// ── NEW: Re-auction unsold players ────────────────────────────────────────────

/**
 * Called when the main queue is empty.  Moves all unsold players back into
 * the active queue in a freshly-shuffled order so they can be bid on again.
 */
function reAuctionUnsold() {
    if (unsoldPool.length === 0) return alert("No unsold players to re-auction.");

    if (!confirm(`Re-auction all ${unsoldPool.length} unsold player(s)? They will be shuffled back into the queue.`)) return;

    pushUndoSnapshot();

    // Shuffle the unsold pool before inserting
    for (let i = unsoldPool.length - 1; i > 0; i--) {
        const j = Math.floor(Math.random() * (i + 1));
        [unsoldPool[i], unsoldPool[j]] = [unsoldPool[j], unsoldPool[i]];
    }

    // Remove corresponding UNSOLD entries from history so they don't appear twice
    const unsoldNames = new Set(unsoldPool.map(p => p.Name || p.name));
    historyLog = historyLog.filter(h => !(h.status === 'UNSOLD' && unsoldNames.has(h.name)));

    players    = [...unsoldPool];
    unsoldPool = [];

    saveData();
    updateUI();
}

// ── UI render ─────────────────────────────────────────────────────────────────

function updateUI() {
    const board = document.getElementById('auctionBoard');

    // Team dropdown
    const teamSelect = document.getElementById('teamSelect');
    const currentVal = teamSelect.value;
    teamSelect.innerHTML = teams.map(t => `<option value="${t.id}">${t.name}</option>`).join('');
    if (currentVal && teams.find(t => t.id == currentVal)) teamSelect.value = currentVal;

    // Active player
    if (players.length > 0) {
        const p = players[0];
        document.getElementById('dispName').innerText    = p.Name || p.name || 'Unknown Player';
        document.getElementById('dispRole').innerText    = p.Role || p.role || 'Role N/A';
        document.getElementById('dispRemaining').innerText = players.length;

        // ← CHANGED: show Group instead of Achievement
        const groupText = p.Group || p.group || '—';
        document.getElementById('dispGroup').innerText   = groupText;

        board.style.display = 'flex';
    } else {
        board.style.display = 'none';
    }

    // Undo button state
    const undoBtn = document.getElementById('undoBtn');
    if (undoBtn) undoBtn.disabled = undoStack.length === 0;

    // Re-auction button: show only when main queue is empty but unsold pool has players
    const reAuctionBtn = document.getElementById('reAuctionBtn');
    if (reAuctionBtn) {
        reAuctionBtn.style.display = (players.length === 0 && unsoldPool.length > 0) ? 'flex' : 'none';
        reAuctionBtn.innerText = `♻ Re-Auction Unsold (${unsoldPool.length})`;
    }

    // Unsold pool count badge
    const unsoldBadge = document.getElementById('unsoldCount');
    if (unsoldBadge) unsoldBadge.textContent = unsoldPool.length;

    // Teams grid — names are FROZEN (set during setup), shown as plain text
    const gridDiv = document.getElementById('teamsGrid');
    gridDiv.innerHTML = '';
    teams.forEach(team => {
        gridDiv.innerHTML += `
            <div class="team-card">
                <div class="team-name-frozen">${team.name}</div>
                <div class="credits">${team.credits}</div>
                <div class="squad-size">${team.roster.length} / 15 Players</div>
                <div class="max-bid">Max Bid: ${calculateMaxBid(team)} Cr</div>
                <ul>
                    ${team.roster.map(p => `
                        <li>
                            <div class="player-meta">
                                <strong>${p.Name || p.name}</strong>
                                <small class="${getRoleColorClass(p.Role || p.role)}">${p.Role || p.role}</small>
                            </div>
                            <span class="player-price">${p.Sold_Price}</span>
                        </li>
                    `).join('')}
                </ul>
            </div>`;
    });

    // History sidebar
    const historyList = document.getElementById('historyList');
    historyList.innerHTML = historyLog.map(h => `
        <li class="${h.status === 'SOLD' ? 'status-sold' : 'status-unsold'}">
            <strong>${h.name}</strong>
            <span>${h.status === 'SOLD' ? `Sold → ${h.detail}` : 'UNSOLD'}</span>
        </li>`).join('');

    const logCount = document.getElementById('logCount');
    if (logCount) logCount.textContent = historyLog.length;
}

// ── Export ────────────────────────────────────────────────────────────────────

function downloadResults() {
    if (historyLog.length === 0 && teams.every(t => t.roster.length === 0)) {
        return alert("No data to export.");
    }

    let exportData = [["Team Name / Status", "Player Name", "Role", "Group", "Sold Price (Cr)"]];

    teams.forEach(team => {
        exportData.push([team.name.toUpperCase(), "", "", "", ""]);
        team.roster.forEach(p => {
            const groupText = p.Group || p.group || 'N/A';
            exportData.push(["", p.Name || p.name || 'Unknown', p.Role || p.role || 'N/A', groupText, p.Sold_Price]);
        });
        exportData.push([]);
    });

    exportData.push(["UNSOLD PLAYERS", "", "", "", ""]);
    historyLog.forEach(item => {
        if (item.status === 'UNSOLD') {
            const p = item.player;
            const groupText = p.Group || p.group || 'N/A';
            exportData.push(["", p.Name || p.name || 'Unknown', p.Role || p.role || 'N/A', groupText, "0"]);
        }
    });

    const worksheet = XLSX.utils.aoa_to_sheet(exportData);
    const workbook  = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(workbook, worksheet, "HCL 2026 Results");
    XLSX.writeFile(workbook, "HCL_2026_Auction_Results.xlsx");
}

// ── Persistence ───────────────────────────────────────────────────────────────

function saveData() {
    localStorage.setItem('auctionPlayers',  JSON.stringify(players));
    localStorage.setItem('auctionHistory',  JSON.stringify(historyLog));
    localStorage.setItem('auctionTeams',    JSON.stringify(teams));
    localStorage.setItem('auctionUnsold',   JSON.stringify(unsoldPool));
    // undoStack is saved inside pushUndoSnapshot / undoLastAction directly
}

// ── Reset ─────────────────────────────────────────────────────────────────────

function resetAuction() {
    if (confirm("WARNING: Are you absolutely sure? This will wipe all current auction data and reset everything to zero.")) {
        localStorage.clear();
        players    = [];
        historyLog = [];
        teams      = JSON.parse(JSON.stringify(defaultTeams));
        unsoldPool = [];
        undoStack  = [];
        teamsNamed = false;
        setupStep  = 0;
        updateUI();
        showSetupModal();
    }
}
