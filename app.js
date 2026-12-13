(() => {
  const STORAGE_KEY = 'reel-time-screenings-v1';
  const WATCHLIST_KEY = 'reel-time-watchlist-v1';
  const SYNC_URL_KEY = 'reel-time-apps-script-url-v1';
  const SYNC_TOKEN_KEY = 'reel-time-apps-script-token-v1';
  const SYNC_DELETIONS_KEY = 'reel-time-sync-deletions-v1';
  const PREFS_KEY = 'reel-time-prefs-v2';
  const DATE_RE = /^\d{4}-\d{2}-\d{2}$/;
  const $ = (selector) => document.querySelector(selector);
  const dialog = $('#movie-dialog');
  const form = $('#movie-form');
  const list = $('#movie-list');
  let movies = loadMovies();
  let watchlist = loadWatchlist();
  let activeFilter = 'all';
  let selectedWatchedYear = '';
  let dialogMode = 'screening';
  let selectedRating = 0;
  let toastTimer;
  let searchTimer;
  let syncTimer;
  let selectedTMDBMovie = null;
  let selectedTMDBMovies = [];
  let editingId = null;
  let returnKey = null;
  let insightsYear = '';
  let currentView = 'journal';
  let prefs = loadPrefs();
  let syncDeletions = loadSyncDeletions();

  function loadSyncDeletions() {
    try {
      const value = JSON.parse(localStorage.getItem(SYNC_DELETIONS_KEY) || '{}');
      return { movies: Array.isArray(value.movies) ? value.movies : [], watchlist: Array.isArray(value.watchlist) ? value.watchlist : [] };
    } catch { return { movies: [], watchlist: [] }; }
  }
  function saveSyncDeletions() { localStorage.setItem(SYNC_DELETIONS_KEY, JSON.stringify(syncDeletions)); }
  function rememberSyncDeletion(type, key) {
    const list = syncDeletions[type];
    if (!list.includes(String(key))) { list.push(String(key)); saveSyncDeletions(); }
  }
  function forgetSyncDeletion(type, key) {
    syncDeletions[type] = syncDeletions[type].filter((item) => item !== String(key));
    saveSyncDeletions();
  }

  function loadMovies() {
    try {
      const value = JSON.parse(localStorage.getItem(STORAGE_KEY) || '[]');
      return Array.isArray(value) ? value.filter((movie) => movie && movie.id && movie.title).map(normalizeMovie) : [];
    } catch { return []; }
  }
  function loadWatchlist() {
    try {
      const value = JSON.parse(localStorage.getItem(WATCHLIST_KEY) || '[]');
      return Array.isArray(value) ? value.filter((movie) => movie && movie.id && movie.title).map(normalizeWatch) : [];
    } catch { return []; }
  }
  function saveMovies() {
    try { localStorage.setItem(STORAGE_KEY, JSON.stringify(movies)); scheduleAutoSync(); }
    catch { showToast('Could not save. Your browser storage may be full.'); }
  }
  function saveWatchlist() {
    try { localStorage.setItem(WATCHLIST_KEY, JSON.stringify(watchlist)); scheduleAutoSync(); }
    catch { showToast('Could not save your watchlist. Browser storage may be full.'); }
  }
  function escapeHTML(value = '') {
    return String(value).replace(/[&<>"']/g, (char) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' })[char]);
  }
  function dateFromInput(value) { return new Date(`${value}T12:00:00`); }
  function formatDate(value, yearOnly = '') {
    if (!value) return yearOnly || 'N/A';
    return new Intl.DateTimeFormat(undefined, { month: 'short', day: 'numeric', year: 'numeric' }).format(dateFromInput(value));
  }
  function localISODate(date = new Date()) {
    return `${date.getFullYear()}-${String(date.getMonth() + 1).padStart(2, '0')}-${String(date.getDate()).padStart(2, '0')}`;
  }
  function movieKey(movie) {
    return String(movie.tmdbId || `${movie.title.toLocaleLowerCase()}-${(movie.releaseDate || '').slice(0, 4)}`);
  }
  function getWatchedYear(movie) {
    const year = movie.date ? movie.date.slice(0, 4) : String(movie.watchedYear || '');
    return /^\d{4}$/.test(year) ? year : '';
  }
  function watchSortDate(movie) {
    return movie.date || (movie.watchedYear ? `${movie.watchedYear}-01-01` : '');
  }
  function getTMDBCredential() {
    return localStorage.getItem('reel-time-tmdb-key') || '';
  }
  function getSyncSettings() {
    return { url: localStorage.getItem(SYNC_URL_KEY) || '', token: localStorage.getItem(SYNC_TOKEN_KEY) || '' };
  }
  function setSyncStatus(message, state = '') {
    const status = $('#sync-status');
    if (!status) return;
    status.textContent = message; status.dataset.state = state;
  }
  function scheduleAutoSync() {
    const settings = getSyncSettings();
    if (!settings.url || !settings.token) return;
    clearTimeout(syncTimer);
    syncTimer = setTimeout(() => syncHistory(false), 700);
  }
  function readSheetSnapshot(settings) {
    return new Promise((resolve, reject) => {
      const callback = `movieTimeSync_${Date.now()}_${Math.random().toString(36).slice(2)}`;
      const script = document.createElement('script');
      let settled = false;
      const finish = (error, snapshot) => {
        if (settled) return;
        settled = true; clearTimeout(timeout); script.remove(); delete window[callback];
        if (error) reject(error); else resolve(snapshot);
      };
      const timeout = setTimeout(() => finish(new Error('Could not read the sheet. Update and redeploy Code.gs, then check the Web App URL and sync token.')), 15000);
      window[callback] = (snapshot) => {
        if (!snapshot || !snapshot.ok) return finish(new Error(snapshot?.error || 'The sheet could not be read.'));
        finish(null, snapshot);
      };
      script.onerror = () => finish(new Error('Could not reach the Sheets receiver. Check the deployed Web App URL and access setting.'));
      const url = new URL(settings.url);
      url.searchParams.set('action', 'snapshot');
      url.searchParams.set('token', settings.token);
      url.searchParams.set('callback', callback);
      script.src = url.toString();
      document.head.appendChild(script);
    });
  }
  function mergeByKey(sheetItems, localItems, keyFor) {
    const merged = new Map();
    [...sheetItems, ...localItems].forEach((item) => merged.set(keyFor(item), item));
    return [...merged.values()];
  }
  async function syncHistory(manual = true) {
    const settings = getSyncSettings();
    if (!settings.url || !settings.token) {
      setSyncStatus('Add the Web App URL and sync token to enable sync.', 'error');
      if (manual) showToast('Add the Apps Script URL and token in Settings first.');
      return;
    }
    setSyncStatus('Reading your existing sheet data…', 'pending');
    try {
      const snapshot = await readSheetSnapshot(settings);
      const sheetMovies = (snapshot.movies || []).filter((movie) => !syncDeletions.movies.includes(String(movie.id)));
      const sheetWatchlist = (snapshot.watchlist || []).filter((movie) => !syncDeletions.watchlist.includes(String(movie.tmdbId || movie.id)));
      movies = mergeByKey(sheetMovies, movies, (movie) => String(movie.id || `${movie.tmdbId}-${movie.date}-${movie.watchedYear}`)).map(normalizeMovie);
      watchlist = mergeByKey(sheetWatchlist, watchlist, (movie) => String(movie.tmdbId || movie.id)).map(normalizeWatch);
      localStorage.setItem(STORAGE_KEY, JSON.stringify(movies));
      localStorage.setItem(WATCHLIST_KEY, JSON.stringify(watchlist));
      render();
      setSyncStatus('Sending merged history to Google Sheets…', 'pending');
      await fetch(settings.url, {
        method: 'POST', mode: 'no-cors', headers: { 'Content-Type': 'text/plain' },
        body: JSON.stringify({ token: settings.token, movies, watchlist, deletedMovieIds: syncDeletions.movies, deletedWatchlistIds: syncDeletions.watchlist, syncedAt: new Date().toISOString() })
      });
      setSyncStatus('Verifying the rows written to Google Sheets…', 'pending');
      const verified = await readSheetSnapshot(settings);
      const verifiedMovieIds = new Set((verified.movies || []).map((movie) => String(movie.id)));
      const verifiedWatchIds = new Set((verified.watchlist || []).map((movie) => String(movie.tmdbId || movie.id)));
      if (verifiedMovieIds.size !== movies.length || movies.some((movie) => !verifiedMovieIds.has(String(movie.id))) ||
          verifiedWatchIds.size !== watchlist.length || watchlist.some((movie) => !verifiedWatchIds.has(String(movie.tmdbId || movie.id)))) {
        throw new Error('Google Sheets did not confirm all rows. Check Apps Script → Executions for the write error.');
      }
      syncDeletions = { movies: [], watchlist: [] }; saveSyncDeletions();
      setSyncStatus(`Sync sent: ${movies.length} screenings and ${watchlist.length} watchlist films.`, 'success');
      if (manual) showToast('Sheet history loaded and verified.');
    } catch (error) {
      setSyncStatus(error.message || 'Could not sync. Check the Web App URL and token.', 'error');
      if (manual) showToast(error.message || 'Could not sync with Google Sheets.');
    }
  }
  function render() {
    const currentYear = new Date().getFullYear();
    const uniqueMovies = new Map(movies.map((movie) => [movieKey(movie), movie]));
    const total = uniqueMovies.size;
    const groupedMovies = new Map();
    movies.forEach((movie) => {
      const key = movieKey(movie);
      const current = groupedMovies.get(key);
      const visits = Math.max(1, Number(movie.timesWatched) || 1);
      if (!current) groupedMovies.set(key, { ...movie, timesWatched: visits, favorite: !!movie.favorite, spent: Number(movie.price) || 0 });
      else {
        current.timesWatched += visits;
        current.favorite = current.favorite || !!movie.favorite; current.spent += Number(movie.price) || 0;
        if (watchSortDate(movie) && (!watchSortDate(current) || watchSortDate(movie) > watchSortDate(current))) {
          current.date = movie.date; current.watchedYear = movie.watchedYear; current.cinema = movie.cinema; current.format = movie.format; current.note = movie.note;
        }
        if (Number(movie.rating) > 0) current.rating = movie.rating;
      }
    });
    const yearCounts = {};
    movies.filter((movie) => getWatchedYear(movie)).forEach((movie) => {
      const year = getWatchedYear(movie);
      yearCounts[year] ||= { titles: new Set(), visits: 0 };
      yearCounts[year].titles.add(movieKey(movie));
      yearCounts[year].visits += Math.max(1, Number(movie.timesWatched) || 1);
    });
    const busiestMoviesYear = Object.entries(yearCounts).sort((a, b) => b[1].titles.size - a[1].titles.size || b[0].localeCompare(a[0]))[0];
    const busiestVisitsYear = Object.entries(yearCounts).sort((a, b) => b[1].visits - a[1].visits || b[0].localeCompare(a[0]))[0];
    const totalVisits = movies.reduce((sum, movie) => sum + Math.max(1, Number(movie.timesWatched) || 1), 0);
    $('#total-stat').textContent = total;
    $('#year-stat').textContent = busiestMoviesYear ? busiestMoviesYear[1].titles.size : '0';
    $('#year-label').textContent = busiestMoviesYear ? busiestMoviesYear[0] : 'ADD WATCH YEAR';
    $('#year-visits-stat').textContent = busiestVisitsYear ? busiestVisitsYear[1].visits : '0';
    $('#year-visits-label').textContent = busiestVisitsYear ? busiestVisitsYear[0] : 'ADD WATCH YEAR';
    $('#analysis-movies-year').textContent = busiestMoviesYear ? `${busiestMoviesYear[1].titles.size} · ${busiestMoviesYear[0]}` : 'No watch years yet';
    $('#analysis-visits-year').textContent = busiestVisitsYear ? `${busiestVisitsYear[1].visits} · ${busiestVisitsYear[0]}` : 'No watch years yet';
    $('#year-filter-notice').hidden = !selectedWatchedYear;
    if (selectedWatchedYear) $('#year-filter-notice').textContent = `Showing movies watched in ${selectedWatchedYear}  × Clear year filter`;
    renderYearChart(yearCounts);
    $('#times-stat').textContent = totalVisits;
    $('#hours-stat').textContent = `${totalVisits * 2}h`;
    $('#side-count').textContent = total;
    $('#all-count').textContent = total;
    $('#watch-count').textContent = watchlist.length;
    $('#collection-total').textContent = `${total} ${total === 1 ? 'movie' : 'movies'}`;

    const query = $('#search').value.trim().toLocaleLowerCase();
    let visible = Array.from(groupedMovies.values()).filter((movie) => {
      const matchesQuery = `${movie.title} ${movie.cinema || ''} ${movie.format || ''} ${movie.note || ''}`.toLocaleLowerCase().includes(query);
      const matchesFilter = activeFilter === 'all' || (activeFilter === 'this-year' && Number((movie.releaseDate || '').slice(0, 4)) === currentYear) || (activeFilter === 'rated' && Number(movie.rating) > 0) || (activeFilter === 'unrated' && !(Number(movie.rating) > 0)) || (activeFilter === 'favorites' && movie.favorite);
      const matchesYear = !selectedWatchedYear || movies.some((record) => movieKey(record) === movieKey(movie) && getWatchedYear(record) === selectedWatchedYear);
      return matchesQuery && matchesFilter && matchesYear;
    });
    if (selectedWatchedYear) visible = visible.map((movie) => {
      const yearRecords = movies.filter((record) => movieKey(record) === movieKey(movie) && getWatchedYear(record) === selectedWatchedYear);
      const latest = [...yearRecords].sort((a, b) => watchSortDate(b).localeCompare(watchSortDate(a)))[0];
      return { ...movie, date: latest?.date || '', watchedYear: latest?.watchedYear || selectedWatchedYear, timesWatched: yearRecords.reduce((sum, record) => sum + Math.max(1, Number(record.timesWatched) || 1), 0) };
    });
    const sort = $('#sort').value;
    visible.sort((a, b) => {
      if (sort === 'release-new') return (b.releaseDate || '').localeCompare(a.releaseDate || '') || (b.date || '').localeCompare(a.date || '');
      if (sort === 'release-old') return (a.releaseDate || '9999').localeCompare(b.releaseDate || '9999') || (b.date || '').localeCompare(a.date || '');
      if (sort === 'rating') return Number(b.rating || 0) - Number(a.rating || 0) || (b.date || '').localeCompare(a.date || '');
      if (sort === 'title') return a.title.localeCompare(b.title);
      if (sort === 'visits') return (Number(b.timesWatched) || 1) - (Number(a.timesWatched) || 1) || a.title.localeCompare(b.title);
      const watchedA = watchSortDate(a); const watchedB = watchSortDate(b);
      if (!watchedA) return watchedB ? 1 : 0;
      if (!watchedB) return -1;
      return sort === 'watched-old' ? watchedA.localeCompare(watchedB) : watchedB.localeCompare(watchedA);
    });
    list.innerHTML = visible.map((movie) => {
      const tone = Math.abs(hash(movie.title)) % 4 + 1;
      const rating = Number(movie.rating) || 0;
      const releaseYear = movie.releaseDate ? movie.releaseDate.slice(0, 4) : '—';
      const poster = movie.posterPath ? `<img src="https://image.tmdb.org/t/p/w500${escapeHTML(movie.posterPath)}" alt="">` : '';
      const times = Math.max(1, Number(movie.timesWatched) || 1);
      const key = escapeHTML(movieKey(movie));
      const spent = Number(movie.spent) > 0 ? ` · ${escapeHTML(formatMoney(movie.spent))}` : '';
      return `<article class="movie-card" data-open="${key}" tabindex="0"><div class="poster-wrap"><div class="poster p${tone}" aria-hidden="true">${poster || `<span class="poster-placeholder"><small>REEL TIME PRESENTS</small><strong>${escapeHTML(movie.title)}</strong><i>✦</i></span>`}</div><span class="watched-badge">SEEN ${escapeHTML(formatDate(movie.date, movie.watchedYear))}</span><button type="button" class="fav-button${movie.favorite ? ' on' : ''}" data-fav="${key}" aria-pressed="${!!movie.favorite}" aria-label="${movie.favorite ? 'Remove from' : 'Add to'} favorites: ${escapeHTML(movie.title)}">${movie.favorite ? '♥' : '♡'}</button><button type="button" class="delete-button" data-delete="${key}" aria-label="Remove ${escapeHTML(movie.title)}">×</button></div><div class="movie-body"><div class="movie-title">${escapeHTML(movie.title)}</div><div class="movie-year">${escapeHTML(releaseYear)} <span>·</span> ${escapeHTML(movie.format || 'Standard')}</div><div class="movie-bottom"><div class="movie-cinema">${escapeHTML(movie.cinema || 'Cinema not set')}<small class="viewings">${times} ${times === 1 ? 'theatre visit' : 'theatre visits'}${spent}</small></div><div class="stars" aria-label="${rating ? `${rating} out of 5 stars` : 'Not rated'}">${rating ? '★'.repeat(rating) + `<span class="empty-star">${'☆'.repeat(5 - rating)}</span>` : '<span class="empty-star">—</span>'}</div></div>${movie.note ? `<div class="movie-note">${escapeHTML(movie.note)}</div>` : ''}</div></article>`;
    }).join('');
    $('#empty-state').hidden = total > 0 || visible.length > 0;
    list.hidden = visible.length === 0;
    if (total > 0 && visible.length === 0) {
      $('#empty-state').hidden = false;
      $('.empty-state h3').textContent = 'No screenings found.';
      $('.empty-state p').textContent = selectedWatchedYear ? `No movies are logged for ${selectedWatchedYear}.` : 'Try another search or filter to find a movie.';
      $('#empty-add').hidden = true;
    } else {
      $('.empty-state h3').textContent = 'Your story starts here.';
      $('.empty-state p').innerHTML = 'Search for a movie you watched in a theatre<br>and save it to your collection.';
      $('#empty-add').hidden = false;
    }
    renderWatchlist();
    renderInsights();
  }
  function renderYearChart(yearCounts) {
    const svg = $('#year-chart');
    const empty = $('#chart-empty');
    const years = Object.keys(yearCounts).sort();
    if (!years.length) { svg.hidden = true; empty.hidden = false; svg.innerHTML = ''; return; }
    svg.hidden = false; empty.hidden = true;
    if (window.matchMedia('(max-width: 760px)').matches) {
      const width = Math.max(280, Math.min(420, ($('#year-chart').parentElement.clientWidth || window.innerWidth - 48) - 4));
      const left = 62; const right = 20; const top = 18; const rowHeight = 34; const bottom = 36;
      const height = top + years.length * rowHeight + bottom;
      const plotWidth = width - left - right;
      const maximum = Math.max(...years.map((year) => yearCounts[year].titles.size));
      const axisMaximum = Math.max(15, Math.ceil(maximum / 5) * 5);
      const parts = [`<title>Unique movies watched by year</title><desc>${years.map((year) => `${year}: ${yearCounts[year].titles.size} movies`).join('. ')}</desc><text class="chart-axis-title" x="13" y="${top + (years.length * rowHeight) / 2}" text-anchor="middle" transform="rotate(-90 13 ${top + (years.length * rowHeight) / 2})">Year</text><text class="chart-axis-title" x="${left + plotWidth / 2}" y="${height - 3}" text-anchor="middle">Number of movies</text>`];
      [5, 10, 15].forEach((tick) => {
        const x = left + tick / axisMaximum * plotWidth;
        parts.push(`<line class="chart-gridline" x1="${x}" y1="${top}" x2="${x}" y2="${height - bottom + 3}"></line><text class="chart-tick" x="${x}" y="${height - bottom + 17}" text-anchor="middle">${tick}</text>`);
      });
      const points = years.map((year, index) => ({
        year,
        count: yearCounts[year].titles.size,
        x: left + yearCounts[year].titles.size / axisMaximum * plotWidth,
        y: top + index * rowHeight + rowHeight / 2
      }));
      if (points.length > 1) parts.push(`<polyline class="chart-line" points="${points.map((point) => `${point.x},${point.y}`).join(' ')}"></polyline>`);
      points.forEach(({ year, count, x, y }) => {
        parts.push(`<g class="chart-year-target" data-chart-year="${year}" role="button" tabindex="0" aria-label="Show movies watched in ${year}"><text class="chart-tick chart-year-label" x="${left - 9}" y="${y + 4}" text-anchor="end">${year}</text><circle class="chart-point" cx="${x}" cy="${y}" r="5"><title>${year}: ${count} movies. Select to filter journal.</title></circle></g><text class="chart-value" x="${Math.min(width - right, x + 8)}" y="${y - 7}" text-anchor="start">${count}</text>`);
      });
      svg.setAttribute('viewBox', `0 0 ${width} ${height}`); svg.style.width = `${width}px`; svg.style.height = `${height}px`; svg.innerHTML = parts.join('');
      return;
    }
    const width = Math.max(680, years.length * 72); const height = 280; const left = 52; const right = 16; const top = 16; const bottom = 50;
    const plotWidth = width - left - right; const plotHeight = height - top - bottom;
    const maximum = Math.max(...years.map((year) => yearCounts[year].titles.size));
    const axisMaximum = Math.max(4, Math.ceil(maximum / 4) * 4); const tickStep = axisMaximum / 4;
    const parts = [`<title>Unique movies watched by year</title><desc>${years.map((year) => `${year}: ${yearCounts[year].titles.size} movies`).join('. ')}</desc><text class="chart-axis-title" x="14" y="${top + plotHeight / 2}" text-anchor="middle" transform="rotate(-90 14 ${top + plotHeight / 2})">Movies watched</text><text class="chart-axis-title" x="${left + plotWidth / 2}" y="${height - 3}" text-anchor="middle">Year</text>`];
    for (let tick = 0; tick <= axisMaximum; tick += tickStep) {
      const y = top + plotHeight - (tick / axisMaximum) * plotHeight;
      parts.push(`<line class="chart-gridline" x1="${left}" y1="${y}" x2="${width - right}" y2="${y}"></line><text class="chart-tick" x="${left - 10}" y="${y + 4}" text-anchor="end">${tick}</text>`);
    }
    const band = plotWidth / years.length;
    const points = years.map((year, index) => {
      const count = yearCounts[year].titles.size;
      const x = left + band * index + band / 2;
      const y = top + plotHeight - count / axisMaximum * plotHeight;
      return { year, count, x, y };
    });
    if (points.length > 1) parts.push(`<polyline class="chart-line" points="${points.map((point) => `${point.x},${point.y}`).join(' ')}"></polyline>`);
    points.forEach(({ year, count, x, y }) => {
      parts.push(`<text class="chart-value" x="${x}" y="${Math.max(top + 10, y - 10)}" text-anchor="middle">${count}</text><g class="chart-year-target" data-chart-year="${year}" role="button" tabindex="0" aria-label="Show movies watched in ${year}"><circle class="chart-point" cx="${x}" cy="${y}" r="5"><title>${year}: ${count} movies. Select to filter journal.</title></circle><text class="chart-year" x="${x}" y="${height - 22}" text-anchor="middle">${year}</text></g>`);
    });
    svg.setAttribute('viewBox', `0 0 ${width} ${height}`); svg.style.width = `${width}px`; svg.innerHTML = parts.join('');
  }
  function filterToYear(year) {
    if (!year) { showToast('Add a watched date or year to build your yearly stats.'); return; }
    selectedWatchedYear = year; activeFilter = 'all';
    document.querySelectorAll('.filter').forEach((button) => button.classList.toggle('active', button.dataset.filter === 'all'));
    render(); $('#movie-list').scrollIntoView({ behavior: 'smooth', block: 'start' });
  }
  function updateSelectedMovieSummary() {
    const count = selectedTMDBMovies.length;
    $('#selected-movie').hidden = count === 0;
    $('#selected-movie').textContent = count ? `${count} ${count === 1 ? 'movie' : 'movies'} selected for your watchlist` : '';
  }
  function toggleWatchlistSelection(movie, button) {
    const id = String(movie.id);
    const index = selectedTMDBMovies.findIndex((selected) => String(selected.id) === id);
    if (index >= 0) selectedTMDBMovies.splice(index, 1);
    else selectedTMDBMovies.push(movie);
    const selected = index < 0;
    button.classList.toggle('is-selected', selected);
    button.querySelector('.result-add').textContent = selected ? '✓' : '＋';
    button.setAttribute('aria-pressed', String(selected));
    updateSelectedMovieSummary();
  }
  function renderWatchlist() {
    $('#watchlist-empty').hidden = watchlist.length > 0;
    const sorted = [...watchlist].sort((a, b) => (a.planDate || '9999').localeCompare(b.planDate || '9999'));
    $('#watchlist-movies').innerHTML = sorted.map((movie) => {
      const poster = movie.posterPath ? `<img src="https://image.tmdb.org/t/p/w500${escapeHTML(movie.posterPath)}" alt="">` : `<span class="poster-placeholder"><small>UP NEXT</small><strong>${escapeHTML(movie.title)}</strong><i>✦</i></span>`;
      const year = movie.releaseDate ? movie.releaseDate.slice(0, 4) : 'Year unknown';
      const plan = movie.planDate ? `<span class="plan-badge${movie.planDate < localISODate() ? ' past' : ''}">${escapeHTML(planLabel(movie.planDate))}</span>` : '';
      return `<article class="movie-card watch-card"><div class="poster-wrap"><div class="poster">${poster}</div>${plan}<button class="delete-button" data-watch-delete="${escapeHTML(movie.id)}" aria-label="Remove ${escapeHTML(movie.title)} from watchlist">×</button></div><div class="movie-body"><div class="movie-title">${escapeHTML(movie.title)}</div><div class="movie-year">${escapeHTML(year)}</div><label class="plan-row">Plan a movie night<input type="date" data-plan="${escapeHTML(movie.id)}" value="${escapeHTML(movie.planDate || '')}"></label><div class="watch-actions"><button class="watched-button" data-mark-watched="${escapeHTML(movie.id)}">＋ Log as watched</button>${movie.planDate ? `<button class="watched-button icon" data-ics="${escapeHTML(movie.id)}" aria-label="Add ${escapeHTML(movie.title)} to calendar" title="Add to calendar">📅</button>` : ''}</div></div></article>`;
    }).join('');
  }
  function hash(value) { return [...value].reduce((sum, char) => sum + char.charCodeAt(0), 0); }
  function showToast(message) {
    const toast = $('#toast'); toast.textContent = message; toast.classList.add('show');
    clearTimeout(toastTimer); toastTimer = setTimeout(() => toast.classList.remove('show'), 2400);
  }
  function openDialog(mode = 'screening', record = null) {
    form.reset(); selectedRating = 0; updateRating();
    dialogMode = mode === 'watchlist' ? 'watchlist' : 'screening';
    editingId = mode === 'edit' && record ? record.id : null;
    returnKey = null;
    selectedTMDBMovie = null;
    selectedTMDBMovies = [];
    $('#tmdb-results').innerHTML = '';
    $('#selected-movie').hidden = true;
    $('#release-year-field').value = '';
    $('#watched-year').max = String(new Date().getFullYear());
    $('#screening-fields').hidden = dialogMode === 'watchlist';
    $('#search-block').hidden = !!editingId;
    $('#dialog-eyebrow').textContent = dialogMode === 'watchlist' ? 'SAVE FOR LATER' : editingId ? 'EDIT YOUR JOURNAL' : 'ADD TO YOUR JOURNAL';
    $('#dialog-title').textContent = dialogMode === 'watchlist' ? 'Add to watchlist' : editingId ? 'Edit screening' : 'Log a screening';
    $('#save-button').innerHTML = dialogMode === 'watchlist' ? 'Add selected movies <span>→</span>' : editingId ? 'Save changes <span>→</span>' : 'Save screening <span>→</span>';
    $('#search-hint').hidden = dialogMode !== 'watchlist';
    if (editingId) {
      selectTMDBMovie({ id: record.tmdbId, title: record.title, releaseDate: record.releaseDate, posterPath: record.posterPath });
      $('#selected-movie').textContent = `Editing: ${record.title}`;
      form.elements.date.value = record.date || ''; form.elements.watchedYear.value = record.date ? '' : (record.watchedYear || '');
      form.elements.timesWatched.value = record.timesWatched || 1; form.elements.cinema.value = record.cinema || '';
      form.elements.format.value = record.format || 'Standard'; form.elements.note.value = record.note || '';
      form.elements.price.value = record.price || ''; form.elements.favorite.checked = !!record.favorite;
      selectedRating = Number(record.rating) || 0; updateRating();
    }
    dialog.showModal();
    if (!editingId) setTimeout(() => $('#tmdb-query').focus(), 0);
  }
  function updateRating() {
    $('#rating-input').querySelectorAll('button').forEach((button) => {
      const selected = Number(button.dataset.rating) <= selectedRating;
      button.classList.toggle('selected', selected); button.textContent = selected ? '★' : '☆';
      button.setAttribute('aria-checked', Number(button.dataset.rating) === selectedRating ? 'true' : 'false');
    });
  }
  function selectTMDBMovie(movie) {
    selectedTMDBMovie = movie;
    form.elements.title.value = movie.title;
    form.elements.tmdbId.value = movie.id || movie.tmdbId || '';
    form.elements.releaseDate.value = movie.release_date || movie.releaseDate || '';
    const releaseYear = movie.release_date ? movie.release_date.slice(0, 4) : movie.releaseDate ? movie.releaseDate.slice(0, 4) : '';
    $('#release-year-field').value = releaseYear || 'Unknown';
    if (releaseYear && !form.elements.date.value) form.elements.watchedYear.value = releaseYear;
    $('#selected-movie').textContent = `Selected: ${movie.title}${movie.release_date ? ` (${movie.release_date.slice(0, 4)})` : movie.releaseDate ? ` (${movie.releaseDate.slice(0, 4)})` : ''}`;
    $('#selected-movie').hidden = false;
    $('#tmdb-results').innerHTML = '<p class="tmdb-message">Movie selected.</p>';
  }

  $('#today').textContent = new Intl.DateTimeFormat(undefined, { weekday: 'short', month: 'short', day: 'numeric' }).format(new Date()).toUpperCase();
  $('#add-button').addEventListener('click', () => openDialog());
  $('#empty-add').addEventListener('click', () => openDialog());
  $('#watchlist-add').addEventListener('click', () => openDialog('watchlist'));
  $('#watchlist-empty-add').addEventListener('click', () => openDialog('watchlist'));
  $('#today-button').addEventListener('click', () => { form.elements.date.value = localISODate(); form.elements.watchedYear.value = ''; });
  form.elements.date.addEventListener('input', () => { if (form.elements.date.value) form.elements.watchedYear.value = ''; });
  form.elements.watchedYear.addEventListener('input', () => { if (form.elements.watchedYear.value) form.elements.date.value = ''; });
  $('#settings-open').addEventListener('click', () => {
    $('#settings-tmdb-key').value = getTMDBCredential();
    refreshSettingsUI();
    const sync = getSyncSettings();
    $('#apps-script-url').value = sync.url;
    $('#apps-script-token').value = sync.token;
    setSyncStatus(sync.url && sync.token ? 'Auto-sync is ready. It runs after each change.' : 'Sync is not configured.');
    $('#settings-dialog').showModal();
    setTimeout(() => $('#settings-tmdb-key').focus(), 0);
  });
  $('#settings-close').addEventListener('click', () => $('#settings-dialog').close());
  $('#settings-cancel').addEventListener('click', () => $('#settings-dialog').close());
  $('#settings-dialog').addEventListener('click', (event) => { if (event.target === $('#settings-dialog')) $('#settings-dialog').close(); });
  $('#tmdb-settings-form').addEventListener('submit', (event) => {
    event.preventDefault();
    const key = $('#settings-tmdb-key').value.trim();
    const scriptUrl = $('#apps-script-url').value.trim();
    const syncToken = $('#apps-script-token').value.trim();
    if (scriptUrl && (!scriptUrl.startsWith('https://') || !scriptUrl.includes('script.google.com/macros/s/') || !scriptUrl.endsWith('/exec'))) {
      setSyncStatus('Use the deployed Apps Script Web App URL ending in /exec.', 'error');
      $('#apps-script-url').focus(); return;
    }
    if (key) localStorage.setItem('reel-time-tmdb-key', key);
    else localStorage.removeItem('reel-time-tmdb-key');
    if (scriptUrl) localStorage.setItem(SYNC_URL_KEY, scriptUrl); else localStorage.removeItem(SYNC_URL_KEY);
    if (syncToken) localStorage.setItem(SYNC_TOKEN_KEY, syncToken); else localStorage.removeItem(SYNC_TOKEN_KEY);
    if (scriptUrl && !syncToken) { setSyncStatus('Add the matching sync token to enable automatic sync.', 'error'); return; }
    if (scriptUrl && syncToken) { $('#settings-dialog').close(); syncHistory(true); return; }
    $('#settings-dialog').close(); showToast('Settings saved.');
  });
  $('#sync-now').addEventListener('click', () => syncHistory(true));
  $('#close-dialog').addEventListener('click', () => dialog.close());
  $('#cancel-dialog').addEventListener('click', () => dialog.close());
  dialog.addEventListener('click', (event) => { if (event.target === dialog) dialog.close(); });
  $('#rating-input').addEventListener('click', (event) => {
    const button = event.target.closest('button'); if (!button) return;
    const value = Number(button.dataset.rating); selectedRating = selectedRating === value ? 0 : value; updateRating();
  });
  $('#tmdb-query').addEventListener('input', () => {
    clearTimeout(searchTimer);
    const query = $('#tmdb-query').value.trim();
    selectedTMDBMovie = null; form.elements.title.value = ''; form.elements.tmdbId.value = ''; form.elements.releaseDate.value = '';
    if (dialogMode !== 'watchlist') { selectedTMDBMovies = []; $('#selected-movie').hidden = true; }
    else updateSelectedMovieSummary();
    if (!query) { $('#tmdb-results').innerHTML = ''; return; }
    searchTimer = setTimeout(searchTMDB, 350);
  });
  async function searchTMDB() {
    const key = getTMDBCredential();
    const query = $('#tmdb-query').value.trim();
    const results = $('#tmdb-results');
    if (!key) { results.innerHTML = '<p class="tmdb-message">Add your TMDB API key or read access token in Settings (···) to search.</p>'; return; }
    results.innerHTML = '<p class="tmdb-message">Searching TMDB…</p>';
    try {
      const url = new URL('https://api.themoviedb.org/3/search/movie');
      url.search = new URLSearchParams({ query, include_adult: 'false' });
      const isAccessToken = key.startsWith('eyJ');
      if (!isAccessToken) url.searchParams.set('api_key', key);
      const response = await fetch(url, { headers: isAccessToken ? { Authorization: `Bearer ${key}`, accept: 'application/json' } : { accept: 'application/json' } });
      if (!response.ok) throw new Error(response.status === 401 ? 'That API key was not accepted. Check it and try again.' : `TMDB returned an error (${response.status}).`);
      const data = await response.json();
      if ($('#tmdb-query').value.trim() !== query) return;
      if (!data.results?.length) { results.innerHTML = '<p class="tmdb-message">No movies found. Try another title.</p>'; return; }
      results.innerHTML = data.results.slice(0, 8).map((movie) => {
        const poster = movie.poster_path ? `https://image.tmdb.org/t/p/w92${movie.poster_path}` : '';
        const year = movie.release_date ? movie.release_date.slice(0, 4) : 'Year unknown';
        const isSelected = dialogMode === 'watchlist' && selectedTMDBMovies.some((selected) => String(selected.id) === String(movie.id));
        return `<button type="button" class="tmdb-result${isSelected ? ' is-selected' : ''}" data-tmdb-id="${Number(movie.id)}" aria-pressed="${isSelected}"><span class="tmdb-poster">${poster ? `<img src="${escapeHTML(poster)}" alt="">` : '✦'}</span><span><strong>${escapeHTML(movie.title)}</strong><small>${escapeHTML(year)}${movie.original_title && movie.original_title !== movie.title ? ` · ${escapeHTML(movie.original_title)}` : ''}</small><span class="tmdb-overview">${escapeHTML(movie.overview || 'No overview available.')}</span></span><span class="result-add">${isSelected ? '✓' : '＋'}</span></button>`;
      }).join('');
      results.querySelectorAll('.tmdb-result').forEach((button, index) => button.addEventListener('click', () => {
        if (dialogMode === 'watchlist') toggleWatchlistSelection(data.results[index], button);
        else selectTMDBMovie(data.results[index]);
      }));
    } catch (error) { results.innerHTML = `<p class="tmdb-message error">${escapeHTML(error.message || 'Could not reach TMDB. Check your connection and API key.')}</p>`; }
  }
  form.addEventListener('submit', (event) => {
    event.preventDefault();
    if (dialogMode === 'watchlist') {
      if (!selectedTMDBMovies.length) { showToast('Select one or more movies from the search results.'); $('#tmdb-query').focus(); return; }
      let added = 0;
      selectedTMDBMovies.forEach((movie) => {
        const tmdbId = String(movie.id);
        if (watchlist.some((saved) => String(saved.tmdbId) === tmdbId)) return;
        forgetSyncDeletion('watchlist', tmdbId);
        watchlist.push({ id: globalThis.crypto?.randomUUID?.() || `${Date.now()}-${Math.random().toString(36).slice(2)}`, tmdbId, title: movie.title, releaseDate: movie.release_date || '', posterPath: movie.poster_path || '' });
        added += 1;
      });
      if (!added) { showToast('Those movies are already in your watchlist.'); return; }
      saveWatchlist(); render(); dialog.close(); showToast(`${added} ${added === 1 ? 'movie' : 'movies'} added to your watchlist.`); return;
    }
    if (!selectedTMDBMovie) { showToast('Search TMDB and select a movie first.'); $('#tmdb-query').focus(); return; }
    const data = new FormData(form);
    const tmdbId = String(data.get('tmdbId'));
    if (data.get('watchedYear') && !form.elements.watchedYear.reportValidity()) return;
    const old = editingId ? movies.find((record) => record.id === editingId) : null;
    const movie = normalizeMovie({ id: old ? old.id : newId(), tmdbId, title: String(data.get('title')).trim(), releaseDate: String(data.get('releaseDate')), posterPath: selectedTMDBMovie.poster_path || selectedTMDBMovie.posterPath || '', date: String(data.get('date') || ''), watchedYear: String(data.get('watchedYear') || ''), timesWatched: data.get('timesWatched'), cinema: String(data.get('cinema')).trim(), format: String(data.get('format')), rating: selectedRating, note: String(data.get('note')).trim(), price: data.get('price'), favorite: form.elements.favorite.checked });
    const key = movieKey(movie);
    if (old) movies = movies.map((record) => (record.id === old.id ? movie : record));
    else { movie.favorite = movie.favorite || movies.some((record) => movieKey(record) === key && record.favorite); movies.push(movie); }
    if (old || movie.favorite) movies.forEach((record) => { if (movieKey(record) === key) record.favorite = movie.favorite; });
    if (!old) {
      if (watchlist.some((planned) => String(planned.tmdbId) === tmdbId)) rememberSyncDeletion('watchlist', tmdbId);
      watchlist = watchlist.filter((planned) => String(planned.tmdbId) !== tmdbId);
    }
    saveMovies(); saveWatchlist(); render(); dialog.close(); showToast(old ? 'Screening updated.' : 'Screening added to your journal.');
  });
  list.addEventListener('click', (event) => {
    const fav = event.target.closest('[data-fav]');
    if (fav) { toggleFavorite(fav.dataset.fav); return; }
    const del = event.target.closest('[data-delete]');
    if (del) { removeMovie(del.dataset.delete); return; }
    const card = event.target.closest('[data-open]');
    if (card) openDetail(card.dataset.open);
  });
  list.addEventListener('keydown', (event) => {
    if ((event.key === 'Enter' || event.key === ' ') && event.target.matches('[data-open]')) { event.preventDefault(); openDetail(event.target.dataset.open); }
  });
  $('#search').addEventListener('input', render);
  $('#sort').addEventListener('change', render);
  document.querySelectorAll('.filter').forEach((button) => button.addEventListener('click', () => {
    activeFilter = button.dataset.filter;
    selectedWatchedYear = '';
    document.querySelectorAll('.filter').forEach((item) => item.classList.toggle('active', item === button)); render();
  }));
  $('#year-chart').addEventListener('click', (event) => {
    const year = event.target.closest('[data-chart-year]')?.dataset.chartYear;
    if (year) filterToYear(year);
  });
  $('#year-chart').addEventListener('keydown', (event) => {
    if (event.key !== 'Enter' && event.key !== ' ') return;
    const year = event.target.closest('[data-chart-year]')?.dataset.chartYear;
    if (!year) return;
    event.preventDefault(); filterToYear(year);
  });
  $('#year-filter-notice').addEventListener('click', () => { selectedWatchedYear = ''; render(); });
  ['journal', 'watchlist', 'insights'].forEach((name) => $(`#${name}-link`).addEventListener('click', (event) => { event.preventDefault(); showView(name); }));
  $('#watchlist-movies').addEventListener('click', (event) => {
    const remove = event.target.closest('[data-watch-delete]');
    if (remove) {
      const removed = watchlist.find((movie) => movie.id === remove.dataset.watchDelete);
      if (removed) rememberSyncDeletion('watchlist', removed.tmdbId || removed.id);
      watchlist = watchlist.filter((movie) => movie.id !== remove.dataset.watchDelete); saveWatchlist(); render(); showToast('Removed from watchlist.'); return;
    }
    const mark = event.target.closest('[data-mark-watched]');
    if (mark) {
      const movie = watchlist.find((item) => item.id === mark.dataset.markWatched); if (!movie) return;
      openDialog('screening'); $('#tmdb-query').value = movie.title; selectTMDBMovie({ id: movie.tmdbId, title: movie.title, releaseDate: movie.releaseDate, posterPath: movie.posterPath });
    }
  });
  let chartResizeTimer;
  window.addEventListener('resize', () => {
    clearTimeout(chartResizeTimer);
    chartResizeTimer = setTimeout(render, 120);
  });
  /* ================= Movie Time enhancements ================= */
  const VIEWS = { journal: 'THEATRE JOURNAL', watchlist: 'WATCHLIST', insights: 'INSIGHTS' };

  function newId() { return globalThis.crypto?.randomUUID?.() || `${Date.now()}-${Math.random().toString(36).slice(2)}`; }
  function safePoster(path) { return /^\/[\w.\-]+$/.test(String(path || '')) ? String(path) : ''; }
  function normalizeMovie(m) {
    return {
      ...m,
      id: String(m.id), title: String(m.title), tmdbId: String(m.tmdbId || ''), releaseDate: String(m.releaseDate || ''), posterPath: safePoster(m.posterPath),
      date: DATE_RE.test(m.date || '') ? m.date : '', watchedYear: /^\d{4}$/.test(String(m.watchedYear || '')) ? String(m.watchedYear) : '',
      timesWatched: Math.max(1, Math.min(99, Number(m.timesWatched) || 1)),
      cinema: String(m.cinema || ''), format: String(m.format || 'Standard'), note: String(m.note || ''),
      rating: Math.max(0, Math.min(5, Math.round(Number(m.rating) || 0))),
      price: Math.max(0, Number(m.price) || 0), favorite: m.favorite === true || m.favorite === 'true'
    };
  }
  function normalizeWatch(m) {
    return { ...m, id: String(m.id), title: String(m.title), tmdbId: String(m.tmdbId || ''), releaseDate: String(m.releaseDate || ''), posterPath: safePoster(m.posterPath), planDate: DATE_RE.test(m.planDate || '') ? m.planDate : '' };
  }
  function loadPrefs() {
    const base = { theme: 'auto', currency: '$', tipDismissed: false };
    try { return { ...base, ...JSON.parse(localStorage.getItem(PREFS_KEY) || '{}') }; } catch { return base; }
  }
  function savePrefs() { try { localStorage.setItem(PREFS_KEY, JSON.stringify(prefs)); } catch { /* ignore */ } }
  function formatMoney(value) { return `${prefs.currency || ''}${(Math.round(Number(value) * 100) / 100).toFixed(2)}`; }
  function applyTheme() {
    const dark = prefs.theme === 'dark' || (prefs.theme === 'auto' && matchMedia('(prefers-color-scheme: dark)').matches);
    document.documentElement.dataset.theme = dark ? 'dark' : 'light';
    const meta = document.querySelector('meta[name="theme-color"]'); if (meta) meta.content = dark ? '#101512' : '#f4f0e8';
  }
  const visitsOf = (movie) => Math.max(1, Number(movie.timesWatched) || 1);
  function starsHTML(rating) { return rating ? `<span class="stars" aria-label="${rating} out of 5 stars">${'★'.repeat(rating)}<span class="empty-star">${'☆'.repeat(5 - rating)}</span></span>` : ''; }

  /* ---- views ---- */
  function showView(name) {
    currentView = name;
    Object.keys(VIEWS).forEach((view) => { $(`#${view}-view`).hidden = view !== name; $(`#${view}-link`).classList.toggle('active', view === name); });
    $('.breadcrumbs b').textContent = VIEWS[name];
    if (name === 'journal') render(); else if (name === 'insights') renderInsights(); else renderWatchlist();
    window.scrollTo({ top: 0 });
  }

  /* ---- favorites / removal ---- */
  function toggleFavorite(key) {
    const on = !movies.some((m) => movieKey(m) === key && m.favorite);
    movies.forEach((m) => { if (movieKey(m) === key) m.favorite = on; });
    saveMovies(); render();
    if ($('#detail-dialog').open) openDetail(key);
    showToast(on ? 'Added to favorites.' : 'Removed from favorites.');
  }
  function removeMovie(key) {
    const target = movies.find((m) => movieKey(m) === key); if (!target) return;
    if (!confirm(`Remove “${target.title}” and all its viewings from your journal?`)) return;
    movies.filter((movie) => movieKey(movie) === key).forEach((movie) => rememberSyncDeletion('movies', movie.id));
    movies = movies.filter((m) => movieKey(m) !== key); saveMovies(); render();
    if ($('#detail-dialog').open) $('#detail-dialog').close();
    showToast('Movie removed from your journal.');
  }

  /* ---- detail sheet ---- */
  function openDetail(key) {
    const sheet = $('#detail-dialog');
    const records = movies.filter((m) => movieKey(m) === key).sort((a, b) => watchSortDate(b).localeCompare(watchSortDate(a)));
    if (!records.length) { if (sheet.open) sheet.close(); return; }
    const first = records[0];
    const visits = records.reduce((s, r) => s + visitsOf(r), 0);
    const rated = records.filter((r) => r.rating > 0);
    const avg = rated.length ? rated.reduce((s, r) => s + r.rating, 0) / rated.length : 0;
    const spent = records.reduce((s, r) => s + (Number(r.price) || 0), 0);
    const favorite = records.some((r) => r.favorite);
    const year = first.releaseDate ? first.releaseDate.slice(0, 4) : 'Year unknown';
    sheet.dataset.key = key;
    $('#detail-body').innerHTML = `<div class="dialog-head"><div><div class="eyebrow small-eyebrow">${escapeHTML(year)} · ${visits} theatre ${visits === 1 ? 'visit' : 'visits'}</div><h2>${escapeHTML(first.title)}</h2></div><button type="button" class="close-button" data-detail-close aria-label="Close">×</button></div>
      <div class="detail-top"><div class="detail-poster">${first.posterPath ? `<img src="https://image.tmdb.org/t/p/w342${escapeHTML(first.posterPath)}" alt="">` : '✦'}</div>
      <div class="detail-stats"><div class="detail-stat"><b>${visits}</b><small>Visits</small></div><div class="detail-stat"><b>${visits * 2}h</b><small>Hours</small></div><div class="detail-stat"><b>${avg ? avg.toFixed(1) + ' ★' : '—'}</b><small>Avg rating</small></div><div class="detail-stat"><b>${spent ? escapeHTML(formatMoney(spent)) : '—'}</b><small>Spent</small></div></div></div>
      <div class="visit-list">${records.map((r) => `<div class="visit"><div class="visit-top"><b>${escapeHTML(formatDate(r.date, r.watchedYear))}</b>${starsHTML(r.rating)}</div><div class="meta">${escapeHTML(r.cinema || 'Cinema not set')} · ${escapeHTML(r.format || 'Standard')} · ${visitsOf(r)}× ${r.price ? '· ' + escapeHTML(formatMoney(r.price)) : ''}</div>${r.note ? `<div class="visit-note">${escapeHTML(r.note)}</div>` : ''}<div class="visit-actions"><button type="button" data-edit-rec="${escapeHTML(r.id)}">Edit</button><button type="button" class="danger" data-del-rec="${escapeHTML(r.id)}">Delete</button></div></div>`).join('')}</div>
      <div class="dialog-actions detail-actions"><button type="button" class="cancel-button" data-detail-remove>Remove movie</button><button type="button" class="cancel-button" data-detail-fav>${favorite ? '♥ Favorited' : '♡ Favorite'}</button><button type="button" class="primary-button" data-detail-add><span>＋</span> Add a visit</button></div>`;
    if (!sheet.open) sheet.showModal();
  }
  $('#detail-dialog').addEventListener('click', (event) => {
    const sheet = $('#detail-dialog'); const key = sheet.dataset.key;
    if (event.target === sheet || event.target.closest('[data-detail-close]')) { sheet.close(); return; }
    const edit = event.target.closest('[data-edit-rec]');
    if (edit) { const record = movies.find((m) => m.id === edit.dataset.editRec); if (record) { sheet.close(); openDialog('edit', record); returnKey = key; } return; }
    const del = event.target.closest('[data-del-rec]');
    if (del) { if (!confirm('Delete this viewing?')) return; rememberSyncDeletion('movies', del.dataset.delRec); movies = movies.filter((m) => m.id !== del.dataset.delRec); saveMovies(); render(); openDetail(key); showToast('Viewing deleted.'); return; }
    if (event.target.closest('[data-detail-fav]')) { toggleFavorite(key); return; }
    if (event.target.closest('[data-detail-remove]')) { removeMovie(key); return; }
    if (event.target.closest('[data-detail-add]')) {
      const record = movies.find((m) => movieKey(m) === key); if (!record) return;
      const wasFavorite = movies.some((m) => movieKey(m) === key && m.favorite);
      sheet.close(); openDialog('screening');
      $('#tmdb-query').value = record.title;
      selectTMDBMovie({ id: record.tmdbId, title: record.title, releaseDate: record.releaseDate, posterPath: record.posterPath });
      form.elements.favorite.checked = wasFavorite;
    }
  });
  dialog.addEventListener('close', () => {
    if (!returnKey) return;
    const key = returnKey; returnKey = null;
    if (movies.some((m) => movieKey(m) === key)) openDetail(key);
  });

  /* ---- watchlist planning ---- */
  function planLabel(date) {
    const days = Math.round((dateFromInput(date) - dateFromInput(localISODate())) / 864e5);
    if (days === 0) return 'Today'; if (days === 1) return 'Tomorrow'; if (days > 1) return `In ${days} days`; return `${-days}d ago`;
  }
  function icsEscape(text) { return String(text).replace(/[\r\n]+/g, ' ').replace(/([\\;,])/g, '\\$1'); }
  function downloadICS(item) {
    const compact = (iso) => iso.replace(/-/g, '');
    const next = new Date(dateFromInput(item.planDate).getTime() + 864e5);
    const stamp = new Date().toISOString().replace(/[-:]/g, '').replace(/\.\d{3}/, '');
    const text = ['BEGIN:VCALENDAR', 'VERSION:2.0', 'PRODID:-//Movie Time//EN', 'BEGIN:VEVENT', `UID:${item.id}@movie-time`, `DTSTAMP:${stamp}`,
      `DTSTART;VALUE=DATE:${compact(item.planDate)}`, `DTEND;VALUE=DATE:${compact(localISODate(next))}`, `SUMMARY:${icsEscape('Movie night: ' + item.title)}`, 'END:VEVENT', 'END:VCALENDAR'].join('\r\n');
    download(`${item.title.replace(/[^\w]+/g, '-').slice(0, 40) || 'movie-night'}.ics`, text, 'text/calendar');
  }
  $('#watchlist-movies').addEventListener('change', (event) => {
    const input = event.target.closest('[data-plan]'); if (!input) return;
    const item = watchlist.find((m) => m.id === input.dataset.plan); if (!item) return;
    item.planDate = DATE_RE.test(input.value) ? input.value : '';
    saveWatchlist(); render(); showToast(item.planDate ? 'Movie night planned.' : 'Plan cleared.');
  });
  $('#watchlist-movies').addEventListener('click', (event) => {
    const button = event.target.closest('[data-ics]'); if (!button) return;
    const item = watchlist.find((m) => m.id === button.dataset.ics); if (item && item.planDate) downloadICS(item);
  });
  $('#watchlist-random').addEventListener('click', () => {
    if (!watchlist.length) { showToast('Your watchlist is empty.'); return; }
    const pick = watchlist[Math.floor(Math.random() * watchlist.length)];
    showToast(`Tonight’s pick: ${pick.title}`);
  });

  /* ---- insights ---- */
  function barList(entries, emptyText) {
    if (!entries.length) return `<p class="muted-note">${emptyText}</p>`;
    const max = Math.max(...entries.map((e) => e[1]), 1);
    return entries.map(([label, n]) => `<div class="bar-row"><span class="bar-label" title="${escapeHTML(label)}">${escapeHTML(label)}</span><div class="bar-track"><i style="width:${Math.max(4, n / max * 100)}%"></i></div><b>${n}</b></div>`).join('');
  }
  function tally(records, labelOf) {
    const map = new Map();
    records.forEach((r) => { const label = labelOf(r); if (label) map.set(label, (map.get(label) || 0) + visitsOf(r)); });
    return [...map.entries()].sort((a, b) => b[1] - a[1] || a[0].localeCompare(b[0]));
  }
  function renderInsights() {
    const root = $('#insights-body'); if (!root) return;
    const today = localISODate();
    const upcoming = watchlist.filter((w) => w.planDate && w.planDate >= today).sort((a, b) => a.planDate.localeCompare(b.planDate)).slice(0, 5);
    if (!movies.length) {
      root.innerHTML = `<div class="empty-state"><div class="empty-reel">✦</div><h3>Insights appear as you log movies.</h3><p>Add a screening to see ratings, cinemas, formats and monthly trends.</p></div>${upcoming.length ? upcomingCard(upcoming) : ''}`;
      return;
    }
    const groups = new Map();
    movies.forEach((m) => {
      const key = movieKey(m);
      const g = groups.get(key) || { title: m.title, releaseDate: m.releaseDate, visits: 0, ratings: [], favorite: false, spent: 0 };
      g.visits += visitsOf(m); if (m.rating > 0) g.ratings.push(m.rating); g.favorite = g.favorite || !!m.favorite; g.spent += Number(m.price) || 0;
      if (!g.releaseDate && m.releaseDate) g.releaseDate = m.releaseDate;
      groups.set(key, g);
    });
    const list = [...groups.values()];
    list.forEach((g) => { g.avg = g.ratings.length ? g.ratings.reduce((s, r) => s + r, 0) / g.ratings.length : 0; });
    const totalVisits = list.reduce((s, g) => s + g.visits, 0);
    const rated = list.filter((g) => g.avg > 0);
    const overall = rated.length ? rated.reduce((s, g) => s + g.avg, 0) / rated.length : 0;
    const spent = list.reduce((s, g) => s + g.spent, 0);
    const favorites = list.filter((g) => g.favorite).length;
    const years = [...new Set(movies.map(getWatchedYear).filter(Boolean))].sort().reverse();
    if (!years.includes(insightsYear)) insightsYear = years[0] || String(new Date().getFullYear());
    const months = Array(12).fill(0);
    movies.forEach((m) => { if (m.date && m.date.startsWith(`${insightsYear}-`)) months[Number(m.date.slice(5, 7)) - 1] += visitsOf(m); });
    const monthMax = Math.max(...months, 1);
    const monthName = (i) => new Date(2000, i, 1).toLocaleDateString(undefined, { month: 'short' }).slice(0, 3);
    const decades = new Map();
    list.forEach((g) => { const y = Number((g.releaseDate || '').slice(0, 4)); if (y) { const d = `${Math.floor(y / 10) * 10}s`; decades.set(d, (decades.get(d) || 0) + 1); } });
    const topRated = rated.slice().sort((a, b) => b.avg - a.avg || b.visits - a.visits).slice(0, 5);
    root.innerHTML = `<div class="kpi-grid">
      <div class="kpi"><b>${list.length}</b><small>Unique movies</small></div><div class="kpi"><b>${totalVisits}</b><small>Theatre visits</small></div><div class="kpi"><b>${overall ? overall.toFixed(1) + ' ★' : '—'}</b><small>Average rating</small></div>
      <div class="kpi"><b>${favorites}</b><small>Favorites</small></div><div class="kpi"><b>${spent ? escapeHTML(formatMoney(spent)) : '—'}</b><small>Spent on tickets</small></div><div class="kpi"><b>${spent ? escapeHTML(formatMoney(spent / totalVisits)) : '—'}</b><small>Avg per visit</small></div></div>
      <div class="insight-grid">
      <section class="insight-card wide"><div class="insight-head"><h3>Theatre visits by month</h3><select id="insights-year" aria-label="Year">${(years.length ? years : [insightsYear]).map((y) => `<option ${y === insightsYear ? 'selected' : ''}>${y}</option>`).join('')}</select></div><div class="month-bars">${months.map((n, i) => `<div class="month-col"><b>${n || ''}</b><i style="height:${n ? Math.max(6, n / monthMax * 100) : 0}%"></i><span>${monthName(i)}</span></div>`).join('')}</div>${movies.some((m) => m.date) ? '' : '<p class="muted-note">Monthly charts use the exact date watched.</p>'}</section>
      <section class="insight-card"><h3>Your ratings</h3>${barList([5, 4, 3, 2, 1].map((s) => ['★'.repeat(s), rated.filter((g) => Math.round(g.avg) === s).length]).filter((e) => e[1] > 0), 'Rate a movie to see this.')}</section>
      <section class="insight-card"><h3>Top cinemas</h3>${barList(tally(movies, (m) => m.cinema.trim()).slice(0, 6), 'Add a cinema to your screenings.')}</section>
      <section class="insight-card"><h3>Formats</h3>${barList(tally(movies, (m) => m.format || 'Standard'), 'No formats yet.')}</section>
      <section class="insight-card"><h3>By release decade</h3>${barList([...decades.entries()].sort((a, b) => a[0].localeCompare(b[0])), 'No release dates yet.')}</section>
      <section class="insight-card"><h3>Top rated</h3>${topRated.length ? topRated.map((g) => `<div class="rank-row"><b>${escapeHTML(g.title)}</b>${starsHTML(Math.round(g.avg))}<small>${g.visits}×</small></div>`).join('') : '<p class="muted-note">Rate a movie to see your best.</p>'}</section>
      ${upcoming.length ? upcomingCard(upcoming) : ''}</div>`;
  }
  function upcomingCard(items) {
    return `<section class="insight-card"><h3>Upcoming movie nights</h3>${items.map((w) => `<div class="rank-row"><b>${escapeHTML(w.title)}</b><small>${escapeHTML(formatDate(w.planDate))} · ${escapeHTML(planLabel(w.planDate))}</small></div>`).join('')}</section>`;
  }
  $('#insights-body').addEventListener('change', (event) => {
    if (event.target.id === 'insights-year') { insightsYear = event.target.value; renderInsights(); }
  });

  /* ---- backup / export ---- */
  function download(name, text, type) {
    const link = document.createElement('a');
    link.href = URL.createObjectURL(new Blob([text], { type })); link.download = name;
    document.body.appendChild(link); link.click();
    setTimeout(() => { URL.revokeObjectURL(link.href); link.remove(); }, 800);
  }
  function exportJSON() {
    download(`movie-time-backup-${localISODate()}.json`, JSON.stringify({ app: 'movie-time', version: 2, exportedAt: new Date().toISOString(), movies, watchlist }, null, 1), 'application/json');
    showToast('Backup downloaded.');
  }
  function csvCell(value) {
    let text = String(value ?? ''); if (/^[=+\-@]/.test(text)) text = `'${text}`;
    return /[",\n]/.test(text) ? `"${text.replace(/"/g, '""')}"` : text;
  }
  function exportCSV() {
    const head = ['Title', 'Release Date', 'Date Watched', 'Watched Year', 'Times Watched', 'Cinema', 'Format', 'Rating', 'Ticket Price', 'Favorite', 'Note'];
    const rows = movies.map((m) => [m.title, m.releaseDate, m.date, m.watchedYear, m.timesWatched, m.cinema, m.format, m.rating || '', m.price || '', m.favorite ? 'yes' : '', m.note]);
    download(`movie-time-journal-${localISODate()}.csv`, [head, ...rows].map((r) => r.map(csvCell).join(',')).join('\r\n'), 'text/csv');
    showToast('CSV downloaded.');
  }
  async function importBackup(file) {
    try {
      const data = JSON.parse(await file.text());
      const nextMovies = (Array.isArray(data.movies) ? data.movies : []).filter((m) => m && m.title).map((m) => normalizeMovie({ ...m, id: m.id || newId() }));
      const nextWatch = (Array.isArray(data.watchlist) ? data.watchlist : []).filter((m) => m && m.title).map((m) => normalizeWatch({ ...m, id: m.id || newId() }));
      if (!nextMovies.length && !nextWatch.length) throw new Error('empty');
      if (!confirm(`Replace your data with ${nextMovies.length} screenings and ${nextWatch.length} watchlist movies from this backup?`)) return;
      movies = nextMovies; watchlist = nextWatch; saveMovies(); saveWatchlist(); render(); refreshSettingsUI(); showToast('Backup restored.');
    } catch { showToast('That file is not a Movie Time backup.'); }
  }
  $('#export-json').addEventListener('click', exportJSON);
  $('#export-csv').addEventListener('click', exportCSV);
  $('#import-open').addEventListener('click', () => $('#import-file').click());
  $('#import-file').addEventListener('change', (event) => { const file = event.target.files[0]; event.target.value = ''; if (file) importBackup(file); });

  /* ---- settings, theme, install tip ---- */
  function refreshSettingsUI() {
    document.querySelectorAll('#theme-seg button').forEach((b) => b.classList.toggle('on', b.dataset.theme === prefs.theme));
    $('#currency-symbol').value = prefs.currency;
    $('#data-summary').textContent = `${movies.length} screenings · ${watchlist.length} watchlist movies · stored on this device. Export a backup before clearing browser data.`;
  }
  $('#theme-seg').addEventListener('click', (event) => {
    const button = event.target.closest('button'); if (!button) return;
    prefs.theme = button.dataset.theme; savePrefs(); applyTheme(); refreshSettingsUI();
  });
  $('#currency-symbol').addEventListener('change', (event) => { prefs.currency = event.target.value.trim().slice(0, 3); savePrefs(); render(); });
  const isIOS = /iphone|ipad|ipod/i.test(navigator.userAgent);
  const isStandalone = () => navigator.standalone || matchMedia('(display-mode: standalone)').matches;
  function updateTip() { $('#install-tip').hidden = !(isIOS && !isStandalone() && !prefs.tipDismissed); }
  $('#tip-dismiss').addEventListener('click', () => { prefs.tipDismissed = true; savePrefs(); updateTip(); });
  matchMedia('(prefers-color-scheme: dark)').addEventListener?.('change', applyTheme);
  window.addEventListener('offline', () => showToast('You’re offline — changes are saved on this device.'));
  window.addEventListener('online', () => { showToast('Back online.'); scheduleAutoSync(); });
  if ('serviceWorker' in navigator && /^https?:$/.test(location.protocol)) window.addEventListener('load', () => navigator.serviceWorker.register('service-worker.js').catch(() => {}));

  applyTheme(); updateTip();
  render();
  scheduleAutoSync();
})();
