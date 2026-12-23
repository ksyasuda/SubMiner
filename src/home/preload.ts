import { ipcRenderer } from 'electron';
import type {
  HomeAction,
  JellyfinCard,
  HomeUpdate,
  Show,
  Episode,
  EpisodeProgress,
  Details,
  Provider,
  WebTab,
  WatchingItem,
  WatchProgress,
} from './types';

type HomeTitle = Show | JellyfinCard;
type ButtonAction = Extract<HomeAction, string>;

window.addEventListener('DOMContentLoaded', () => {
  const byId = (id: string) => document.getElementById(id)!;
  const grid = byId('grid');
  const sizes = document.querySelectorAll<HTMLButtonElement>('#posterSize button');
  function setPosterSize(size: string) {
    grid.dataset.size = size;
    for (const button of sizes) button.setAttribute('aria-pressed', String(button.value === size));
  }
  const savedSize = localStorage.getItem('home.posterSize');
  setPosterSize(savedSize === 'medium' || savedSize === 'large' ? savedSize : 'small');
  for (const button of sizes) {
    button.onclick = () => {
      setPosterSize(button.value);
      localStorage.setItem('home.posterSize', button.value);
    };
  }
  const search = document.querySelector<HTMLInputElement>('#search')!;
  const filter = document.querySelector<HTMLSelectElement>('#kind')!;
  const progress = document.querySelector<HTMLProgressElement>('footer progress')!;
  const online = document.querySelector<HTMLInputElement>('#online')!;
  const details = byId('details');
  const link = document.querySelector<HTMLDialogElement>('#link')!;
  const shows = new Map<string, Show>();
  const remote = new Map<string, JellyfinCard>();
  const tiles = new Map<string, HTMLElement>();
  const collator = new Intl.Collator(undefined, { numeric: true, sensitivity: 'base' });
  let selected = '';
  let playing = false;
  let feedbackTimer: ReturnType<typeof setTimeout>;
  function notice(text: string, undo?: () => void) {
    const box = byId('feedback');
    box.hidden = false;
    box.textContent = text;
    if (undo) {
      const button = node('button', 'Undo');
      button.onclick = () => {
        undo();
        box.hidden = true;
      };
      box.append(button);
    }
    clearTimeout(feedbackTimer);
    feedbackTimer = setTimeout(() => {
      box.hidden = true;
    }, 6000);
  }
  async function send(action: HomeAction) {
    const playback =
      action === 'open' ||
      (typeof action === 'object' &&
        ('play' in action ||
          'url' in action ||
          'continueWatching' in action ||
          'jellyfinPlay' in action));
    if (playback && playing) return;
    if (playback) {
      playing = true;
      if (action !== 'open') notice('Opening in mpv…');
    }
    try {
      await ipcRenderer.invoke('home:action', action);
      if (playback) byId('feedback').hidden = true;
      return true;
    } catch (error) {
      notice(String(error).split('Error: ').pop() || 'Action failed');
    } finally {
      if (playback) playing = false;
    }
  }
  function node<K extends keyof HTMLElementTagNameMap>(tag: K, text: string) {
    const el = document.createElement(tag);
    el.textContent = text;
    return el;
  }
  const posters = new IntersectionObserver(
    (entries) => {
      for (const entry of entries) {
        if (!entry.isIntersecting) continue;
        const wrap = entry.target;
        posters.unobserve(wrap);
        void ipcRenderer
          .invoke(
            'home:poster',
            wrap.getAttribute('data-key'),
            wrap.hasAttribute('data-season') ? Number(wrap.getAttribute('data-season')) : undefined,
          )
          .then((url: string | null) => {
            if (!url || !wrap.isConnected) return;
            const img = node('img', '');
            img.alt = '';
            img.onerror = () => img.remove();
            img.src = url;
            wrap.append(img);
          });
      }
    },
    { rootMargin: '200px' },
  );
  function poster(show: HomeTitle, season?: number) {
    const wrap = node('div', Array.from(show.title)[0] ?? '▶');
    wrap.className = 'poster';
    wrap.setAttribute('aria-hidden', 'true');
    if (
      'format' in show ||
      show.details?.poster ||
      (season !== undefined && (show.seasonPosters?.[season] || show.seasons?.[season]?.poster))
    ) {
      wrap.dataset.key = show.key;
      if (season !== undefined) wrap.dataset.season = String(season);
      posters.observe(wrap);
    }
    if ('format' in show) wrap.classList.add('jellyfinPoster');
    return wrap;
  }
  function title(show: HomeTitle) {
    if ('format' in show) return show.title;
    return show.details?.name || show.title;
  }
  function timestamp(seconds: number) {
    return Math.floor(seconds / 60) + ':' + String(seconds % 60).padStart(2, '0');
  }
  const hero = byId('hero');
  const watchList = byId('watchList');
  const previous = document.querySelector<HTMLButtonElement>('#previous')!;
  const next = document.querySelector<HTMLButtonElement>('#next')!;
  let watching: WatchingItem[] = [];
  let libraryLoading = true;
  let jellyfinLoading = false;
  const watchCards = new Map<string, ReturnType<typeof createWatchCard>>();
  function updateArrows() {
    const end = watchList.scrollWidth - watchList.clientWidth;
    previous.hidden = next.hidden = end <= 1;
    previous.disabled = watchList.scrollLeft <= 1;
    next.disabled = watchList.scrollLeft >= end - 1;
  }
  previous.onclick = () => watchList.scrollBy({ left: -watchList.clientWidth, behavior: 'smooth' });
  next.onclick = () => watchList.scrollBy({ left: watchList.clientWidth, behavior: 'smooth' });
  watchList.onscroll = updateArrows;
  new ResizeObserver(updateArrows).observe(watchList);
  // The latest playable title fills the hero. The rest share a scrolling row.
  function createWatchCard(show: HomeTitle, item: WatchProgress, featured: boolean) {
    const card = node('div', '');
    const play = node('button', featured ? 'Resume' : '');
    const season = item.season ?? 1;
    const name = title(show);
    const label =
      item.category === 'movie'
        ? 'Movie'
        : item.category === 'special'
          ? 'Special'
          : featured
            ? 'Season ' + season + (item.episode === null ? '' : ', episode ' + item.episode)
            : 'S' + season + (item.episode === null ? '' : ' E' + item.episode);
    const images = [poster(show, season)];
    const status = node(featured ? 'span' : 'small', '');
    const position = node('span', '');
    const bar = node('progress', '');
    bar.setAttribute('aria-label', 'Playback progress');
    play.disabled = !!item.offline;
    const jellyfin = 'format' in show;
    const openTitle = () => (jellyfin ? tab('jellyfin', show.key) : showDetails(show));
    play.onclick = () =>
      send(jellyfin ? { jellyfinPlay: show.key } : { continueWatching: show.key });
    const remove = node('button', featured ? 'Remove' : '×');
    remove.className = 'dismiss';
    remove.title = 'Remove ' + name + ' from Currently Watching';
    remove.setAttribute('aria-label', remove.title);
    remove.hidden = jellyfin;
    remove.onclick = async () => {
      if (!item.session) return;
      const target = { key: show.key, session: item.session };
      if (!(await send({ ...target, dismiss: true }))) return;
      notice('Removed from Currently Watching', () => {
        void send({ ...target, dismiss: false });
      });
    };
    if (featured) {
      const backdrop = poster(show, season);
      backdrop.classList.add('backdrop');
      images.push(backdrop);
      play.className = 'primary';
      const copy = node('div', '');
      copy.append(node('h1', name), node('p', label));
      const description = jellyfin
        ? show.description
        : (show.seasons?.[season] ?? show.details)?.description;
      if (description) {
        const synopsis = node('p', description);
        synopsis.className = 'synopsis';
        copy.append(synopsis);
      }
      const track = node('div', '');
      track.className = 'track';
      track.append(position, bar, status);
      const episodes = node('button', jellyfin ? 'View in Jellyfin' : 'All episodes');
      episodes.id = 'allEpisodes';
      episodes.onclick = openTitle;
      const actions = node('div', '');
      actions.append(play, episodes, remove);
      copy.append(track, actions);
      const cover = node('button', '');
      cover.className = 'heroCover';
      cover.setAttribute('aria-label', 'View ' + name + (jellyfin ? ' in Jellyfin' : ''));
      cover.onclick = openTitle;
      cover.append(images[0]!);
      card.append(backdrop, cover, copy);
    } else {
      images[0]!.append(bar);
      const open = node('button', '');
      open.append(images[0]!, node('b', name), status);
      open.onclick = openTitle;
      play.className = 'watchPlay';
      play.hidden = !!item.offline;
      play.textContent = '▶';
      card.classList.toggle('offline', !!item.offline);
      card.append(open, play, remove);
    }
    return {
      show,
      item,
      featured,
      card,
      update({ start, duration }: WatchProgress) {
        const remaining = Math.ceil((duration - start) / 60);
        const text = item.offline
          ? 'Offline'
          : !start
            ? 'Up next'
            : duration > start
              ? remaining + ' min left'
              : 'Resume at ' + timestamp(start);
        status.textContent = featured ? text : label + ', ' + text.toLowerCase();
        position.textContent = start ? timestamp(start) : '';
        if (featured) play.textContent = start ? 'Resume' : 'Play';
        else {
          play.title = (start ? 'Resume ' : 'Play ') + name + ', ' + label;
          play.setAttribute('aria-label', play.title);
        }
        bar.hidden = !start || !duration;
        bar.max = duration || 1;
        bar.value = start;
      },
      remove() {
        for (const image of images) posters.unobserve(image);
        card.remove();
      },
    };
  }
  function localMatch(card: JellyfinCard) {
    const dated = card.year ? shows.get(card.matchKey + ' ' + card.year) : undefined;
    const local = dated ?? shows.get(card.matchKey);
    if (!local) return;
    const year = local.seriesDetails?.year ?? local.details?.year;
    if (year && card.year && year !== card.year) return;
    if (card.format === 'Series' && (!card.year || (!dated && !year))) return;
    const movie = local.episodes.some((ep) => ep.category === 'movie');
    if (movie === (card.format === 'Movie')) return local;
  }
  function renderWatching() {
    const keep = new Set<string>();
    const targets = new Map<string, WatchProgress>();
    for (const item of watching) {
      if (shows.has(item.key)) targets.set(item.key, item);
    }
    for (const card of remote.values()) {
      if (!card.progress) continue;
      const key = localMatch(card)?.key ?? card.key;
      const local = targets.get(key);
      if (!local || local.offline || local.started < card.progress.started)
        targets.set(key, card.progress);
    }
    const visible = [...targets.values()]
      .filter((item) => !item.dismissed)
      .sort((a, b) => b.started - a.started);
    const latest = visible.find((item) => !item.offline) ?? visible[0];
    for (const item of latest ? [latest, ...visible.filter((other) => other !== latest)] : []) {
      const show = remote.get(item.key) ?? shows.get(item.key)!;
      const featured = item === latest;
      // A new checkpoint should preserve focus and the already decoded poster.
      let entry = watchCards.get(item.key);
      if (
        !entry ||
        entry.show !== show ||
        entry.featured !== featured ||
        entry.item.session !== item.session ||
        entry.item.path !== item.path ||
        entry.item.season !== item.season ||
        entry.item.episode !== item.episode ||
        entry.item.category !== item.category ||
        entry.item.offline !== item.offline
      ) {
        entry?.remove();
        entry = createWatchCard(show, item, featured);
        watchCards.set(item.key, entry);
      }
      entry.update(item);
      const list = featured ? hero : watchList;
      const current = list.children[featured ? 0 : keep.size - 1];
      if (current !== entry.card) list.insertBefore(entry.card, current ?? null);
      keep.add(item.key);
    }
    for (const [key, entry] of watchCards) {
      if (keep.has(key)) continue;
      entry.remove();
      watchCards.delete(key);
    }
    byId('watching').hidden = keep.size < 2;
    // An empty Home only means something once every source has answered.
    const empty = !keep.size && !candidates.some((key) => remote.has(key));
    const loading = libraryLoading || jellyfinLoading;
    byId('loading').hidden = !empty || !loading;
    byId('start').hidden = !empty || loading;
    const setup = byId('jellyfin');
    const container = keep.size ? byId('home') : byId('browse').parentElement!;
    if (setup.parentElement !== container) container.append(setup);
    updateArrows();
  }
  const picks = byId('picks');
  const suggestions = new Map<string, HTMLElement>();
  let localPicks: string[] = [];
  let candidates: string[] = [];
  let capacity = 0;
  function combinePicks() {
    const eligible = new Set(localPicks);
    const additions: string[] = [];
    for (const card of remote.values()) {
      const match = localMatch(card);
      if (card.progress) {
        if (match) eligible.delete(match.key);
      } else if (!match || match.episodes.every((ep) => ep.offline)) additions.push(card.key);
    }
    const local = [...eligible];
    // Keep both sources in the first row even for a large local library.
    const mix = (keys: string[]) => {
      const keep = new Set(keys);
      const ordered = candidates.filter((key) => keep.delete(key));
      const fresh = [...keep];
      for (let i = fresh.length - 1; i > 0; i--) {
        const j = Math.floor(Math.random() * (i + 1));
        [fresh[i], fresh[j]] = [fresh[j]!, fresh[i]!];
      }
      return ordered.concat(fresh);
    };
    const left = mix(local);
    const right = mix(additions);
    candidates = [];
    for (let i = 0; i < Math.max(left.length, right.length); i++) {
      if (left[i]) candidates.push(left[i]!);
      if (right[i]) candidates.push(right[i]!);
    }
    renderPicks();
  }

  function renderPicks() {
    byId('discover').hidden = candidates.length === 0;
    // A newly visible shelf can be used before Chromium delivers its first resize.
    if (candidates.length && picks.clientWidth)
      capacity = getComputedStyle(picks).gridTemplateColumns.split(' ').length;
    byId('shuffle').hidden = candidates.length <= capacity;
    const keys = candidates.slice(0, capacity).filter((key) => shows.has(key) || remote.has(key));
    for (const key of suggestions.keys()) {
      if (!keys.includes(key)) removeTile(key, suggestions);
    }
    renderTiles(
      picks,
      suggestions,
      keys.map((key) => remote.get(key) ?? shows.get(key)!),
    );
  }
  byId('shuffle').onclick = () => {
    // Cycle through the shuffled library before repeating a title.
    candidates = candidates.slice(capacity).concat(candidates.slice(0, capacity));
    renderPicks();
  };
  new ResizeObserver(renderPicks).observe(picks);
  const seasonPicker = document.querySelector<HTMLSelectElement>('#season')!;
  const picker = document.querySelector<HTMLDialogElement>('#picker')!;
  const query = document.querySelector<HTMLInputElement>('#matchQuery')!;
  const provider = document.querySelector<HTMLSelectElement>('#provider')!;
  const matches = byId('matches');
  const matchStatus = byId('matchStatus');
  let revision = 0;
  function clearResults() {
    ++revision;
    void send('cancel-search');
    matches.replaceChildren();
    matchStatus.textContent = '';
    query.placeholder = linkingEpisodes
      ? 'Series title or tv/123'
      : provider.value === 'tmdb'
        ? 'Title, tv/123 or movie/123'
        : 'Title or #123';
  }
  provider.onchange = query.oninput = clearResults;
  picker.onclose = () => {
    // The close event can arrive after the next search has opened.
    if (!picker.open) clearResults();
  };
  function scope() {
    return Number(seasonPicker.value) > 1 ? Number(seasonPicker.value) : 1;
  }
  let assigningSeason = 1;
  const tmdbSeason = document.querySelector<HTMLInputElement>('#tmdbSeason')!;
  const firstEpisode = document.querySelector<HTMLInputElement>('#firstEpisode')!;
  let linkingEpisodes = false;
  function openPicker(episodes: boolean) {
    linkingEpisodes = episodes;
    const show = shows.get(selected)!;
    assigningSeason = scope();
    const link = show.episodeTitles?.[assigningSeason];
    byId('pickerTitle').textContent = episodes ? 'Link episode titles' : 'Link metadata';
    byId('episodeOptions').hidden = !episodes;
    byId('resetEpisodes').hidden = !link?.manual;
    firstEpisode.disabled = tmdbSeason.disabled = !episodes;
    firstEpisode.value = String(link?.firstEpisode ?? 1);
    tmdbSeason.value = String(link?.season ?? assigningSeason);
    provider.hidden = episodes;
    query.value = episodes
      ? show.seriesDetails?.name || show.details?.name || show.title
      : show.title;
    provider.value =
      episodes || (show.seasons?.[assigningSeason] ?? show.details)?.kind === 'live_action'
        ? 'tmdb'
        : 'anilist';
    byId('matchSource').textContent = episodes
      ? `Fill missing titles for “${show.title}” season ${assigningSeason} from TMDB. The show link stays unchanged.`
      : 'Link “' +
        show.title +
        '”' +
        (assigningSeason > 1 ? ' season ' + assigningSeason : '') +
        ' in Home and Stats.';
    clearResults();
    picker.showModal();
    query.select();
  }
  byId('chooseMatch').onclick = () => openPicker(false);
  byId('linkEpisodes').onclick = () => openPicker(true);
  byId('resetEpisodes').onclick = async () => {
    clearResults();
    if (
      await send({
        episodeLink: selected,
        season: assigningSeason,
        tmdbSeason: assigningSeason,
        firstEpisode: 1,
        choice: null,
      })
    )
      picker.close();
  };
  byId('resetMatch').onclick = () => send({ assign: selected, choice: null, season: scope() });
  byId('matchForm').onsubmit = async (e) => {
    e.preventDefault();
    clearResults();
    const sequence = revision;
    const request: HomeAction = {
      match: selected,
      provider: provider.value as Provider,
      query: query.value,
    };
    matchStatus.textContent = 'Searching…';
    try {
      const hits: (Details & { choice: string })[] = await ipcRenderer.invoke(
        'home:action',
        request,
      );
      if (sequence !== revision) return;
      const choices = linkingEpisodes ? hits.filter((hit) => hit.format === 'TV') : hits;
      matchStatus.textContent = choices.length
        ? 'Select a result to save the link.'
        : 'No results. Try another title or ID.';
      for (const hit of choices) {
        const button = node('button', hit.name);
        button.append(
          node('span', [hit.format, hit.year, '#' + hit.providerId].filter(Boolean).join(' · ')),
        );
        button.title = hit.description ?? hit.name;
        button.onclick = async () => {
          if (linkingEpisodes && (!tmdbSeason.reportValidity() || !firstEpisode.reportValidity()))
            return;
          const assignment: HomeAction = linkingEpisodes
            ? {
                episodeLink: request.match,
                season: assigningSeason,
                tmdbSeason: tmdbSeason.valueAsNumber,
                firstEpisode: firstEpisode.valueAsNumber,
                choice: hit.choice,
              }
            : {
                assign: request.match,
                choice: hit.choice,
                season: assigningSeason,
              };
          const attempt = ++revision;
          try {
            button.disabled = true;
            if (linkingEpisodes) matchStatus.textContent = 'Checking TMDB episode numbers…';
            await ipcRenderer.invoke('home:action', assignment);
            if (attempt === revision) picker.close();
          } catch (error) {
            button.disabled = false;
            if (attempt !== revision) return;
            matchStatus.textContent =
              String(error).split('Error: ').pop() || 'Could not apply this link.';
          }
        };
        matches.append(button);
      }
    } catch (error) {
      if (sequence === revision)
        matchStatus.textContent = String(error).split('Error: ').pop() || 'Search failed.';
    }
  };
  function section(ep: Episode) {
    if (ep.category === 'movie' || ep.category === 'credits') return ep.category;
    return String(ep.category === 'special' ? 0 : (ep.season ?? 1));
  }
  function seasons(show: Show) {
    const order = (value: string) =>
      value === 'credits'
        ? 10003
        : value === 'movie'
          ? 10002
          : value === '0'
            ? 10001
            : Number(value);
    return [...new Set(show.episodes.map(section))].sort((a, b) => order(a) - order(b));
  }
  function describe(show: Show, compact = false) {
    const n = show.episodes.filter((ep) => ep.category !== 'credits').length;
    const parts = seasons(show).filter((value) => value !== 'credits' && value !== 'movie');
    return [
      show.episodes.every((ep) => ep.offline) && 'Offline',
      parts.length > 1
        ? parts.length + ' seasons'
        : parts[0] === '0'
          ? 'Specials'
          : parts[0] && show.episodes[0]?.season && 'S' + parts[0],
      compact
        ? null
        : show.details?.kind === 'anime'
          ? 'Anime'
          : show.details?.kind === 'live_action'
            ? 'Live action'
            : null,
      (!compact && show.details?.format) ||
        (show.episodes.some((ep) => ep.category === 'movie') ? 'Movie' : null),
      n + (n === 1 ? ' file' : ' files'),
    ]
      .filter(Boolean)
      .join(' · ');
  }
  function sectionName(value: string) {
    if (value === 'credits') return 'Opening & ending credits';
    if (value === 'movie') return 'Movies';
    if (value === '0') return 'Specials';
    return 'Season ' + value;
  }
  function episodesIn(show: Show, part: string) {
    return show.episodes
      .filter((ep) => section(ep) === part)
      .sort(
        (a, b) =>
          (a.episode ?? Infinity) - (b.episode ?? Infinity) || collator.compare(a.path, b.path),
      );
  }
  const playShow = document.querySelector<HTMLButtonElement>('#playShow')!;
  function renderPlayShow(show: Show) {
    const progress = watching.find((item) => item.key === show.key);
    const first = seasons(show)[0];
    const target =
      progress ?? (first && first !== 'credits' ? episodesIn(show, first)[0] : undefined);
    playShow.hidden = !target;
    if (!target) return;
    const number =
      target.category === 'episode' && target.episode !== null
        ? ' S' + (target.season ?? 1) + ' E' + target.episode
        : target.category === 'special'
          ? ' special ' + (target.episode ?? '')
          : '';
    const label = progress?.start
      ? 'Resume' + number + ' at ' + timestamp(progress.start)
      : 'Play' + number;
    playShow.textContent = '▶  ' + label + (target.offline ? ' · Offline' : '');
    playShow.disabled = !!target.offline;
    playShow.onclick = () =>
      send(progress ? { continueWatching: show.key } : { play: target.path });
  }
  const episodeProgress = new Map<string, EpisodeProgress>();
  const episodeRows = new Map<string, { button: HTMLButtonElement; restart: HTMLButtonElement }>();
  function updateEpisodeRow(button: HTMLButtonElement, restart: HTMLButtonElement) {
    const state = episodeProgress.get(button.value);
    restart.hidden = typeof state !== 'object';
    button.querySelector('small')?.remove();
    if (!state) return;
    if (state === 'completed') {
      button.append(node('small', '✓ Watched'));
      return;
    }
    const status = node('small', 'In progress · ' + timestamp(state.start));
    status.className = 'inProgress';
    if (state.duration > 0) {
      const bar = node('progress', '');
      bar.max = state.duration;
      bar.value = state.start;
      bar.setAttribute('aria-hidden', 'true');
      status.prepend(bar);
    }
    button.append(status);
  }
  function renderEpisodes(show: Show) {
    const sorted = episodesIn(show, seasonPicker.value);
    const link = show.episodeTitles?.[scope()];
    byId('linkEpisodes').hidden = !sorted.some(
      (ep) => ep.category === 'episode' && ep.episode && !ep.label,
    );
    byId('linkEpisodes').textContent = link?.tmdbId
      ? `Titles · TMDB #${link.tmdbId} · S${link.season}`
      : 'Link episode titles';
    byId('episodeTitle').textContent =
      Number(seasonPicker.value) > 0 ? 'Episodes' : sectionName(seasonPicker.value);
    episodeRows.clear();
    byId('episodes').replaceChildren(
      ...sorted.map((ep) => {
        const label =
          ep.label ||
          (ep.category === 'episode' && ep.episode !== null
            ? show.episodeTitles?.[ep.season ?? 1]?.titles[ep.episode]
            : undefined);
        const numbered =
          ep.episode !== null && ep.category !== 'movie' && ep.category !== 'credits';
        const fallback = numbered ? 'Episode ' + ep.episode : ep.path.split(/[\\/]/).pop();
        const button = node('button', label || fallback || ep.path);
        button.title = button.value = ep.path;
        button.prepend(
          node('span', ep.offline ? 'Offline' : numbered && label ? '▶ ' + ep.episode : '▶'),
        );
        button.onclick = () => send({ play: ep.path });
        button.disabled = Boolean(ep.offline);
        const restart = node('button', 'Play from beginning');
        restart.className = 'restart';
        restart.setAttribute(
          'aria-label',
          'Play from beginning: ' + (label || fallback || ep.path),
        );
        restart.onclick = () => send({ play: ep.path, fromBeginning: true });
        restart.disabled = button.disabled;
        episodeRows.set(ep.path, { button, restart });
        updateEpisodeRow(button, restart);
        const row = node('div', '');
        row.append(button, restart);
        return row;
      }),
    );
  }
  const back = byId('detailsBack');
  const synopsis = byId('synopsis');
  const more = byId('more');
  let origin: 'home' | 'library' = 'library';
  let originScroll = 0;

  function expandSynopsis(expanded: boolean) {
    synopsis.classList.toggle('expanded', expanded);
    more.setAttribute('aria-expanded', String(expanded));
    more.textContent = expanded ? 'Show less' : 'Read more';
  }
  more.onclick = () => expandSynopsis(!synopsis.classList.contains('expanded'));
  function measureSynopsis() {
    more.hidden =
      !synopsis.classList.contains('expanded') && synopsis.scrollHeight <= synopsis.clientHeight;
  }
  new ResizeObserver(measureSynopsis).observe(synopsis);

  function showDetails(show: Show) {
    const progress = watching.find((item) => item.key === show.key);
    const initialPart = progress
      ? section(progress)
      : selected === show.key
        ? seasonPicker.value
        : '';
    origin = byId('library').hidden ? 'home' : 'library';
    originScroll = window.scrollY;
    byId(origin).hidden = true;
    back.textContent = origin === 'home' ? '← Back to Home' : '← Back to Library';
    details.hidden = false;
    selected = show.key;
    expandSynopsis(false);
    renderDetails(show, initialPart);
    window.scrollTo(0, 0);
    back.focus({ preventScroll: true });
  }
  function returnFromDetails() {
    details.hidden = true;
    byId(origin).hidden = false;
    window.scrollTo(0, originScroll);
    const entry = watchCards.get(selected);
    const target =
      origin === 'library'
        ? tiles.get(selected)
        : (suggestions.get(selected) ??
          entry?.card.querySelector<HTMLButtonElement>(entry.featured ? '#allEpisodes' : 'button'));
    (target ?? byId(origin + 'Tab')).focus({ preventScroll: true });
  }
  back.onclick = returnFromDetails;
  window.addEventListener('keydown', (event) => {
    if (event.key === 'Escape' && !details.hidden && !document.querySelector('dialog[open]'))
      returnFromDetails();
  });

  function renderDetails(show: Show, part = seasonPicker.value) {
    function renderSection() {
      const season = scope();
      const detailsForSeason = show.seasons?.[season];
      const currentShow = detailsForSeason ? { ...show, details: detailsForSeason } : show;
      const artwork = byId('artwork');
      for (const prior of artwork.children) posters.unobserve(prior);
      const artworkSeason = seasonPicker.value === '0' ? 0 : season;
      const backdrop = poster(currentShow, artworkSeason);
      backdrop.classList.add('backdrop');
      artwork.replaceChildren(backdrop, poster(currentShow, artworkSeason));
      byId('showTitle').textContent = title(currentShow);
      byId('showMeta').textContent = describe(currentShow);
      const description = currentShow.details?.description ?? '';
      if (synopsis.textContent !== description) {
        synopsis.textContent = description;
        expandSynopsis(false);
      }
      measureSynopsis();
      const match = season > 1 ? detailsForSeason : show.details;
      byId('resetMatch').hidden = !match?.manual;
      const source = match?.kind === 'anime' ? 'AniList' : 'TMDB';
      byId('chooseMatch').textContent =
        (match?.providerId ? 'Change ' + source + ' #' + match.providerId : 'Link metadata') +
        (season > 1 ? ' · Season ' + season : '');
      renderEpisodes(show);
    }
    renderPlayShow(show);
    const parts = seasons(show);
    seasonPicker.replaceChildren(...parts.map((n) => new Option(sectionName(n), n)));
    if (parts.includes(part)) seasonPicker.value = part;
    seasonPicker.hidden = parts.length < 2;
    seasonPicker.onchange = renderSection;
    renderSection();
  }
  function removeTile(key: string, list = tiles) {
    const tile = list.get(key);
    const image = tile?.querySelector('.poster');
    if (image) posters.unobserve(image);
    tile?.remove();
    list.delete(key);
  }
  function renderTiles(
    container: HTMLElement,
    list: Map<string, HTMLElement>,
    visible: HomeTitle[],
  ) {
    for (const [index, show] of visible.entries()) {
      let tile = list.get(show.key);
      if (!tile) {
        const open = node('button', '');
        const jellyfin = 'format' in show;
        const caption = jellyfin
          ? [show.format, show.year].filter(Boolean).join(' · ')
          : describe(show, true);
        open.title = title(show) + ' · ' + (jellyfin ? 'Jellyfin' : describe(show));
        open.append(poster(show), node('b', title(show)), node('small', caption));
        open.onclick = () => (jellyfin ? tab('jellyfin', show.key) : showDetails(show));
        tile = open;
        if (jellyfin) {
          tile = node('div', '');
          const play = node('button', '▶');
          play.className = 'watchPlay';
          play.title = 'Play ' + show.title;
          play.setAttribute('aria-label', play.title);
          play.onclick = () => send({ jellyfinPlay: show.key });
          tile.append(open, play);
        }
        list.set(show.key, tile);
      }
      const current = container.children[index];
      if (current !== tile) container.insertBefore(tile, current ?? null);
    }
  }
  function render() {
    const text = search.value.trim().toLowerCase();
    const visible = [...shows.values()]
      .filter(
        (show) =>
          (!filter.value || (show.details?.kind ?? 'unknown') === filter.value) &&
          (title(show) + ' ' + show.title).toLowerCase().includes(text),
      )
      .sort((a, b) => collator.compare(title(a), title(b)));
    const keep = new Set(visible.map((show) => show.key));
    for (const key of tiles.keys()) {
      if (!keep.has(key)) removeTile(key);
    }
    renderTiles(grid, tiles, visible);
    byId('empty').hidden = visible.length > 0;
    if (shows.size && !visible.length) byId('empty').textContent = 'No matching titles';
  }
  // The native child view stacks above DOM dialogs and playback notices.
  const webNames = {
    jellyfin: 'Jellyfin',
    youtube: 'YouTube',
    stats: 'Stats',
    settings: 'Settings',
  };
  let webTab: WebTab | null = null;
  let jellyfinDetails: string | undefined;
  function syncWebTab() {
    const visible = !link.open && byId('feedback').hidden && byId('retry').hidden;
    if (!visible && byId('retry').hidden) byId('webStatus').textContent = '';
    void send({ webTab: visible ? webTab : null, jellyfinDetails });
    if (visible) jellyfinDetails = undefined;
  }
  const overlays = new MutationObserver(() => {
    if (webTab) syncWebTab();
  });
  overlays.observe(link, { attributeFilter: ['open'] });
  overlays.observe(byId('feedback'), { attributeFilter: ['hidden'] });
  function tab(page: 'home' | 'library' | WebTab, detailsKey?: string) {
    jellyfinDetails = detailsKey;
    webTab = page === 'home' || page === 'library' ? null : page;
    details.hidden = true;
    byId('home').hidden = page !== 'home';
    byId('library').hidden = page !== 'library';
    byId('web').hidden = !webTab;
    if (page === 'home') {
      renderPicks();
      void send('refresh-jellyfin');
    }
    byId('webStatus').textContent = webTab ? 'Opening ' + webNames[webTab] + '…' : '';
    byId('retry').hidden = true;
    for (const item of document.querySelectorAll('nav button'))
      item.removeAttribute('aria-current');
    byId(page + 'Tab').setAttribute('aria-current', 'page');
    byId('preferences').hidden = page !== 'library' || Boolean(byId('folders').childElementCount);
    window.scrollTo(0, 0);
    syncWebTab();
  }
  byId('homeBrand').onclick = byId('homeTab').onclick = () => tab('home');
  byId('libraryTab').onclick = byId('browse').onclick = () => tab('library');
  byId('jellyfinTab').onclick = () => tab('jellyfin');
  byId('youtubeTab').onclick = () => tab('youtube');
  byId('statsTab').onclick = () => tab('stats');
  byId('settingsTab').onclick = () => tab('settings');
  const jellyfinRetry = document.querySelector<HTMLButtonElement>('#jellyfinRetry')!;
  jellyfinRetry.onclick = () => {
    // The next jellyfinCards update reports the outcome.
    jellyfinRetry.disabled = true;
    void send('refresh-jellyfin');
  };
  byId('retry').onclick = () => webTab && tab(webTab);
  byId('foldersButton').onclick = () => {
    const panel = byId('preferences');
    panel.hidden = !panel.hidden;
    if (!panel.hidden) panel.scrollIntoView({ block: 'center' });
  };
  byId('startAdd').onclick = () => {
    tab('library');
    void send('add');
  };
  byId('address').onsubmit = (event) => {
    event.preventDefault();
    const input = document.querySelector<HTMLInputElement>('#url')!;
    link.close();
    void send({ url: input.value });
    input.value = '';
  };
  for (const button of document.querySelectorAll<HTMLButtonElement>('[data-action]')) {
    const action = button.dataset.action as ButtonAction | 'paste';
    button.onclick = () => (action === 'paste' ? link.showModal() : send(action));
  }
  search.oninput = filter.onchange = render;
  online.onchange = () => send({ online: online.checked });
  let foldersKey = '';
  ipcRenderer.on('home:update', (_, event: HomeUpdate) => {
    if (event.type === 'jellyfin') {
      byId('jellyfinTab').hidden = !event.enabled;
      byId('jellyfin').hidden = event.enabled;
      if (!event.enabled && webTab === 'jellyfin') tab('home');
      if (event.enabled && webTab === 'jellyfin' && !byId('retry').hidden) {
        byId('retry').hidden = true;
        byId('webStatus').textContent = 'Opening Jellyfin…';
        syncWebTab();
      }
    } else if (event.type === 'webFailed') {
      if (webTab !== event.tab) return;
      byId('webStatus').textContent = event.message;
      byId('retry').hidden = false;
    } else if (event.type === 'episodeProgress') {
      if (event.reset) episodeProgress.clear();
      for (const [file, state] of event.changes) {
        if (state) episodeProgress.set(file, state);
        else episodeProgress.delete(file);
      }
      for (const [file, { button, restart }] of episodeRows) {
        if (event.reset || event.changes.has(file)) updateEpisodeRow(button, restart);
      }
    } else if (event.type === 'watching') {
      watching = event.items;
      renderWatching();
      const current = shows.get(selected);
      if (current && !details.hidden) renderPlayShow(current);
    } else if (event.type === 'discover') {
      localPicks = event.keys;
      combinePicks();
    } else if (event.type === 'jellyfinCards') {
      jellyfinLoading = event.state === 'loading';
      byId('jellyfinDown').hidden = event.state !== 'failed';
      jellyfinRetry.disabled = false;
      const keep = new Set(event.cards.map((card) => card.key));
      for (const key of remote.keys()) {
        if (!keep.has(key)) {
          remote.delete(key);
          removeTile(key, suggestions);
        }
      }
      for (const card of event.cards) {
        const prior = remote.get(card.key);
        if (
          prior &&
          prior.title === card.title &&
          prior.description === card.description &&
          prior.format === card.format &&
          prior.year === card.year &&
          prior.matchKey === card.matchKey
        ) {
          prior.progress = card.progress;
          continue;
        }
        remote.set(card.key, card);
        removeTile(card.key, suggestions);
      }
      combinePicks();
      renderWatching();
    } else if (event.type === 'shows') {
      if (event.reset) shows.clear();
      for (const show of event.shows) {
        shows.set(show.key, show);
        removeTile(show.key);
        removeTile(show.key, suggestions);
        if (!details.hidden && selected === show.key) renderDetails(show);
      }
      render();
      if (!event.reset) {
        if (remote.size) combinePicks();
        else renderPicks();
      }
      if (!details.hidden && !shows.has(selected)) {
        picker.close();
        returnFromDetails();
      }
      if (
        !event.reset &&
        (remote.size || watching.some((item) => event.shows.some((show) => show.key === item.key)))
      )
        renderWatching();
    } else {
      const {
        folders,
        files,
        online: enabled,
        scanning,
        pending,
        showMetadataProgress,
        total,
        warnings,
        artwork,
      } = event.status;
      online.checked = enabled;
      byId('startAdd').hidden = !!folders.length;
      byId('browse').hidden = !folders.length;
      byId('startTitle').textContent = folders.length
        ? 'Pick from your library'
        : 'Build a library';
      byId('startText').textContent = folders.length
        ? 'Shows you start appear here so you can pick up where you left off.'
        : 'Choose your video folders. SubMiner groups episodes by show and keeps your place.';
      if (foldersKey !== JSON.stringify(folders)) {
        foldersKey = JSON.stringify(folders);
        byId('folders').replaceChildren(
          ...folders.map((path) => {
            const row = node('div', path);
            row.className = 'folder';
            const remove = node('button', 'Remove');
            remove.onclick = () => send({ remove: path });
            row.append(remove);
            return row;
          }),
        );
      }
      byId('warnings').textContent = warnings.join(' ');
      byId('scan').toggleAttribute('disabled', scanning);
      byId('chooseMatch').toggleAttribute('disabled', scanning);
      byId('linkEpisodes').toggleAttribute('disabled', scanning);
      byId('resetMatch').toggleAttribute('disabled', scanning);
      const count =
        files +
        (files === 1 ? ' video' : ' videos') +
        ' · ' +
        total +
        (total === 1 ? ' title' : ' titles');
      let status = count;
      if (!folders.length) status = 'No library folders';
      else if (artwork?.total) status += ` · Local artwork ${artwork.done} / ${artwork.total}`;
      else if (scanning) status = 'Scanning folders · ' + count;
      else if (showMetadataProgress) status += ` · Metadata ${total - pending} / ${total}`;
      else if (pending) status += ' · Updating metadata';
      else if (!warnings.length) status += enabled ? ' · Up to date' : ' · Local only';
      byId('status').textContent = status;
      progress.hidden = !scanning && !showMetadataProgress;
      progress.max = artwork?.total || total || 1;
      if (artwork?.total) progress.value = artwork.done;
      else if (scanning) progress.removeAttribute('value');
      else progress.value = total - pending;
      if (!shows.size)
        byId('empty').textContent = scanning
          ? 'Looking for videos…'
          : folders.length
            ? 'No videos found in these folders.'
            : 'Add a folder to discover shows and episodes.';
    }
  });
  async function importDismissals() {
    const prefix = 'home.dismissed.';
    const entries: [string, string][] = [];
    for (const name of Object.keys(localStorage)) {
      if (!name.startsWith(prefix)) continue;
      const session = localStorage.getItem(name);
      if (session) entries.push([name.slice(prefix.length), session]);
    }
    if (!entries.length) return;
    const action: HomeAction = { importDismissals: entries };
    const saved: string[] = await ipcRenderer.invoke('home:action', action);
    for (const key of saved) localStorage.removeItem(prefix + key);
  }
  void importDismissals()
    .catch(() => notice('Could not import hidden shows. Home will retry next time.'))
    .finally(async () => {
      // Saved shows and watch history are sent before this resolves.
      await send('ready');
      libraryLoading = false;
      renderWatching();
    });
});
