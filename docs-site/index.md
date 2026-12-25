---
layout: home
markdownStyles: false

title: Set up Yomitan and Anki in mpv
description: Set up Yomitan in mpv, look up Japanese subtitles, and mine Anki cards with audio and screenshots. Find guides for Windows, macOS, and Linux.

hero:
  name: SubMiner
  text: Make your first Anki card
  tagline: Look up Japanese subtitles with Yomitan and make Anki cards with audio and screenshots from the scene.
  platforms: Windows · macOS · Linux
  image:
    src: /assets/SubMiner.png
    alt: SubMiner logo
  actions:
    - theme: brand
      text: Install
      link: /installation
    - theme: alt
      text: Your first card
      link: /first-card

# Rendered below "How it fits together"; VitePress always puts `features` first.
guides:
  - icon:
      src: /assets/library.svg
      alt: Video library icon
    title: Home & Local Library
    details: Browse your video folders and resume shows where you left off. Play them in mpv with your existing setup.
    link: /home
    linkText: Explore Home
  - icon:
      src: /assets/yomitan-icon.svg
      alt: Yomitan logo
    title: Yomitan Integration
    details: Hover over a word to see its reading and definition in Yomitan. You can also use Hachidori.
    link: /mpv-yomitan
    linkText: Set up Yomitan
  - icon:
      src: /assets/anki-card.svg
      alt: Anki card icon
    title: Anki Card Mining
    details: Save a word or a whole sentence to Anki with the subtitle, dialogue audio, and a screenshot from the scene.
    link: /anki-integration
    linkText: Anki integration
  - icon:
      src: /assets/highlight.svg
      alt: Highlight icon
    title: Reading Annotations
    details: Highlight words by frequency or JLPT level, recognize character names, and spot lines with one new word.
    link: /subtitle-annotations
    linkText: Annotation details
  - icon:
      src: /assets/subtitle-download.svg
      alt: Subtitle download icon
    title: Subtitle Download & Sync
    details: Download a track from Jimaku or TsukiHime, then align it to another track or the dialogue.
    link: /subtitle-sync
    linkText: How to sync subtitles
  - icon:
      src: /assets/subtitle-generation.svg
      alt: Microphone with an audio waveform
    title: Subtitle Generation
    details: No Japanese subtitles? Use Whisper on your computer to transcribe the dialogue and load the subtitles in mpv.
    link: /subtitle-generation
    linkText: Set up Whisper
  - icon:
      src: /assets/tokenization.svg
      alt: Tracking chart icon
    title: Immersion Tracking
    details: Track watch time and vocabulary growth in a local dashboard. Search past subtitles to mine words you missed.
    link: /immersion-tracking
    linkText: Explore the dashboard
  - icon:
      src: /assets/video.svg
      alt: YouTube play button
    title: YouTube Playback
    details: Open a YouTube link or search from the launcher. SubMiner loads Japanese captions so you can look up words in mpv.
    link: /youtube-integration
    linkText: Set up YouTube
  - icon:
      src: /assets/jellyfin.svg
      alt: Jellyfin logo
    title: Jellyfin Integration
    details: Browse your library or cast an episode from a Jellyfin client. Look up words and mine cards as you stream.
    link: /jellyfin-integration
    linkText: Connect Jellyfin
---

<script setup>
import { withBase } from 'vitepress';
import { VPFeatures } from 'vitepress/theme';

const demoAssetVersion = '20260819-1';
</script>

<div class="landing-shell">
  <section class="workflow-section">
    <h2>How it fits together</h2>
    <div class="workflow-steps">
      <a class="workflow-step" :href="withBase('/usage')" style="animation-delay: 0ms">
        <div class="step-number">01</div>
        <div class="step-title">Start</div>
        <div class="step-desc">Open a video with Japanese subtitles in mpv.</div>
        <div class="step-link">Play a video <span class="vpi-arrow-right" aria-hidden="true" /></div>
      </a>
      <div class="workflow-connector" aria-hidden="true"></div>
      <a class="workflow-step" :href="withBase('/mpv-yomitan')" style="animation-delay: 60ms">
        <div class="step-number">02</div>
        <div class="step-title">Lookup</div>
        <div class="step-desc">Hover a word to see its reading and definition.</div>
        <div class="step-link">Set up lookups <span class="vpi-arrow-right" aria-hidden="true" /></div>
      </a>
      <div class="workflow-connector" aria-hidden="true"></div>
      <a class="workflow-step" :href="withBase('/mining-workflow')" style="animation-delay: 120ms">
        <div class="step-number">03</div>
        <div class="step-title">Mine</div>
        <div class="step-desc">Add the word from the popup or mine the whole line as a sentence card.</div>
        <div class="step-link">Make cards <span class="vpi-arrow-right" aria-hidden="true" /></div>
      </a>
      <div class="workflow-connector" aria-hidden="true"></div>
      <a class="workflow-step" :href="withBase('/anki-integration')" style="animation-delay: 180ms">
        <div class="step-number">04</div>
        <div class="step-title">Enrich</div>
        <div class="step-desc">SubMiner fills in the audio clip, the sentence, and a screenshot from that moment.</div>
        <div class="step-link">Fill in cards <span class="vpi-arrow-right" aria-hidden="true" /></div>
      </a>
      <div class="workflow-connector" aria-hidden="true"></div>
      <a class="workflow-step" :href="withBase('/immersion-tracking')" style="animation-delay: 240ms">
        <div class="step-number">05</div>
        <div class="step-title">Track</div>
        <div class="step-desc">Review past sessions and word trends, and mine anything you missed the first time.</div>
        <div class="step-link">See your stats <span class="vpi-arrow-right" aria-hidden="true" /></div>
      </a>
    </div>
  </section>

  <section class="guides-section">
    <h2>Guides by feature</h2>
    <VPFeatures :features="$frontmatter.guides" />
  </section>

  <section class="demo-section">
    <h2>See it in action</h2>
    <p>Recorded from an actual playback session: subtitle hover, lookup, and the card that comes out the other end.</p>
    <div class="demo-window">
      <div class="demo-window__bar">
        <span class="demo-window__dot"></span>
        <span class="demo-window__dot"></span>
        <span class="demo-window__dot"></span>
        <span class="demo-window__title">subminer -- playback</span>
      </div>
      <video controls playsinline preload="none" :poster="withBase(`/assets/minecard-poster.jpg?v=${demoAssetVersion}`)">
        <source :src="withBase(`/assets/minecard.webm?v=${demoAssetVersion}`)" type="video/webm" />
        <source :src="withBase(`/assets/minecard.mp4?v=${demoAssetVersion}`)" type="video/mp4" />
        <a :href="withBase(`/assets/minecard.mp4?v=${demoAssetVersion}`)" target="_blank" rel="noreferrer">Open the demo video</a>
      </video>
    </div>
  </section>
</div>

<style>
.VPHome .VPHero .text {
  line-height: 1.3;
}

.landing-shell {
  max-width: 1280px;
  margin: 0 auto;
  padding: 0.5rem 24px 4rem;
}

.landing-shell,
.landing-shell .step-title,
.landing-shell section > h2 {
  font-family: var(--tui-font-mono);
}

.VPHome :deep(.VPFeature),
.VPHome :deep(.VPButton),
.landing-shell .workflow-step,
.landing-shell .demo-window,
.landing-shell .demo-window__bar {
  border-radius: 8px;
}

.step-title,
.step-number {
  font-family: var(--tui-font-mono);
  letter-spacing: -0.01em;
}

@media (min-width: 640px) {
  .landing-shell {
    padding-inline: 48px;
  }
}

@media (min-width: 960px) {
  .landing-shell {
    padding-inline: 64px;
  }
}

/* === Workflow === */
.workflow-section {
  margin: 2.4rem auto 0;
  padding: 0;
}

.landing-shell section > h2 {
  font-size: 1.45rem;
  font-weight: 600;
  line-height: 1.35;
  letter-spacing: -0.01em;
  margin-bottom: 1rem;
  padding-bottom: 4px;
}

.landing-shell section > h2::after {
  content: '';
  display: block;
  margin-top: 6px;
  height: 1px;
  background: repeating-linear-gradient(
    to right,
    var(--vp-c-divider) 0,
    var(--vp-c-divider) 1ch,
    transparent 1ch,
    transparent 1.5ch
  );
}

.workflow-steps {
  display: flex;
  align-items: stretch;
  gap: 0;
  border: 1px solid var(--vp-c-divider);
  border-radius: 8px;
  overflow: hidden;
}

.workflow-step {
  flex: 1;
  display: flex;
  flex-direction: column;
  align-items: flex-start;
  padding: 1.2rem 1.25rem;
  background: var(--vp-c-bg-soft);
  animation: step-enter 400ms ease-out both;
  position: relative;
  transition: background 180ms ease;
}

.workflow-step:hover {
  background: var(--tui-step-hover-bg);
}

.workflow-step:focus-visible {
  outline: 2px solid var(--vp-c-brand-1);
  outline-offset: -2px;
}

.workflow-step:hover .step-number {
  color: var(--vp-c-brand-1);
  text-shadow: 0 0 12px var(--tui-step-hover-glow);
}

.workflow-connector {
  width: 1px;
  background: var(--vp-c-divider);
  flex-shrink: 0;
}

.workflow-step .step-number {
  display: inline-block;
  font-size: 0.7rem;
  font-weight: 700;
  letter-spacing: 0.05em;
  color: var(--vp-c-text-3);
  margin-bottom: 0.5rem;
  font-variant-numeric: tabular-nums;
  transition: color 180ms ease, text-shadow 180ms ease;
}

.workflow-step .step-number::before {
  content: '$ ';
  color: var(--vp-c-text-3);
}

.workflow-step .step-title {
  font-weight: 600;
  font-size: 1rem;
  margin-bottom: 0.35rem;
}

.workflow-step .step-desc {
  font-size: 0.85rem;
  color: var(--vp-c-text-2);
  line-height: 1.5;
}

.workflow-step .step-link {
  display: flex;
  align-items: center;
  gap: 6px;
  margin-top: auto;
  padding-top: 0.75rem;
  font-size: 0.8rem;
  font-weight: 500;
  color: var(--vp-c-brand-1);
}

.workflow-step:hover .step-link {
  text-decoration: underline;
  text-underline-offset: 3px;
}

/* === Guides === */
.guides-section {
  margin-top: 3rem;
}

.guides-section .VPFeatures {
  padding: 0;
  font-family: var(--tui-font-body);
}

@keyframes step-enter {
  from {
    opacity: 0;
    transform: translateY(10px);
  }
  to {
    opacity: 1;
    transform: translateY(0);
  }
}

@media (max-width: 960px) {
  .workflow-steps {
    display: grid;
    grid-template-columns: repeat(2, 1fr);
    gap: 1px;
    background: var(--vp-c-divider);
  }
  .workflow-step {
    min-width: 0;
  }
  .workflow-step:last-child {
    grid-column: 1 / -1;
  }
  .workflow-connector {
    display: none;
  }
}

@media (max-width: 640px) {
  .workflow-steps {
    grid-template-columns: 1fr;
  }
  .workflow-step:last-child {
    grid-column: auto;
  }
}

/* === Demo === */
.demo-section {
  max-width: 960px;
  margin: 3rem auto 0;
  padding: 0;
}

.demo-section p {
  color: var(--vp-c-text-2);
  margin: 0 0 1.2rem;
  line-height: 1.6;
}

.demo-window {
  border: 1px solid var(--vp-c-divider);
  border-radius: 8px;
  overflow: hidden;
  animation: step-enter 400ms ease-out 300ms both;
  box-shadow:
    0 4px 16px rgba(0, 0, 0, 0.18),
    0 20px 48px rgba(0, 0, 0, 0.14);
}

.demo-window__bar {
  display: flex;
  align-items: center;
  gap: 6px;
  padding: 8px 12px;
  background: var(--vp-c-bg-soft);
  border-bottom: 1px solid var(--vp-c-divider);
}

.demo-window__dot {
  width: 10px;
  height: 10px;
  border-radius: 50%;
}

.demo-window__dot:nth-child(1) { background: #ed8796; }
.demo-window__dot:nth-child(2) { background: #eed49f; }
.demo-window__dot:nth-child(3) { background: #a6da95; }

.demo-window__title {
  font-family: var(--tui-font-mono);
  font-size: 11px;
  color: var(--vp-c-text-3);
  margin-left: 6px;
}

.demo-window video {
  width: 100%;
  display: block;
  border: none;
  border-radius: 0;
  box-shadow: none;
  margin: 0;
}
</style>
