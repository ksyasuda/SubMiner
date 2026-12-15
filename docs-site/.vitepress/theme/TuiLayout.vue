<script setup>
import { useData } from 'vitepress';
import DefaultTheme from 'vitepress/theme';
import StatusLine from './components/StatusLine.vue';
import BlinkingCursor from './components/BlinkingCursor.vue';

const { Layout } = DefaultTheme;
const { frontmatter } = useData();
</script>

<template>
  <Layout>
    <template #home-hero-info-after>
      <BlinkingCursor />
    </template>
    <template #home-hero-actions-after>
      <p v-if="frontmatter.hero?.platforms" class="hero-platforms">
        {{ frontmatter.hero.platforms }}
      </p>
    </template>
    <template #layout-bottom>
      <StatusLine />
    </template>
  </Layout>
</template>
