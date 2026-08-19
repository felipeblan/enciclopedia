import { defineCollection, z } from "astro:content";
import { glob } from "astro/loaders";

const instruments = defineCollection({
  loader: glob({ pattern: "**/*.md", base: "./src/content/instruments" }),
  schema: z.object({
    title: z.string(),
    slug: z.string(),
    category: z.string(),
    accent: z.string(),
    short: z.string(),
    source: z.string(),
    keywords: z.array(z.string()),
    images: z.array(z.string()).default([]),
    order: z.number(),
    quiz: z.array(z.object({
      question: z.string(),
      options: z.array(z.string()),
      answer: z.number(),
      explanation: z.string(),
    })).default([]),
  }),
});

export const collections = { instruments };
