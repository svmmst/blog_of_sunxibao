#!/usr/bin/env node

/**
 * 东篱草堂 · 静态文存编纂引擎 (SSG 静态多页生成架构)
 * 作用：
 * 1. 读取 posts/*.md 中的文章，自动编译组装进 template.html 生成首页 index.html
 * 2. 读取 post-template.html 为每篇随笔生成独立的静态 HTML 网页（/posts/*.html），彻底击破 AdSense“低价值/单页内容”限制
 * 3. 自动生成多页面站点地图 (sitemap.xml)、搜索引擎路标 (robots.txt)、AdSense 声明 (ads.txt)
 * 4. 复制关于页 (about.html)、隐私页 (privacy.html) 及所有多媒体画卷至产物目录
 * 特点：零第三方依赖，纯 Node.js 原生 API，毫秒级极速构建
 */

const fs = require('fs');
const path = require('path');

const ROOT_DIR = __dirname;
const POSTS_DIR = path.join(ROOT_DIR, 'posts');
const TEMPLATE_FILE = path.join(ROOT_DIR, 'template.html');
const POST_TEMPLATE_FILE = path.join(ROOT_DIR, 'post-template.html');
const DIST_DIR = path.join(ROOT_DIR, 'dist');
const DIST_POSTS_DIR = path.join(DIST_DIR, 'posts');
const OUTPUT_FILE = path.join(ROOT_DIR, 'index.html');
const DIST_OUTPUT_FILE = path.join(DIST_DIR, 'index.html');

function parseMarkdownFile(filePath) {
  const content = fs.readFileSync(filePath, 'utf-8');
  const match = content.match(/^---\r?\n([\s\S]*?)\r?\n---\r?\n([\s\S]*)$/);
  if (!match) {
    console.warn(`[跳过] 文件未包含标准 Frontmatter 标头: ${filePath}`);
    return null;
  }

  const frontmatterRaw = match[1];
  const bodyRaw = match[2].trim();

  const meta = {};
  frontmatterRaw.split(/\r?\n/).forEach(line => {
    const colonIdx = line.indexOf(':');
    if (colonIdx !== -1) {
      const key = line.slice(0, colonIdx).trim();
      const val = line.slice(colonIdx + 1).trim();
      meta[key] = val;
    }
  });

  // 按空行切分段落
  const paragraphs = bodyRaw
    .split(/\r?\n\s*\r?\n/)
    .map(p => p.trim())
    .filter(p => p.length > 0);

  return { meta, paragraphs, bodyRaw, filename: path.basename(filePath) };
}

function sanitizeMetaText(str) {
  return (str || '')
    .replace(/<[^>]+>/g, '')
    .replace(/["\r\n\t]/g, ' ')
    .replace(/\s+/g, ' ')
    .trim();
}

function renderParagraphToHtml(p) {
  const trimmed = p.trim();
  if (!trimmed) return '';

  // 1. 处理图片语法
  const imgMatch = trimmed.match(/^!\[(.*?)\]\((.*?)\)$/);
  if (imgMatch) {
    const alt = imgMatch[1];
    const src = imgMatch[2];
    return `<figure class="article-figure"><img src="${src}" alt="${alt}" loading="lazy">${alt ? `<figcaption>▲ ${alt}</figcaption>` : ''}</figure>`;
  }

  // 2. 处理分割线 (--- 或 ___ 或 ***)
  if (/^(\-{3,}|_{3,}|\*{3,})$/.test(trimmed)) {
    return `<hr class="article-hr">`;
  }

  // 3. 处理 Markdown 标题 (#, ##, ###, ####)
  const headingMatch = trimmed.match(/^#{1,6}\s*(.*)$/);
  if (headingMatch) {
    const titleText = headingMatch[1].replace(/\*\*(.*?)\*\*/g, '$1');
    return `<h3 class="article-section-title">${titleText}</h3>`;
  }

  // 4. 处理篇章序号小标题 (如 "一、...", "二、...", "其一：...") 赋予优雅的书法小标题样式
  if (/^(第[一二三四五六七八九十]+[卷章节部分]|其[一二三四五六七八九十]：|[一二三四五六七八九十]+、)\s*.*$/.test(trimmed) && trimmed.length < 50) {
    return `<h3 class="article-section-title">${trimmed}</h3>`;
  }

  // 5. 处理引用块 (> quote)
  if (trimmed.startsWith('>')) {
    const quoteText = trimmed.replace(/^>\s*/, '');
    return `<blockquote>${quoteText}</blockquote>`;
  }

  // 6. 处理普通正文段落（内嵌代码与加粗）
  let safeP = trimmed
    .replace(/`([^`]+)`/g, '<code>$1</code>')
    .replace(/\*\*([^*]+)\*\*/g, '<strong>$1</strong>');

  return `<p>${safeP}</p>`;
}

function renderPostContentHtml(paragraphs) {
  return paragraphs
    .map(renderParagraphToHtml)
    .filter(Boolean)
    .join('\n');
}

function build() {
  console.log('🍵 正在汇纂【东篱草堂】文章存卷与全站静态单页……');

  if (!fs.existsSync(POSTS_DIR)) {
    fs.mkdirSync(POSTS_DIR, { recursive: true });
  }

  if (!fs.existsSync(TEMPLATE_FILE)) {
    console.error('❌ 未找到 template.html 首页模板文件');
    process.exit(1);
  }

  if (!fs.existsSync(POST_TEMPLATE_FILE)) {
    console.error('❌ 未找到 post-template.html 文章单页模板文件');
    process.exit(1);
  }

  if (!fs.existsSync(DIST_DIR)) {
    fs.mkdirSync(DIST_DIR, { recursive: true });
  }

  if (!fs.existsSync(DIST_POSTS_DIR)) {
    fs.mkdirSync(DIST_POSTS_DIR, { recursive: true });
  }

  const postTemplateSource = fs.readFileSync(POST_TEMPLATE_FILE, 'utf-8');

  const files = fs.readdirSync(POSTS_DIR)
    .filter(f => f.endsWith('.md'))
    .map(f => path.join(POSTS_DIR, f));

  const posts = files
    .map(parseMarkdownFile)
    .filter(Boolean)
    .filter(p => {
      const isDraft = String(p.meta.draft || '').toLowerCase() === 'true';
      const isHidden = String(p.meta.hidden || '').toLowerCase() === 'true';
      if (isDraft || isHidden) {
        console.log(`   [草稿/隐藏跳过] ${p.filename} - ${p.meta.title || '无标题'}`);
        return false;
      }
      return true;
    });

  // 排序：优先按 order 升序，次按文件名排序
  posts.sort((a, b) => {
    const orderA = a.meta.order !== undefined ? parseInt(a.meta.order, 10) : 99;
    const orderB = b.meta.order !== undefined ? parseInt(b.meta.order, 10) : 99;
    return orderA - orderB;
  });

  console.log(`📖 共读取 ${posts.length} 篇草堂随笔:`);
  posts.forEach((p, idx) => {
    const slug = p.meta.slug || p.filename.replace(/\.md$/, '');
    p.meta.slug = slug;
    console.log(`   ${idx + 1}. [${p.meta.category || '随笔'}] ${p.meta.title} (${slug})`);
  });

  // 1. 生成首页文章卡片 HTML（支持原生超链接与无缝弹窗兼容）
  const cardsHtml = posts.map((post, idx) => {
    const m = post.meta;
    const slug = m.slug;
    const termTag = m.solar_term || '时令';
    const monthTag = m.month_tag || '岁次甲辰';
    const category = m.category || '闲读偶得';
    const wordCount = m.word_count || post.bodyRaw.replace(/\s+/g, '').length;
    const readTime = m.read_time || Math.max(3, Math.ceil(wordCount / 280));
    const excerpt = m.excerpt || (post.paragraphs[0] ? post.paragraphs[0].slice(0, 110) + '……' : '');

    return `      <!-- 文章卡片 ${idx + 1} -->
      <article class="essay-card" onclick="openArticle(${idx})">
        <div class="essay-meta-row">
          <span class="essay-term-tag">${termTag}</span>
          <span>${monthTag}</span>
          <span>·</span>
          <span>${category}</span>
        </div>
        <h3 class="essay-title">
          <a href="/posts/${slug}" onclick="if(!event.ctrlKey && !event.metaKey){event.preventDefault(); openArticle(${idx});}">${m.title}</a>
        </h3>
        <p class="essay-excerpt">
          ${excerpt}
        </p>
        <div class="essay-footer">
          <span>阅读全文约 ${readTime} 分钟 · 字数 ${wordCount}</span>
          <div style="display: inline-flex; align-items: center; gap: 10px;">
            <a href="/posts/${slug}" class="read-action-link" onclick="event.stopPropagation();" style="font-size: 0.85rem; color: var(--ink-light); text-decoration: none;" title="新标签页独立长卷阅读">单页 ↗</a>
            <span class="read-action-link" style="cursor: pointer;">展卷细读 →</span>
          </div>
        </div>
      </article>`;
  }).join('\n\n');

  // 2. 生成弹窗数据 JSON (支持 Markdown 语法与实景小照自动装裱为宣纸画框)
  const essaysData = posts.map(post => ({
    title: post.meta.title,
    slug: post.meta.slug,
    date: post.meta.date,
    category: `${post.meta.category} · 约 ${post.meta.word_count || post.bodyRaw.replace(/\s+/g, '').length} 字`,
    content: post.paragraphs.map(renderParagraphToHtml).filter(Boolean)
  }));

  // 3. 读取首页模板并替换占位符
  let template = fs.readFileSync(TEMPLATE_FILE, 'utf-8');
  template = template.replace('{{ESSAY_COUNT}}', posts.length);
  template = template.replace('{{ESSAYS_CARDS}}', cardsHtml);
  template = template.replace('{{ESSAYS_DATA}}', JSON.stringify(essaysData, null, 2));

  // 4. 写出首页产物文件（输出至 dist 目录及根目录）
  fs.writeFileSync(DIST_OUTPUT_FILE, template, 'utf-8');
  fs.writeFileSync(OUTPUT_FILE, template, 'utf-8');

  // 5. 编纂独立文章单页（SSG 生成 /posts/*.html）
  console.log(`📜 正在为 ${posts.length} 篇随笔生成独立的静态 HTML 网页……`);
  posts.forEach((post, idx) => {
    const m = post.meta;
    const slug = m.slug;
    const termTag = m.solar_term || '时令';
    const monthTag = m.month_tag || '岁次甲辰';
    const category = m.category || '晴耕雨读';
    const wordCount = m.word_count || post.bodyRaw.replace(/\s+/g, '').length;
    const readTime = m.read_time || Math.max(3, Math.ceil(wordCount / 280));
    const cleanExcerpt = sanitizeMetaText(m.excerpt || (post.paragraphs[0] ? post.paragraphs[0].slice(0, 140) : m.title));
    const contentHtml = renderPostContentHtml(post.paragraphs);
    const canonicalUrl = `https://740808.xyz/posts/${slug}`;

    // 上一篇 / 下一篇翻卷导航
    const prevPost = idx > 0 ? posts[idx - 1] : null;
    const nextPost = idx < posts.length - 1 ? posts[idx + 1] : null;

    const prevHtml = prevPost
      ? `      <a href="/posts/${prevPost.meta.slug}" class="post-nav-item">
        <span class="post-nav-label">← 翻阅前篇</span>
        <span class="post-nav-title">${prevPost.meta.title}</span>
      </a>`
      : `      <div class="post-nav-item post-nav-empty">
        <span class="post-nav-label">开篇首卷</span>
        <span class="post-nav-title">已抵草堂文存第一卷</span>
      </div>`;

    const nextHtml = nextPost
      ? `      <a href="/posts/${nextPost.meta.slug}" class="post-nav-item" style="text-align: right;">
        <span class="post-nav-label">展读后卷 →</span>
        <span class="post-nav-title">${nextPost.meta.title}</span>
      </a>`
      : `      <div class="post-nav-item post-nav-empty" style="text-align: right;">
        <span class="post-nav-label">岁晚压卷</span>
        <span class="post-nav-title">已抵草堂最新文存</span>
      </div>`;

    let postHtml = postTemplateSource;
    postHtml = postHtml.replace(/\{\{TITLE\}\}/g, m.title);
    postHtml = postHtml.replace(/\{\{SLUG\}\}/g, slug);
    postHtml = postHtml.replace(/\{\{DATE\}\}/g, m.date || '岁次甲辰');
    postHtml = postHtml.replace(/\{\{SOLAR_TERM\}\}/g, termTag);
    postHtml = postHtml.replace(/\{\{MONTH_TAG\}\}/g, monthTag);
    postHtml = postHtml.replace(/\{\{CATEGORY\}\}/g, category);
    postHtml = postHtml.replace(/\{\{WORD_COUNT\}\}/g, wordCount);
    postHtml = postHtml.replace(/\{\{READ_TIME\}\}/g, readTime);
    postHtml = postHtml.replace(/\{\{EXCERPT\}\}/g, cleanExcerpt);
    postHtml = postHtml.replace(/\{\{CONTENT_HTML\}\}/g, contentHtml);
    postHtml = postHtml.replace(/\{\{PREV_POST_HTML\}\}/g, prevHtml);
    postHtml = postHtml.replace(/\{\{NEXT_POST_HTML\}\}/g, nextHtml);
    postHtml = postHtml.replace(/\{\{CANONICAL_URL\}\}/g, canonicalUrl);

    const postDistPath = path.join(DIST_POSTS_DIR, `${slug}.html`);
    fs.writeFileSync(postDistPath, postHtml, 'utf-8');
  });

  // 6. 复制社交分享大卡片横幅、门首小像及文章所有配图 (jpg, jpeg, png, webp, svg, ico)
  const imageExtensions = new Set(['.jpg', '.jpeg', '.png', '.webp', '.svg', '.ico']);
  fs.readdirSync(ROOT_DIR).forEach(file => {
    const ext = path.extname(file).toLowerCase();
    if (imageExtensions.has(ext)) {
      fs.copyFileSync(path.join(ROOT_DIR, file), path.join(DIST_DIR, file));
    }
  });

  // 7. 复制独立页面 (about.html 关于居士与草堂志、privacy.html 隐私政策声明)
  if (fs.existsSync(path.join(ROOT_DIR, 'about.html'))) {
    fs.copyFileSync(path.join(ROOT_DIR, 'about.html'), path.join(DIST_DIR, 'about.html'));
  }
  if (fs.existsSync(path.join(ROOT_DIR, 'privacy.html'))) {
    fs.copyFileSync(path.join(ROOT_DIR, 'privacy.html'), path.join(DIST_DIR, 'privacy.html'));
  }

  // 8. 自动生成多格式站点地图体系 (Clean URLs - 彻底杜绝 307 重定向)
  const todayIso = new Date().toISOString().split('T')[0];
  const cleanUrlsList = [
    'https://740808.xyz/',
    'https://740808.xyz/about',
    ...posts.map(p => `https://740808.xyz/posts/${p.meta.slug}`),
    'https://740808.xyz/privacy'
  ];

  // 8.1 XML 站点地图 (sitemap.xml - 遵循 Sitemaps.org 规范，全部直连 HTTP 200 规范网址)
  const sitemapXmlUrls = [
    `  <url>\n    <loc>https://740808.xyz/</loc>\n    <lastmod>${todayIso}</lastmod>\n    <changefreq>daily</changefreq>\n    <priority>1.0</priority>\n  </url>`,
    `  <url>\n    <loc>https://740808.xyz/about</loc>\n    <lastmod>${todayIso}</lastmod>\n    <changefreq>monthly</changefreq>\n    <priority>0.9</priority>\n  </url>`
  ];
  posts.forEach(p => {
    sitemapXmlUrls.push(`  <url>\n    <loc>https://740808.xyz/posts/${p.meta.slug}</loc>\n    <lastmod>${todayIso}</lastmod>\n    <changefreq>weekly</changefreq>\n    <priority>0.8</priority>\n  </url>`);
  });
  sitemapXmlUrls.push(`  <url>\n    <loc>https://740808.xyz/privacy</loc>\n    <lastmod>${todayIso}</lastmod>\n    <changefreq>monthly</changefreq>\n    <priority>0.5</priority>\n  </url>`);

  const sitemapXml = `<?xml version="1.0" encoding="UTF-8"?>
<urlset xmlns="http://www.sitemaps.org/schemas/sitemap/0.9">
${sitemapXmlUrls.join('\n')}
</urlset>
`;
  fs.writeFileSync(path.join(DIST_DIR, 'sitemap.xml'), sitemapXml, 'utf-8');
  fs.writeFileSync(path.join(ROOT_DIR, 'sitemap.xml'), sitemapXml, 'utf-8');

  // 8.2 纯文本站点地图 (sitemap.txt - Google 官方明确支持的极简纯文本格式，零解析报错)
  const sitemapTxt = cleanUrlsList.join('\n') + '\n';
  fs.writeFileSync(path.join(DIST_DIR, 'sitemap.txt'), sitemapTxt, 'utf-8');
  fs.writeFileSync(path.join(ROOT_DIR, 'sitemap.txt'), sitemapTxt, 'utf-8');

  // 8.3 RSS 2.0 聚合订阅源 (feed.xml - Google Search Console 原生支持的极速发现模式)
  const rssItems = posts.map(p => {
    const pubDate = new Date().toUTCString();
    const cleanExcerpt = sanitizeMetaText(p.meta.excerpt || p.meta.title);
    return `    <item>
      <title><![CDATA[${p.meta.title}]]></title>
      <link>https://740808.xyz/posts/${p.meta.slug}</link>
      <guid isPermaLink="true">https://740808.xyz/posts/${p.meta.slug}</guid>
      <description><![CDATA[${cleanExcerpt}]]></description>
      <pubDate>${pubDate}</pubDate>
      <category>${p.meta.category || '随笔'}</category>
    </item>`;
  }).join('\n');

  const rssXml = `<?xml version="1.0" encoding="UTF-8"?>
<rss version="2.0" xmlns:atom="http://www.w3.org/2005/Atom">
  <channel>
    <title>孙希宝的东篱草堂</title>
    <link>https://740808.xyz/</link>
    <description>三十载IT系统设计与架构咨询师，五十知天命于东篱草堂晴耕雨读、手作清茗。</description>
    <language>zh-CN</language>
    <lastBuildDate>${new Date().toUTCString()}</lastBuildDate>
    <atom:link href="https://740808.xyz/feed.xml" rel="self" type="application/rss+xml" />
${rssItems}
  </channel>
</rss>
`;
  fs.writeFileSync(path.join(DIST_DIR, 'feed.xml'), rssXml, 'utf-8');
  fs.writeFileSync(path.join(ROOT_DIR, 'feed.xml'), rssXml, 'utf-8');

  // 9. 自动生成搜索引擎索引路标 (robots.txt - 显式公布三套站点地图)
  const robotsTxt = `User-agent: *
Allow: /
Disallow: /api/
Sitemap: https://740808.xyz/sitemap.xml
Sitemap: https://740808.xyz/sitemap.txt
Sitemap: https://740808.xyz/feed.xml
`;
  fs.writeFileSync(path.join(DIST_DIR, 'robots.txt'), robotsTxt, 'utf-8');
  fs.writeFileSync(path.join(ROOT_DIR, 'robots.txt'), robotsTxt, 'utf-8');

  // 10. 自动生成 Google AdSense 授权发布商声明 (ads.txt)
  const adsTxt = `google.com, pub-1156870621287175, DIRECT, f08c47fec0942fa0\n`;
  fs.writeFileSync(path.join(DIST_DIR, 'ads.txt'), adsTxt, 'utf-8');
  fs.writeFileSync(path.join(ROOT_DIR, 'ads.txt'), adsTxt, 'utf-8');

  console.log(`✨ 编纂完成！已生成：`);
  console.log(`   - 首页 (index.html)`);
  console.log(`   - 关于居士档案 (about.html)`);
  console.log(`   - 隐私合规声明 (privacy.html)`);
  console.log(`   - 独立长卷文章单页 ${posts.length} 篇 (/dist/posts/*.html)`);
  console.log(`   - XML 标准地图 (sitemap.xml 共 ${cleanUrlsList.length} 个无跳转 Direct 200 URL)`);
  console.log(`   - TXT 纯文本地图 (sitemap.txt 共 ${cleanUrlsList.length} 行)`);
  console.log(`   - RSS 2.0 聚合订阅源 (feed.xml 共 ${posts.length} 篇最新文章)`);
  console.log(`   - 索引路标 (robots.txt) 及 AdSense 授权声明 (ads.txt)`);
}

build();
