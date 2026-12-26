const fs = require('node:fs');
const path = require('node:path');

const directory = path.join(__dirname, '..', 'reading');
const assetRoot = 'reading/assets/real-world';
const fileNames = fs.readdirSync(directory).filter(name => /^(life|knowledge)\d+\.md$/.test(name));

function tableRows(text) {
    return text.split('\n').filter(line => /^\|/.test(line)).slice(2)
        .map(line => line.slice(1, -1).split('|').map(cell => cell.trim()));
}

function section(markdown, title) {
    const start = markdown.indexOf(`\n## ${title}\n`);
    if (start === -1) throw new Error(`找不到 ${title}`);
    const rest = markdown.slice(start + title.length + 5);
    return rest.split('\n## ')[0].trim();
}

function parseAlignment(english, chinese, annotation, context) {
    if (!annotation) return undefined;
    const text = english.replace(/<\/?u>|\*\*/g, '');
    const words = [...text.matchAll(/[\p{L}\p{N}]+(?:['’\-][\p{L}\p{N}]+)*/gu)];
    const wordEnds = new Set(words.map(word => word.index + word[0].length));
    const lower = text.toLowerCase();
    let offset = 0;
    return annotation.split('；').map(pair => {
        const [phrase, reference] = pair.split('=').map(value => value.trim());
        const [meaning, occurrence = '1'] = (reference || '').split('@');
        const count = Number(occurrence);
        const word = phrase && words.find(word => word.index >= offset && lower.startsWith(phrase.toLowerCase(), word.index) && wordEnds.has(word.index + phrase.length));
        if (!word || !meaning || !Number.isInteger(count) || count < 1) throw new Error(`${context} 對照格式錯誤：${pair}`);
        let zhStart = -1;
        for (let index = 0; index < count; index++) {
            zhStart = chinese.indexOf(meaning, zhStart + 1);
            if (zhStart < 0) throw new Error(`${context} 找不到中文對照：${reference}`);
        }
        const enStart = word.index;
        offset = enStart + phrase.length;
        return { enStart, enEnd: offset, zhStart, zhEnd: zhStart + meaning.length };
    });
}

function convert(name) {
    const id = path.basename(name, '.md');
    const type = id.startsWith('life') ? 'life' : 'knowledge';
    const number = Number(id.match(/\d+$/)[0]);
    const markdown = fs.readFileSync(path.join(directory, name), 'utf8').replace(/\r\n/g, '\n');
    const title = markdown.match(/^# .+?：(.+)$/m)?.[1];
    const englishTitle = markdown.match(/^## (.+)$/m)?.[1];
    const metadata = label => markdown.match(new RegExp(`^- ${label}：(.+)$`, 'm'))?.[1];
    const alignmentEntries = markdown.includes('\n## 中英朗讀對照\n')
        ? Object.fromEntries([...section(markdown, '中英朗讀對照').matchAll(/^- ([^：\s]+)：(.+)$/gm)].map(match => [match[1], match[2]]))
        : {};
    const alignmentFor = (key, english, chinese) => parseAlignment(english, chinese, alignmentEntries[key], `${name} ${key}`);
    const characters = Object.fromEntries((metadata('人物立繪') || '').split('；').filter(Boolean).map(pair => {
        const [speaker, file] = pair.split('=');
        return [speaker, `${assetRoot}/${id}/${file}`];
    }));
    const speakerNames = Object.fromEntries((metadata('角色中英名稱') || '').split('；').filter(Boolean).map(pair => {
        const [speaker, names] = pair.split('=');
        const [en, zh] = (names || '').split('｜');
        if (!speaker || !en || !zh) throw new Error(`${name} 角色中英名稱格式錯誤：${pair}`);
        return [speaker, { en, zh }];
    }));
    const narrator = metadata('旁白') || (type === 'life' ? 'Tony' : '旁白');
    // A scene extends to the next scene heading, including blank lines between sentences.
    const story = markdown.split('\n## 目標單字')[0];
    const sceneHeaders = [...story.matchAll(/^> \*\*場景 (S\d+)｜(.+)\*\*$/gm)];
    if (!sceneHeaders.length) throw new Error(`${name} 沒有場景`);
    const articleScenes = sceneHeaders.map((header, index) => {
        const start = header.index + header[0].length;
        const end = sceneHeaders[index + 1]?.index ?? story.length;
        const sceneContent = story.slice(start, end).trim();
        const actorLine = sceneContent.match(/^> 人物：(.+)$/m);
        const actors = actorLine ? actorLine[1].split('、') : [];
        if (actors.some(speaker => !characters[speaker])) throw new Error(`${name} ${header[1]} 人物立繪未定義`);
        const paragraphs = sceneContent.replace(/^> 人物：.+$/m, '').trim().split(/\n\s*\n/);
        const lines = paragraphs.map((paragraph, lineIndex) => {
            const [english, chinese] = paragraph.trim().split('\n');
            if (!english || !chinese) throw new Error(`${name} ${header[1]} 缺少中英對照`);
            const speaker = english.match(/^\*\*(.+?)\*\* — /);
            const en = speaker ? english.slice(speaker[0].length) : english;
            return { speaker: speaker?.[1] || narrator, en, zh: chinese, alignment: alignmentFor(`${header[1]}.${lineIndex + 1}`, en, chinese) };
        });
        const [title, englishTitle] = header[2].split('｜').map(value => value.trim());
        return { title, englishTitle, alignment: alignmentFor(header[1], englishTitle, title), image: `${assetRoot}/${id}/${header[1].toLowerCase()}.png`, actors, lines };
    });
    const vocabulary = tableRows(section(markdown, '目標單字')).map(([word, phonetic, part, meaning, source]) => ({ word, phonetic, part, meaning, source }));
    const grammar = tableRows(section(markdown, '文法重點')).map(([pattern, topic, explanation, ref, marked]) => {
        const highlights = marked?.split('／').map(part => part.trim()).filter(Boolean) || [];
        let offset = 0;
        for (const highlight of highlights) {
            const start = pattern.toLowerCase().indexOf(highlight.toLowerCase(), offset);
            if (start < 0) throw new Error(`${name} 文法 ${ref} 的淡藍色片段找不到：${highlight}`);
            offset = start + highlight.length;
        }
        if (!highlights.length) throw new Error(`${name} 文法 ${ref} 缺少淡藍色片段`);
        return { pattern, topic, explanation, ref, highlights };
    });
    const answers = tableRows(section(markdown, '答案與詳解'));
    const questions = [...section(markdown, '閱讀測驗').matchAll(/^### (\d+)\. (.+)\n\n([\s\S]*?)(?=^### |$(?![\s\S]))/gm)].map(match => {
        const options = [...match[3].matchAll(/^\([A-D]\) (.+)$/gm)].map(option => option[1].trim());
        const [questionNumber, category, correct, explanation] = answers.find(row => row[0] === match[1]) || [];
        if (options.length !== 4 || !correct || !'ABCD'.includes(correct)) throw new Error(`${name} 第 ${questionNumber || match[1]} 題格式錯誤`);
        return { question: match[2], options, correct: 'ABCD'.indexOf(correct), category, explanation };
    });
    if (questions.length < 5 || questions.length > 10) throw new Error(`${name} 測驗題數錯誤`);
    return {
        id, type, number, title, englishTitle, titleAlignment: alignmentFor('title', englishTitle, title), topic: metadata('分類'), difficulty: metadata('難度').split('（')[0],
        wordCount: Number(metadata('英文字數').match(/\d+/)[0]), cover: `${assetRoot}/${id}/cover.png`,
        characters, speakerNames,
        scenes: articleScenes, vocabulary, grammar, questions
    };
}

const articles = fileNames.map(convert).sort((a, b) => a.number - b.number);
fs.writeFileSync(path.join(directory, 'real-world-articles.json'), JSON.stringify(articles, null, 2) + '\n');
console.log(`已轉換 ${articles.length} 篇現實世界文章`);
