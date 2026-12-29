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

function annotateText(markup, location, vocabulary, grammar, usedVocabulary, usedGrammar) {
    const text = markup.replace(/\*\*/g, '');
    const marks = [];
    let offset = 0;
    for (const [partIndex, part] of markup.split('**').entries()) {
        if (partIndex % 2) {
            const ranges = [];
            for (const [index, word] of vocabulary.entries()) {
                for (const form of word.forms) {
                    const escaped = form.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
                    const expression = new RegExp(`(?<![A-Za-z'’\\-])${escaped}(?![A-Za-z'’\\-])`, 'gi');
                    for (const match of part.matchAll(expression)) {
                        ranges.push({ start: offset + match.index, end: offset + match.index + match[0].length, vocabulary: index });
                        usedVocabulary.add(index);
                    }
                }
            }
            for (const [index, character] of [...part].entries()) {
                if (/\S/.test(character) && !ranges.some(range => range.start <= offset + index && range.end > offset + index)) {
                    throw new Error(`${location} 單字標記缺少對應詞形：${part}`);
                }
            }
            marks.push(...ranges);
        }
        offset += part.length;
    }
    for (const [index, item] of grammar.entries()) {
        if (item.location !== location) continue;
        const start = text.toLowerCase().indexOf(item.pattern.toLowerCase());
        if (start < 0 || text.toLowerCase().indexOf(item.pattern.toLowerCase(), start + 1) !== -1) {
            throw new Error(`${location} 文法 ${item.ref} 的本文句型須唯一：${item.pattern}`);
        }
        let position = 0;
        for (const highlight of item.highlights) {
            const partial = highlight.match(/^(.*)\[([^\]]+)\](.*)$/);
            const anchor = partial ? partial[1] + partial[2] + partial[3] : highlight;
            const found = item.pattern.toLowerCase().indexOf(anchor.toLowerCase(), position);
            if (found < 0) throw new Error(`${location} 文法 ${item.ref} 找不到淡藍色片段：${highlight}`);
            const left = start + found + (partial ? partial[1].length : 0);
            marks.push({ start: left, end: left + (partial ? partial[2] : anchor).length, grammar: index });
            position = found + anchor.length;
        }
        usedGrammar.add(index);
    }
    return { text, marks };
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

const syntaxRoles = new Set(['S', 'V', 'O', 'IO', 'DO', 'C', 'OC', 'M', 'Main', 'AdvCl', 'NounCl', 'RelCl', 'Compare', 'PP', 'Inf', 'Ger', 'Part', 'Conj', 'App', 'Voc', 'Excl']);
const objectRoles = new Set(['O', 'IO', 'DO']);
const nounClauseRoles = new Set(['S', 'O', 'IO', 'DO', 'C', 'OC']);

function locateSyntaxTargets(sentence, references, context, relation) {
    if (!Array.isArray(references)) throw new Error(`${context} ${relation}格式錯誤`);
    return references.map(reference => {
        const [phrase, occurrence] = Array.isArray(reference) ? reference : [reference, null];
        if (typeof phrase !== 'string' || !phrase.trim() ||
            (occurrence !== null && (!Number.isInteger(occurrence) || occurrence < 1))) {
            throw new Error(`${context} ${relation}格式錯誤：${reference}`);
        }
        const matches = [];
        for (let start = sentence.indexOf(phrase); start >= 0; start = sentence.indexOf(phrase, start + 1)) {
            const end = start + phrase.length;
            if (/[\p{L}\p{N}]/u.test(phrase[0]) && /[\p{L}\p{N}]/u.test(sentence[start - 1] || '')) continue;
            if (/[\p{L}\p{N}]/u.test(phrase.at(-1)) && /[\p{L}\p{N}]/u.test(sentence[end] || '')) continue;
            matches.push({ start, end });
        }
        if (occurrence === null ? matches.length !== 1 : matches.length < occurrence) {
            throw new Error(`${context} ${relation}無法唯一定位：${reference}`);
        }
        return matches[(occurrence || 1) - 1];
    });
}

function locateSyntaxParts(text, parts, context, requireCoverage = false, sentence = text, base = 0) {
    if (!Array.isArray(parts) || !parts.length) throw new Error(`${context} 缺少文法成分`);
    let cursor = 0;
    const result = parts.map(([role, phrase, note, children, detail]) => {
        const start = text.indexOf(phrase, cursor);
        if (!syntaxRoles.has(role) || !phrase || !note || start < 0) {
            throw new Error(`${context} 文法成分有誤：${phrase}`);
        }
        if (requireCoverage && /[\p{L}\p{N}]/u.test(text.slice(cursor, start))) {
            throw new Error(`${context} 文法成分未涵蓋：${text.slice(cursor, start)}`);
        }
        cursor = start + phrase.length;
        if (typeof detail?.zh !== 'string' || !detail.zh.trim()) {
            throw new Error(`${context} 缺少成分中譯：${phrase}`);
        }
        const modifies = locateSyntaxTargets(sentence, detail.modifies ?? [], `${context} / ${phrase}`, '修飾對象');
        const objectOf = locateSyntaxTargets(sentence, detail.objectOf ?? [], `${context} / ${phrase}`, '受詞對應');
        let clauseFunction;
        if (detail.clauseFunction) {
            const { role: functionRole, targets = [] } = detail.clauseFunction;
            if (role !== 'NounCl' || !nounClauseRoles.has(functionRole)) {
                throw new Error(`${context} 名詞子句功能有誤：${phrase}`);
            }
            clauseFunction = { role: functionRole, targets: locateSyntaxTargets(sentence, targets, `${context} / ${phrase}`, '名詞子句對應') };
            if (objectRoles.has(functionRole) && !clauseFunction.targets.length) {
                throw new Error(`${context} 名詞子句缺少受詞對應：${phrase}`);
            }
        }
        if (objectRoles.has(role) !== Boolean(objectOf.length)) {
            throw new Error(`${context} 受詞對應資料有誤：${phrase}`);
        }
        if ([...modifies, ...objectOf, ...(clauseFunction?.targets || [])].some(target => target.start < base + cursor && target.end > base + start)) {
            throw new Error(`${context} 對應範圍與成分重疊：${phrase}`);
        }
        const clause = ['Main', 'AdvCl', 'NounCl', 'RelCl', 'Compare'].includes(role);
        return {
            role, start, end: cursor, note, zh: detail.zh,
            ...(modifies.length ? { modifies } : {}),
            ...(objectOf.length ? { objectOf } : {}),
            ...(clauseFunction ? { clauseFunction } : {}),
            ...(children ? { children: locateSyntaxParts(phrase, children, `${context} / ${phrase}`, clause, sentence, base + start) } : {})
        };
    });
    if (requireCoverage && /[\p{L}\p{N}]/u.test(text.slice(cursor))) {
        throw new Error(`${context} 文法成分未涵蓋：${text.slice(cursor)}`);
    }
    return result;
}

function parseSyntax(english, entries, context) {
    if (!Array.isArray(entries) || !entries.length) throw new Error(`${context} 缺少逐句文法分析`);
    if (entries.map(entry => entry[0]).join(' ') !== english) {
        throw new Error(`${context} 文法分析的完整句子與正文不符`);
    }
    return entries.map(([text, pattern, note, parts]) => {
        if (!pattern || !note) throw new Error(`${context} 缺少句型或說明`);
        return { text, pattern, note, parts: locateSyntaxParts(text, parts, context, true) };
    });
}

function convert(name) {
    const id = path.basename(name, '.md');
    const type = id.startsWith('life') ? 'life' : 'knowledge';
    const number = Number(id.match(/\d+$/)[0]);
    const markdown = fs.readFileSync(path.join(directory, name), 'utf8').replace(/\r\n/g, '\n');
    const syntaxSource = JSON.parse(fs.readFileSync(path.join(directory, `${id}.syntax.json`), 'utf8'));
    const usedSyntax = new Set();
    const title = markdown.match(/^# .+?：(.+)$/m)?.[1];
    const englishTitle = markdown.match(/^## (.+)$/m)?.[1].replace(/\*\*/g, '');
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
    const vocabulary = tableRows(section(markdown, '目標單字')).map(([word, phonetic, part, meaning, source, forms]) => ({
        word, phonetic, part, meaning, source,
        forms: (forms || word).split('／').map(form => form.trim()).filter(Boolean)
    }));
    const grammar = tableRows(section(markdown, '文法重點')).map(([pattern, topic, explanation, ref, marked, location]) => {
        const highlights = marked?.split('／').map(part => part.trim()).filter(Boolean) || [];
        if (!highlights.length || !location) throw new Error(`${name} 文法 ${ref} 缺少淡藍色片段或位置`);
        return { pattern, topic, explanation, ref, highlights, location };
    });
    const usedVocabulary = new Set(), usedGrammar = new Set();
    const annotate = (markup, location) => annotateText(markup, location, vocabulary, grammar, usedVocabulary, usedGrammar);
    // A scene extends to the next scene heading, including blank lines between sentences.
    const story = markdown.split('\n## 目標單字')[0];
    const sceneHeaders = [...story.matchAll(/^> 場景 (S\d+)｜(.+)$/gm)];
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
            const location = `${header[1]}.${lineIndex + 1}`;
            const { text: en, marks } = annotate(speaker ? english.slice(speaker[0].length) : english, location);
            const syntax = parseSyntax(en, syntaxSource[location], `${name} ${location}`);
            usedSyntax.add(location);
            return { speaker: speaker?.[1] || narrator, en, zh: chinese, marks, alignment: alignmentFor(location, en, chinese), syntax };
        });
        const [title, englishTitle] = header[2].split('｜').map(value => value.trim().replace(/\*\*/g, ''));
        return { title, englishTitle, alignment: alignmentFor(header[1], englishTitle, title), image: `${assetRoot}/${id}/${header[1].toLowerCase()}.png`, actors, lines };
    });
    if (Object.keys(syntaxSource).some(location => !usedSyntax.has(location))) throw new Error(`${name} 有不存在的文法分析位置`);
    if (usedVocabulary.size !== vocabulary.length) throw new Error(`${name} 未標示單字：${vocabulary.filter((_, index) => !usedVocabulary.has(index)).map(word => word.word).join('、')}`);
    if (usedGrammar.size !== grammar.length) throw new Error(`${name} 文法位置有誤：${grammar.filter((_, index) => !usedGrammar.has(index)).map(item => item.location).join('、')}`);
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

const articles = fileNames.map(convert).sort((a, b) => a.type === b.type ? a.number - b.number : a.type === 'life' ? -1 : 1);
fs.writeFileSync(path.join(directory, 'real-world-articles.json'), JSON.stringify(articles, null, 2) + '\n');
console.log(`已轉換 ${articles.length} 篇閱讀文章`);
