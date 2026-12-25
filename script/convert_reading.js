const fs = require('fs');
const path = require('path');

const root = path.resolve(__dirname, '..');
const chapter = 'ch01';
const source = fs.readFileSync(path.join(root, 'reading', `${chapter}.md`), 'utf8');
const dictionary = JSON.parse(fs.readFileSync(path.join(root, 'json/english.json'), 'utf8'));
const lines = source.split(/\r?\n/);
const vocabulary = lines.filter(line => /^\| \d+ \|/.test(line)).map(line => {
    const [, id, display, , , meaning, origin] = line.split('|').map(value => value.trim());
    const [sheet, tag] = origin.split(' · ');
    const [word, variant] = display.replace(/）$/, '').split('（');
    const entry = dictionary[sheet]?.find(item => item.tag === tag && item.單字.toLowerCase() === word.toLowerCase());
    if (!entry) throw new Error(`找不到單字 ${word}（${origin}）`);
    return { id: Number(id), word: entry.單字, variant, phonetic: entry.音標, partOfSpeech: entry.詞性,
        meaning: entry.中文, context: meaning.split('⚠️')[1]?.trim(), sheet, tag };
});

const aliases = {
    'failed the test': 'fail the test', 'looked at': 'look at', entered: 'enter',
    happening: 'happen', hands: 'hand', 'turned into': 'turn into', disappeared: 'disappear',
    smiled: 'smile', attacked: 'attack', covered: 'cover', arms: 'arm', legs: 'leg', raised: 'raise'
};
const wordIds = new Map();
for (const item of vocabulary) {
    wordIds.set(item.word.toLowerCase(), item.id);
    if (item.variant) wordIds.set(item.variant.toLowerCase(), item.id);
}
for (const [surface, word] of Object.entries(aliases)) wordIds.set(surface, wordIds.get(word));

const scenes = [
    { id: 's1', title: '暴風雨中的放學路', background: 's1-school-road.png', hero: 'tony-lin.png' },
    { id: 's2', title: '紫色天空的森林', background: 's2-purple-forest.png', hero: 'tony-lin.png' },
    { id: 's3', title: '夜晚森林・戰鬥場', background: 's3-battle-forest.png', hero: 'tony-lin-battle.png', layout: 'battle' },
    { id: 's4', title: '金光升級', background: 's4-level-up.png', hero: 'tony-lin-sword.png', layout: 'reward' }
];
const events = [];
let english = null;
let system = '';

function add(event) {
    events.push(event);
}

function dialogue(en, zh) {
    const plain = en.replace(/\*\*/g, '');
    const words = [...en.matchAll(/\*\*([^*]+)\*\*/g)].map(match => {
        const id = wordIds.get(match[1].toLowerCase());
        if (!id) throw new Error(`未對應單字：${match[1]}`);
        return id;
    });
    if (plain.includes('A flash of lightning')) add({ type: 'effect', effect: 'lightning' });
    if (plain.includes('A gray wolf jumped')) add({ type: 'character', target: 'enemy', visible: true, sprite: 'gray-wolf.png', name: '灰狼' });
    if (plain.startsWith('Quest complete!')) {
        add({ type: 'reward', level: 2, hp: 50, mp: 20, power: 5, equipment: 'Iron Sword', effect: 'level-up' });
    }
    add({ type: system ? 'system' : 'dialogue', ...(system ? { title: system } : {}), en, zh, words });
    if (plain === 'The wolf rushed at me.') {
        add({ type: 'battle', enemy: 'Gray Wolf', enemyName: '灰狼', sprite: 'gray-wolf.png', count: 1, hits: 2, hp: 15 });
    }
    if (plain.startsWith('Two more wolves came')) {
        add({ type: 'battle', enemy: 'Gray Wolf', enemyName: '灰狼', sprite: 'gray-wolf.png', count: 2, hits: 2, hp: 15 });
    }
    if (plain.startsWith('The wolf turned into') || plain.startsWith('Finally, the last wolf fell')) {
        add({ type: 'character', target: 'enemy', visible: false });
    }
}

for (const original of lines.slice(3)) {
    if (original.startsWith('**— 第 1 章 完')) break;
    const scene = original.match(/場景 S(\d)/);
    if (scene) {
        add({ type: 'scene', ...scenes[Number(scene[1]) - 1] });
        system = '';
        continue;
    }
    const header = original.match(/^> 🟦 \*\*\[ (.+) \]\*\*$/);
    if (header) {
        system = header[1];
        continue;
    }
    if (!original.trim()) {
        if (english === null) system = '';
        continue;
    }
    const text = original.replace(/^>\s*/, '').replace(/^🟦\s*/, '').trim();
    if (english === null) {
        english = text;
        if (original.startsWith('> 🟦')) system = 'SYSTEM';
    } else {
        dialogue(english, text);
        english = null;
    }
}
if (english !== null) throw new Error(`缺少中文對照：${english}`);
const used = new Set(events.flatMap(event => event.words || []));
if (used.size !== vocabulary.length) throw new Error(`單字覆蓋率 ${used.size}/${vocabulary.length}`);
add({ type: 'end' });

const data = {
    id: chapter, number: 1,
    title: lines[0].replace(/^# ⚔️ 第 1 章：/, ''),
    englishTitle: lines[1].replace(/^### Chapter 1: /, ''),
    initialStatus: { level: 1, hp: 50, mp: 20, power: 3, equipment: 'None' },
    vocabulary, events
};
fs.writeFileSync(path.join(root, 'reading', `${chapter}.json`), JSON.stringify(data, null, 2) + '\n');
console.log(`${chapter}：${events.length} 個事件、${used.size} 個單字`);
