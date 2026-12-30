// 例句點單字：拆字、片語比對、操作選單、查詢視窗與逐字反白朗讀。
// 頁面以 StudyWordLookup.create(options) 建立，再用 attach(元素) 讓例句可以點。
//
// options：
//   getWords()               單字庫（含自訂單字）的項目陣列
//   getCommonWords()         常用字表，用於反查規則動詞（可省略）
//   ready                    單字庫載入完成的 Promise（可省略）
//   configureSpeech(speech)  設定英文語音的口音、語速
//   stop()                   停止頁面上其他朗讀（可省略）
//   playVerbForm(text, button) 使用頁面既有的詞態發音（可省略）
//   getMarker(key)           讀取標記：true、'completed'、'pentagon' 或 false
//   setMarker(entry, value)  儲存標記
//   addCustom({ word, meaning })  加入自訂單字
window.StudyWordLookup = (() => {
    const WORD = /[A-Za-z]+(?:['’\-][A-Za-z]+)*/g;
    const IRREGULAR = new Map(Object.entries({
        be: 'am is are was were been being', have: 'has had', do: 'does did done', go: 'goes went gone',
        get: 'got gotten', give: 'gave given', take: 'took taken', make: 'made', come: 'came', fall: 'fell fallen',
        leave: 'left', grow: 'grew grown', bring: 'brought', find: 'found', run: 'ran', wear: 'wore worn',
        steal: 'stole stolen', lend: 'lent', spend: 'spent', ring: 'rang rung', catch: 'caught', hold: 'held',
        begin: 'began begun', think: 'thought', buy: 'bought', teach: 'taught', tell: 'told', say: 'said',
        see: 'saw seen', eat: 'ate eaten', drink: 'drank drunk', write: 'wrote written', speak: 'spoke spoken',
        break: 'broke broken', choose: 'chose chosen', drive: 'drove driven', ride: 'rode ridden', rise: 'rose risen',
        know: 'knew known', throw: 'threw thrown', fly: 'flew flown', draw: 'drew drawn', sing: 'sang sung',
        swim: 'swam swum', sit: 'sat', stand: 'stood', understand: 'understood', win: 'won', lose: 'lost',
        feel: 'felt', keep: 'kept', sleep: 'slept', meet: 'met', send: 'sent', build: 'built', pay: 'paid',
        lay: 'laid', hear: 'heard', sell: 'sold', fight: 'fought', forget: 'forgot forgotten', hide: 'hid hidden',
        bite: 'bit bitten', shake: 'shook shaken', wake: 'woke woken', feed: 'fed', lead: 'led', mean: 'meant',
        hang: 'hung', shoot: 'shot', dig: 'dug', stick: 'stuck', become: 'became', blow: 'blew blown',
        freeze: 'froze frozen', can: 'could', will: 'would'
    }).flatMap(([base, forms]) => forms.split(' ').map(form => [form, base])));
    const CONTRACTIONS = { "can't": 'can', "won't": 'will', "shan't": 'shall' };
    const PARTS = {
        verb: /(?:^|[\s/])(?:v|aux)(?:[\s./]|$)|ph/i,
        inflected: /(?:^|[\s/])[nv](?:[\s./]|$)|ph/i,
        compared: /(?:^|[\s/])(?:a|adj|adv)(?:[\s./]|$)/i
    };

    function normalize(text) { return text.toLowerCase().replace(/’/g, "'"); }

    // 由例句中的字推回可能的原形；part 限制原形的詞性，避免把無關的字當成變化形。
    function wordForms(text) {
        const word = normalize(text), forms = [{ key: word }];
        const add = (key, part) => { if (key.length > 1) forms.push({ key, part }); };
        if (Object.hasOwn(CONTRACTIONS, word)) add(CONTRACTIONS[word]);
        const base = word.replace(/n't$|'(?:s|re|ve|ll|d|m)$/, '');
        if (base !== word) forms.push({ key: base });
        if (IRREGULAR.has(base)) add(IRREGULAR.get(base), 'verb');
        const strip = (suffix, part) => {
            if (!base.endsWith(suffix)) return;
            const stem = base.slice(0, -suffix.length);
            if (!/[aeiouy]/.test(stem)) return; // bed、king 等不是變化形
            if (stem.endsWith('i')) add(stem.slice(0, -1) + 'y', part);
            if (/([^aeiou])\1$/.test(stem)) add(stem.slice(0, -1), part);
            add(stem, part); add(stem + 'e', part);
        };
        if (/[^s]s$/.test(base)) {
            if (base.endsWith('ies')) add(base.slice(0, -3) + 'y', 'inflected');
            if (base.endsWith('ves')) { add(base.slice(0, -3) + 'f', 'inflected'); add(base.slice(0, -3) + 'fe', 'inflected'); }
            add(base.slice(0, -1), 'inflected');
            if (base.endsWith('es')) add(base.slice(0, -2), 'inflected');
        }
        strip('ed', 'verb'); strip('ing', 'verb');
        strip('er', 'compared'); strip('est', 'compared');
        return forms;
    }

    // 不規則及拼法有例外的動詞：過去式、過去分詞、三單、現在分詞。
    // 斜線分隔可接受的不同形式；空字串表示該形式不存在。
    const specialVerbForms = {
        be: ['was/were', 'been', 'is', 'being'],
        have: ['had', 'had', 'has'], do: ['did', 'done', 'does'],
        go: ['went', 'gone', 'goes'], say: ['said', 'said', 'says'],
        can: ['could', '', '', ''], may: ['might', '', '', ''],
        shall: ['should', '', '', ''], will: ['would', '', '', ''],
        must: ['', '', '', ''], ought: ['', '', '', ''],
        arise: ['arose', 'arisen'], awake: ['awoke/awaked', 'awoken/awaked'],
        bear: ['bore', 'borne/born'], beat: ['beat', 'beaten'],
        become: ['became', 'become'], begin: ['began', 'begun', 'begins', 'beginning'],
        bend: ['bent', 'bent'], bet: ['bet/betted', 'bet/betted'],
        bind: ['bound', 'bound'], bite: ['bit', 'bitten'],
        bleed: ['bled', 'bled'], blow: ['blew', 'blown'], break: ['broke', 'broken'],
        breed: ['bred', 'bred'], bring: ['brought', 'brought'],
        broadcast: ['broadcast/broadcasted', 'broadcast/broadcasted'],
        build: ['built', 'built'], burn: ['burned/burnt', 'burned/burnt'],
        burst: ['burst', 'burst'], buy: ['bought', 'bought'],
        cast: ['cast', 'cast'], catch: ['caught', 'caught'],
        choose: ['chose', 'chosen'], cling: ['clung', 'clung'],
        come: ['came', 'come'], cost: ['cost', 'cost'], creep: ['crept', 'crept'],
        cut: ['cut', 'cut'], deal: ['dealt', 'dealt'], dig: ['dug', 'dug'],
        dive: ['dived/dove', 'dived'], draw: ['drew', 'drawn'],
        dream: ['dreamed/dreamt', 'dreamed/dreamt'], drink: ['drank', 'drunk'],
        drive: ['drove', 'driven'], eat: ['ate', 'eaten'], fall: ['fell', 'fallen'],
        feed: ['fed', 'fed'], feel: ['felt', 'felt'], fight: ['fought', 'fought'],
        find: ['found', 'found'], fit: ['fit/fitted', 'fit/fitted'],
        flee: ['fled', 'fled'], fling: ['flung', 'flung'], fly: ['flew', 'flown'],
        forbid: ['forbade/forbad', 'forbidden', 'forbids', 'forbidding'],
        forget: ['forgot', 'forgotten', 'forgets', 'forgetting'],
        forgive: ['forgave', 'forgiven'], freeze: ['froze', 'frozen'],
        get: ['got', 'gotten/got'], give: ['gave', 'given'], grind: ['ground', 'ground'], grow: ['grew', 'grown'],
        hang: ['hung', 'hung'], hear: ['heard', 'heard'], hide: ['hid', 'hidden'],
        hit: ['hit', 'hit'], hold: ['held', 'held'], hurt: ['hurt', 'hurt'],
        keep: ['kept', 'kept'], kneel: ['knelt/kneeled', 'knelt/kneeled'],
        know: ['knew', 'known'], lay: ['laid', 'laid'], lead: ['led', 'led'],
        lean: ['leaned/leant', 'leaned/leant'], leap: ['leaped/leapt', 'leaped/leapt'],
        learn: ['learned/learnt', 'learned/learnt'], leave: ['left', 'left'],
        lend: ['lent', 'lent'], let: ['let', 'let'], light: ['lit/lighted', 'lit/lighted'],
        lose: ['lost', 'lost'], make: ['made', 'made'], mean: ['meant', 'meant'],
        meet: ['met', 'met'], mistake: ['mistook', 'mistaken'],
        mow: ['mowed', 'mown/mowed'], overtake: ['overtook', 'overtaken'],
        overcome: ['overcame', 'overcome'], pay: ['paid', 'paid'],
        prove: ['proved', 'proven/proved'], put: ['put', 'put'],
        quit: ['quit/quitted', 'quit/quitted'], read: ['read', 'read'],
        rebuild: ['rebuilt', 'rebuilt'], redo: ['redid', 'redone', 'redoes'],
        ride: ['rode', 'ridden'], ring: ['rang', 'rung'], rise: ['rose', 'risen'],
        run: ['ran', 'run'], seek: ['sought', 'sought'], sell: ['sold', 'sold'],
        send: ['sent', 'sent'], set: ['set', 'set'], shake: ['shook', 'shaken'],
        shed: ['shed', 'shed'], shine: ['shone/shined', 'shone/shined'],
        shoot: ['shot', 'shot'], show: ['showed', 'shown/showed'],
        shrink: ['shrank/shrunk', 'shrunk/shrunken'], shut: ['shut', 'shut'],
        sing: ['sang', 'sung'], sink: ['sank/sunk', 'sunk'], sit: ['sat', 'sat'],
        slay: ['slew', 'slain'], sleep: ['slept', 'slept'], slide: ['slid', 'slid'],
        smell: ['smelled/smelt', 'smelled/smelt'], sow: ['sowed', 'sown/sowed'],
        speak: ['spoke', 'spoken'], speed: ['sped/speeded', 'sped/speeded'],
        spell: ['spelled/spelt', 'spelled/spelt'], spend: ['spent', 'spent'],
        spill: ['spilled/spilt', 'spilled/spilt'], spin: ['spun', 'spun'],
        spit: ['spat/spit', 'spat/spit'], split: ['split', 'split'],
        spoil: ['spoiled/spoilt', 'spoiled/spoilt'], spread: ['spread', 'spread'],
        spring: ['sprang/sprung', 'sprung'], stand: ['stood', 'stood'],
        steal: ['stole', 'stolen'], stick: ['stuck', 'stuck'],
        sting: ['stung', 'stung'], stink: ['stank/stunk', 'stunk'],
        strike: ['struck', 'struck/stricken'], string: ['strung', 'strung'],
        swear: ['swore', 'sworn'], sweep: ['swept', 'swept'],
        swim: ['swam', 'swum'], swing: ['swung', 'swung'],
        take: ['took', 'taken'], teach: ['taught', 'taught'], tear: ['tore', 'torn'],
        tell: ['told', 'told'], think: ['thought', 'thought'], throw: ['threw', 'thrown'],
        tread: ['trod', 'trodden/trod'], undergo: ['underwent', 'undergone', 'undergoes'],
        understand: ['understood', 'understood'], undo: ['undid', 'undone', 'undoes'],
        upset: ['upset', 'upset', 'upsets', 'upsetting'],
        wake: ['woke/waked', 'woken/waked'], wear: ['wore', 'worn'],
        weave: ['wove/weaved', 'woven/weaved'], weep: ['wept', 'wept'],
        wet: ['wet/wetted', 'wet/wetted'], win: ['won', 'won'], wind: ['wound', 'wound'],
        withdraw: ['withdrew', 'withdrawn'], withstand: ['withstood', 'withstood'],
        wring: ['wrung', 'wrung'], write: ['wrote', 'written'],
        cancel: ['canceled/cancelled', 'canceled/cancelled', 'cancels', 'canceling/cancelling'],
        focus: ['focused/focussed', 'focused/focussed', 'focuses/focusses', 'focusing/focussing'],
        fuel: ['fueled/fuelled', 'fueled/fuelled', 'fuels', 'fueling/fuelling'],
        label: ['labeled/labelled', 'labeled/labelled', 'labels', 'labeling/labelling'],
        travel: ['traveled/travelled', 'traveled/travelled', 'travels', 'traveling/travelling'],
        marvel: ['marveled/marvelled', 'marveled/marvelled', 'marvels', 'marveling/marvelling'],
        model: ['modeled/modelled', 'modeled/modelled', 'models', 'modeling/modelling'],
        signal: ['signaled/signalled', 'signaled/signalled', 'signals', 'signaling/signalling'],
        benefit: ['benefited/benefitted', 'benefited/benefitted', 'benefits', 'benefiting/benefitting'],
        worship: ['worshiped/worshipped', 'worshiped/worshipped', 'worships', 'worshiping/worshipping'],
        age: ['aged', 'aged', 'ages', 'aging/ageing'],
        dye: ['dyed', 'dyed', 'dyes', 'dyeing'],
        quiz: ['quizzed', 'quizzed', 'quizzes', 'quizzing'],
        singe: ['singed', 'singed', 'singes', 'singeing'],
        see: ['saw', 'seen', 'sees', 'seeing']
    };

    const stressedFinalConsonantVerbs = new Set(`admit allot commit compel concur confer control defer deter
        embed emit equip excel expel format incur infer occur omit permit prefer propel rebel recur refer
        regret remit repel submit transfer transmit`.split(/\s+/));

    const verbSpellingVariants = {
        analyze: 'analyse', apologize: 'apologise', authorize: 'authorise', center: 'centre',
        color: 'colour', criticize: 'criticise', emphasize: 'emphasise', favor: 'favour',
        honor: 'honour', humor: 'humour', labor: 'labour', memorize: 'memorise',
        organize: 'organise', practice: 'practise', realize: 'realise', recognize: 'recognise',
        specialize: 'specialise', summarize: 'summarise', valorize: 'valorise'
    };

    // 題庫中只收錄變化形式、以及常見自訂單字的原形，用於反查規則動詞。
    const extraRegularVerbBases = `accept achieve add admire agree allow announce appear apply arrive ask avoid
        bake believe borrow call care carry change chase claim clap clean close collect compare complain complete
        continue cook copy correct count create cry dance decide delay deny describe develop divide dress drop
        earn employ emphasize encourage enjoy enter examine exercise explain fill finish fix follow greet guess
        happen hate help hike hope host identify improve include introduce invite join jump kick kiss laugh like
        lie listen live lock look love manage marry measure miss motion move nail name need nod notice object offer
        open order paint park pass phone pick plan plant play practice prefer prepare press print promise propose
        pull push raise reach receive remember remind remove repeat reply report rest return roll rush save search
        seem share shop shout sign skate slip smile smoke snow solve start stay step stop struggle study suggest
        support talk taste thank touch train try turn use visit wait walk want wash watch wave wish work worry wrap
        book calm cash cheat check cool depend end fail figure fool graduate heat knock line piece point rely suffer warm`;

    // 一般片語可能以兼作動詞的名詞、形容詞或分詞開頭。
    const nonVerbPhrases = new Set([
        'according to', 'board game', 'boarding pass', 'business trip', 'close to', 'fairy tale',
        'fire department', 'greeting card', 'main course', 'parking lot', 'public transport',
        'right away', 'right now', 'thanks to', 'to date', 'weather report'
    ]);

    function hasVerbPartOfSpeech(word) {
        const pos = String(word.詞性 ?? '').toLowerCase();
        return /(?:^|[^a-z])v\.|\bverb\b/.test(pos);
    }

    function isSingleVerb(word) {
        const pos = String(word.詞性 ?? '').toLowerCase();
        return hasVerbPartOfSpeech(word) && !/v\.\s*phr\.|phrasal/.test(pos)
            && /^[a-z]+(?:-[a-z]+)*$/i.test(String(word.單字 ?? '').trim());
    }

    function getPhraseVerbSpelling(word, explicitVerb, allWords, commonWordsList) {
        const pos = String(word.詞性 ?? '').trim().toLowerCase();
        if (!explicitVerb && !/^(?:ph\.?|phr\.?|phrase|id\.?|idiom)$/.test(pos)) return null;

        const phrase = String(word.單字 ?? '').trim().toLowerCase().replace(/’/g, "'");
        const tokens = phrase.match(/[a-z]+(?:['-][a-z]+)*/g) || [];
        if (tokens.length < 2 || (!explicitVerb && nonVerbPhrases.has(tokens.join(' ')))) return null;

        // 片語有時含主詞、助動詞或否定副詞，只取後方的主要動詞。
        const subject = /^(?:i|you|he|she|it|we|they|someone|somebody)$/;
        if (/^(?:when|if)$/.test(tokens[0]) && subject.test(tokens[1])) tokens.shift();
        if (subject.test(tokens[0])) tokens.shift();
        if (/^(?:never|not|to)$/.test(tokens[0])) tokens.shift();
        const modal = /^(?:can|could|may|might|must|shall|should|will|would|can't|cannot|couldn't|mayn't|mightn't|mustn't|shan't|shouldn't|won't|wouldn't|don't|doesn't|didn't)$/;
        if (tokens.length > 1 && modal.test(tokens[0])) tokens.shift();
        if (/^(?:do|does|did)$/.test(tokens[0]) && tokens[1] === 'not') tokens.shift();
        if (/^(?:never|not)$/.test(tokens[0])) tokens.shift();

        const contractedAuxiliaries = {
            "isn't": 'is', "aren't": 'are', "wasn't": 'was', "weren't": 'were',
            "haven't": 'have', "hasn't": 'has', "hadn't": 'had'
        };
        if (Object.hasOwn(contractedAuxiliaries, tokens[0])) tokens[0] = contractedAuxiliaries[tokens[0]];
        // 完成式與進行式可能連用，但 be + 形容詞／過去分詞的片語仍取 be。
        while (tokens.length > 1 && /^(?:have|has|had|be|am|is|are|was|were|been|being)$/.test(tokens[0])) {
            const formIndex = /^(?:have|has|had)$/.test(tokens[0]) ? 3 : 4;
            const nextIndex = /^(?:already|just|not|never|still)$/.test(tokens[1]) ? 2 : 1;
            const next = tokens[nextIndex];
            if (!next || (formIndex === 4 && !next.endsWith('ing'))) break;
            const forms = getVerbForms({ ...word, 單字: next, 詞性: 'v.' }, allWords, commonWordsList);
            if (!forms?.[formIndex].split('/').includes(next)) break;
            tokens.splice(0, nextIndex);
        }

        // 一般介詞、冠詞或限定詞開頭的片語，不應搜尋後方的動詞或名詞。
        if (!explicitVerb && /^(?:a|an|the|at|on|in|of|out|up|by|for|from|with|without|after|before|around|over|under|off|as|instead|all|every|several|more|sooner|first|how|now|so)$/.test(tokens[0])) return null;
        return tokens[0] || null;
    }

    function getRegularVerbForms(base) {
        const stem = base.split('-').pop();
        const third = /[^aeiou]y$/.test(stem) ? `${base.slice(0, -1)}ies`
            : /(?:s|x|z|ch|sh|o)$/.test(stem) ? `${base}es` : `${base}s`;
        const consonantStem = stem.replace(/qu/g, 'q');
        const consonantVowelConsonant = /[bcdfghjklmnpqrstvwxyz][aeiou][bcdfghjklmnpqrstvz]$/.test(consonantStem);
        const vowelGroups = (consonantStem.match(/[aeiouy]+/g) || []).length;
        const doubleFinal = stressedFinalConsonantVerbs.has(stem) || (consonantVowelConsonant && vowelGroups === 1);
        const doubled = doubleFinal ? base + base.slice(-1) : base;
        const past = /[^aeiou]y$/.test(stem) ? `${base.slice(0, -1)}ied`
            : stem.endsWith('e') ? `${base}d` : /ic$/.test(stem) ? `${base}ked` : `${doubled}ed`;
        const ing = /ie$/.test(stem) ? `${base.slice(0, -2)}ying`
            : /(?:ee|ye|oe)$/.test(stem) ? `${base}ing`
            : stem.endsWith('e') ? `${base.slice(0, -1)}ing`
            : /ic$/.test(stem) ? `${base}king` : `${doubled}ing`;
        return [base, third, past, past, ing];
    }

    function getVerbFormsForBase(base, meaning = '') {
        // lie 的兩種意思有不同過去式；「出生」用 born，「懸掛」用 hung。
        if (base === 'lie' && /躺|臥|位於|坐落|座落|平放|在於/.test(meaning)) {
            return ['lie', 'lies', 'lay', 'lain', 'lying'];
        }
        if (base === 'hang' && /絞死|吊死|絞刑/.test(meaning)) {
            return ['hang', 'hangs', 'hanged', 'hanged', 'hanging'];
        }
        if (base === 'cost' && /估價|估算|核算/.test(meaning)) {
            return getRegularVerbForms(base);
        }
        const alternate = Object.hasOwn(verbSpellingVariants, base) ? verbSpellingVariants[base] : null;
        if (alternate) {
            const alternateForms = getRegularVerbForms(alternate);
            return getRegularVerbForms(base).map((form, index) =>
                [...new Set([form, alternateForms[index]])].join('/'));
        }
        const [original, third, past, participle, ing] = getRegularVerbForms(base);
        const special = Object.hasOwn(specialVerbForms, base) ? specialVerbForms[base] : [];
        return [original, special[2] ?? third, special[0] ?? past, special[1] ?? participle, special[3] ?? ing];
    }

    function findRegularVerbBase(spelling, matchesInflection, commonWordsList) {
        const candidates = new Set();
        let doubledStem = null;
        if (spelling.endsWith('s')) candidates.add(spelling.slice(0, -1));
        if (spelling.endsWith('es')) candidates.add(spelling.slice(0, -2));
        if (/(?:ies|ied)$/.test(spelling)) candidates.add(`${spelling.slice(0, -3)}y`);
        if (spelling.endsWith('ed')) {
            const stem = spelling.slice(0, -2);
            candidates.add(spelling.slice(0, -1));
            candidates.add(stem);
            if (/(.)\1$/.test(stem)) {
                doubledStem = stem.slice(0, -1);
                candidates.add(doubledStem);
            }
            if (stem.endsWith('ick')) candidates.add(stem.slice(0, -1));
        }
        if (spelling.endsWith('ing')) {
            const stem = spelling.slice(0, -3);
            candidates.add(stem);
            candidates.add(`${stem}e`);
            if (/(.)\1$/.test(stem)) {
                doubledStem = stem.slice(0, -1);
                candidates.add(doubledStem);
            }
            if (stem.endsWith('ick')) candidates.add(stem.slice(0, -1));
            if (stem.endsWith('y')) candidates.add(`${stem.slice(0, -1)}ie`);
        }
        // 以本機常用字表確認候選字存在，並重新套用變化規則核對拼字。
        return commonWordsList?.find(base => base.length >= 2 && candidates.has(base) && matchesInflection(base))
            || (doubledStem && matchesInflection(doubledStem) ? doubledStem : null);
    }

    function getVerbForms(word, allWords, commonWordsList) {
        const explicitVerb = hasVerbPartOfSpeech(word);
        const singleVerb = isSingleVerb(word);
        const spelling = singleVerb ? word.單字.trim().toLowerCase() : getPhraseVerbSpelling(word, explicitVerb, allWords, commonWordsList);
        if (!spelling) return null;
        const meaning = String(word.中文 ?? '');
        // 有些教材直接將同一動詞的原形、過去式、過去分詞合寫。
        const triple = spelling.split('-');
        if (triple.length === 3) {
            const forms = getVerbFormsForBase(triple[0], meaning);
            if (forms[2].split('/').includes(triple[1]) && forms[3].split('/').includes(triple[2])) return forms;
            return null;
        }

        if (/^(am|are)$/.test(spelling)) return getVerbFormsForBase('be');
        if (spelling === 'born') return getVerbFormsForBase('bear');
        if (spelling === 'lain' || (spelling === 'lay' && /躺|臥|位於/.test(meaning))) {
            return ['lie', 'lies', 'lay', 'lain', 'lying'];
        }
        if (spelling === 'hanged') return getVerbFormsForBase('hang', '絞死');
        if (spelling === 'saw' && /鋸/.test(meaning)) return ['saw', 'saws', 'sawed', 'sawn/sawed', 'sawing'];

        // 同樣的拼字也可能是另一個動詞的原形，依中文詞義判斷。
        const regularHomographs = {
            found: /創立|建立|創建|創辦/, fell: /砍|擊倒/,
            bound: /跳躍|限制|劃界/, wound: /傷|受傷/, ground: /接地|禁足|擱淺/,
            rose: /玫瑰/, rent: /租/,
            costed: /估價|估算|核算/
        };
        if (Object.hasOwn(regularHomographs, spelling) && regularHomographs[spelling].test(meaning)) {
            return getRegularVerbForms(spelling === 'costed' ? 'cost' : spelling);
        }
        if (spelling === 'lie' || Object.hasOwn(specialVerbForms, spelling)) return getVerbFormsForBase(spelling, meaning);

        function matchesInflection(base) {
            return base !== spelling && getVerbFormsForBase(base, meaning).slice(1)
                .some(forms => forms.split('/').includes(spelling));
        }

        const irregularBase = Object.keys(specialVerbForms).find(matchesInflection);
        if (irregularBase) return getVerbFormsForBase(irregularBase, meaning);
        const spellingVariantBase = Object.keys(verbSpellingVariants).find(base => base === spelling
            || verbSpellingVariants[base] === spelling || matchesInflection(base));
        if (spellingVariantBase) return getVerbFormsForBase(spellingVariantBase, meaning);
        const extraBases = extraRegularVerbBases.split(/\s+/);
        const regularBases = extraBases.concat(allWords.filter(isSingleVerb)
            .map(item => item.單字.trim().toLowerCase()));
        // 規則變化從已知原形反查，避免把原形本身的 -s、-ed、-ing 誤當成字尾。
        const regularBase = extraBases.includes(spelling) ? spelling : regularBases.find(matchesInflection)
            || (explicitVerb && (word.sheet === '自訂' || !singleVerb) ? findRegularVerbBase(spelling, matchesInflection, commonWordsList) : null);
        if (!explicitVerb && !regularBase && !regularBases.includes(spelling)) return null;
        return getVerbFormsForBase(regularBase || spelling, meaning);
    }

    const VERB_FORMS_CSS = `
        .verb-form-trigger {
            background: #667eea;
            color: white;
            border: none;
            border-radius: 4px;
            padding: 4px 8px;
            font-size: 0.9em;
            white-space: nowrap;
            cursor: pointer;
        }

        .verb-form-trigger:hover {
            background: #5568d3;
        }

        .verb-forms-dialog {
            box-sizing: border-box;
            padding: 0;
            width: max-content;
            min-width: min(480px, calc(100% - 32px));
            max-width: calc(100% - 32px);
            max-height: calc(100% - 32px);
            margin: auto;
            background: #3a3a52;
            color: #b8b8b8;
            border: 0;
            border-radius: 8px;
            box-shadow: 0 8px 32px rgba(0, 0, 0, 0.4);
            overflow: auto;
        }

        .verb-forms-dialog::backdrop {
            background: rgba(0, 0, 0, 0.6);
        }

        .verb-forms-header {
            display: flex;
            justify-content: space-between;
            align-items: center;
            padding: 15px 20px;
            border-bottom: 1px solid #4a4a60;
            gap: 12px;
            font-size: 1.1em;
            font-weight: bold;
        }

        .verb-forms-close {
            background: #f44336;
            color: white;
            border: none;
            border-radius: 4px;
            padding: 6px 16px;
            cursor: pointer;
            font-weight: 600;
            font-size: 1.1em;
            flex-shrink: 0;
        }

        .verb-forms-close:hover {
            background: #da190b;
        }

        .modal-verb-forms {
            display: flex;
            flex-direction: column;
            gap: 12px;
            padding: 16px 20px;
            font-size: 1.25em;
        }

        .verb-form-row {
            display: flex;
            justify-content: flex-start;
            align-items: flex-start;
            gap: 12px;
        }

        .verb-form-group {
            display: inline-flex;
            flex-wrap: wrap;
            align-items: center;
            gap: 4px;
            white-space: nowrap;
            min-width: 0;
            max-width: 100%;
        }

        .verb-form-label {
            border: 1px solid #ffa500;
            background: #ffa500;
            border-radius: 3px;
            padding: 1px 4px;
            font-size: 1em;
            color: #252535;
        }

        .verb-form-button {
            border: 0;
            background: none;
            color: white;
            font: inherit;
            font-size: clamp(1.5rem, 6vw, 1.8rem);
            padding: 6px 0;
            cursor: pointer;
            max-width: 100%;
            text-align: left;
            overflow-wrap: anywhere;
            white-space: normal;
        }

        .verb-form-button.is-playing, .verb-form-button.wl-speaking {
            color: #ffa500;
        }

    `;

    const CSS = `
        .wl-word { cursor: pointer; border-radius: 3px; }
        .wl-word:hover { background: #5c5172; }
        .wl-word:focus-visible { outline: 2px solid #a2e8ff; outline-offset: 1px; }
        .wl-word.wl-selected, .wl-word.wl-speaking { background: #ffdf55; color: #191919; }
        .wl-word.wl-selected *, .wl-word.wl-speaking * { color: inherit; }
        .wl-item-selected { background: #ffdf5540 !important; border-radius: 3px; }
        .wl-menu { position: fixed; z-index: 10010; display: flex; flex-wrap: wrap; gap: 4px; width: max-content; max-width: calc(100vw - 16px); padding: 5px; background: #272945; border: 1px solid #77718e; border-radius: 10px; box-shadow: 0 4px 18px #0009; font: 16px/1.55 system-ui, "Microsoft JhengHei", sans-serif; }
        .wl-menu[hidden] { display: none; }
        .wl-menu button, .wl-dialog .wl-button { width: auto; margin: 0; padding: 7px 11px; border: 1px solid #3c3f61; border-radius: 8px; background: #272944; color: #f6f2ff; font: inherit; white-space: nowrap; cursor: pointer; text-decoration: none; }
        .wl-menu button:hover, .wl-dialog .wl-button:hover { border-color: #fbd276; }
        .wl-menu .wl-match > span { background: #fbd276; color: #242030; border-radius: 2px; }
        .wl-dialog { box-sizing: border-box; width: min(620px, calc(100vw - 24px)); max-width: none; max-height: 86dvh; margin: auto; padding: 0; overflow-y: auto; border: 1px solid #77718e; border-radius: 14px; background: #20223a; color: #f6f2ff; box-shadow: 0 15px 60px #000a; font: 23px/1.25 system-ui, "Microsoft JhengHei", sans-serif; }
        .wl-dialog::backdrop { background: #080913bc; }
        .wl-header { position: sticky; top: 0; z-index: 1; display: flex; align-items: center; gap: 8px; padding: 13px 16px; background: #272945; border-bottom: 1px solid #3c3f61; }
        .wl-header h2 { flex: 1; margin: 0; font-size: inherit; color: inherit; }
        .wl-dialog .wl-header .wl-button { padding: 3px 10px; }
        .wl-dialog .wl-header .wl-translate { border-color: transparent; background: #a2e8ff; color: #172b45; }
        .wl-body { padding: 16px; overflow-wrap: anywhere; }
        .wl-body p { margin: 4px 0; }
        .wl-category { display: flex; align-items: baseline; gap: 6px; margin-bottom: 12px; }
        .wl-category > span { min-width: 0; padding: 4px 10px; border-radius: 8px; background: #dbeafe; color: #172b45; }
        .wl-dialog .wl-marker { flex-shrink: 0; margin: 0; padding: 0 5px; border: 0; background: transparent; font: inherit; cursor: pointer; }
        .wl-dialog .wl-title { margin: 0; padding: 0; border: 0; border-radius: 3px; background: transparent; color: #fff; font: inherit; font-weight: 800; text-align: left; cursor: pointer; }
        .wl-dialog .wl-title.wl-speaking { background: #ffdf55; color: #191919; }
        .wl-note { color: #a8abc6; }
        .wl-part { display: inline-block; margin-right: 6px; padding: 1px 5px; border: 1px solid #000; border-radius: 4px; background: #ffa500; color: #000; font-size: .75em; vertical-align: middle; }
        .wl-dialog .verb-form-trigger { margin-right: 6px; font-size: .75em; vertical-align: middle; }
        .wl-example { margin-top: 8px; padding: 6px 10px; border-radius: 8px; background: #272945; }
        .wl-example > div { cursor: pointer; }
        .wl-body input { box-sizing: border-box; display: block; width: 100%; margin-top: 8px; padding: 8px; border: 1px solid #3c3f61; border-radius: 8px; background: #272944; color: inherit; font: inherit; }
        .wl-dialog .wl-add { margin-top: 12px; border-color: #ffe9a5; background: #fbd276; color: #242030; font-weight: 700; }
        .wl-dialog .wl-add:disabled { opacity: .45; cursor: default; }`;

    function element(tag, text, className) {
        const node = document.createElement(tag);
        if (text !== undefined) node.textContent = text;
        if (className) node.className = className;
        return node;
    }
    function button(text, action, className) {
        const node = element('button', text, className);
        node.type = 'button'; node.onclick = action;
        return node;
    }

    async function translate(text) {
        const response = await fetch(`https://translate.googleapis.com/translate_a/single?client=gtx&sl=en&tl=zh-TW&dt=t&q=${encodeURIComponent(text)}`, { signal: AbortSignal.timeout(8000) });
        if (!response.ok) throw new Error('翻譯失敗');
        const result = (await response.json())[0].map(segment => segment[0]).join('').trim();
        if (!result) throw new Error('翻譯失敗');
        return result;
    }

    function createVerbForms(options) {
        document.head.append(element('style', VERB_FORMS_CSS));
        const verbFormsDialog = element('dialog', undefined, 'verb-forms-dialog');
        verbFormsDialog.id = 'verbFormsModal';
        verbFormsDialog.setAttribute('aria-label', '詞態變化');
        const verbFormsHeader = element('div', undefined, 'verb-forms-header');
        const verbFormsContent = element('div', undefined, 'modal-verb-forms');
        verbFormsContent.id = 'modalVerbForms';
        verbFormsHeader.append(element('span', '詞態變化'), button('關閉', () => verbFormsDialog.close(), 'verb-forms-close'));
        verbFormsDialog.append(verbFormsHeader, verbFormsContent);
        document.body.append(verbFormsDialog);

        function bindVerbFormsButton(trigger, word) {
            const forms = getVerbForms(word, options.getWords(), options.getCommonWords?.());
            trigger.hidden = !forms;
            trigger.onclick = forms ? event => {
                event.stopPropagation();
                openVerbFormsModal(forms);
            } : null;
        }

        function openVerbFormsModal(forms) {
            const firstRow = element('div', undefined, 'verb-form-row');
            const secondRow = element('div', undefined, 'verb-form-row');
            const labels = ['原形', '三單', '過去', '過分', '現分'];
            const fullLabels = ['動詞原形', '第三人稱單數', '過去式', '過去分詞', '現在分詞'];
            forms.forEach((variants, index) => {
                if (!variants) return;
                const group = element('span', undefined, 'verb-form-group');
                const label = element('span', labels[index], 'verb-form-label');
                label.title = fullLabels[index];
                group.append(label);
                variants.split('/').forEach((form, variantIndex) => {
                    if (variantIndex) group.append('/');
                    const control = button(form, () => {
                        // read 在過去式及過去分詞的拼字相同，發音則為 /rɛd/。
                        const text = form === 'read' ? (index === 2 || index === 3 ? 'red' : 'reed') : form;
                        options.stop();
                        options.playVerbForm(text, control);
                    }, 'verb-form-button');
                    control.setAttribute('aria-label', `${fullLabels[index]} ${form}，播放發音`);
                    group.append(control);
                });
                (index < 2 ? firstRow : secondRow).append(group);
            });
            verbFormsContent.replaceChildren(...[firstRow, secondRow].filter(row => row.childElementCount));
            verbFormsDialog.showModal();
        }

        verbFormsDialog.addEventListener('click', event => {
            if (event.target === verbFormsDialog) verbFormsDialog.close();
        });

        verbFormsDialog.addEventListener('close', () => {
            if (verbFormsDialog.querySelector('.verb-form-button.is-playing, .verb-form-button.wl-speaking')) options.stop();
        });

        return { bindVerbFormsButton };
    }

    function create(options) {
        const passages = new WeakMap();
        let index = new Map(), maxTerms = 1, indexedWords = null, indexedCount = 0;
        let anchor = null, clearSelection = null, menuDismissed = false;
        let finishSpeech = null;
        let history = [];

        document.head.append(element('style', CSS));
        const menu = element('div', undefined, 'wl-menu');
        menu.hidden = true;
        menu.setAttribute('role', 'group'); menu.setAttribute('aria-label', '單字操作');
        const dialog = element('dialog', undefined, 'wl-dialog');
        const header = element('div', undefined, 'wl-header'), body = element('div', undefined, 'wl-body');
        const heading = element('h2');
        const back = button('← 返回', () => { stopAll(); history.pop(); renderWord(); }, 'wl-button');
        const link = element('a', 'Google 翻譯', 'wl-button wl-translate');
        link.target = '_blank'; link.rel = 'noopener noreferrer';
        const close = button('×', () => dialog.close(), 'wl-button');
        close.setAttribute('aria-label', '關閉');
        header.append(back, heading, link, close);
        dialog.append(header, body);

        document.body.append(menu, dialog);
        const { bindVerbFormsButton } = createVerbForms({
            getWords: options.getWords,
            getCommonWords: options.getCommonWords,
            stop: stopAll,
            playVerbForm(text, control) {
                if (options.playVerbForm) options.playVerbForm(text, control);
                else say(text, [control]);
            }
        });

        // ---- 單字庫 ----
        function entries(key) {
            const words = options.getWords();
            if (words !== indexedWords || words.length !== indexedCount) {
                index = new Map(); maxTerms = 1; indexedWords = words; indexedCount = words.length;
                for (const entry of words) {
                    const terms = String(entry.單字 ?? '').match(WORD);
                    if (!terms) continue;
                    const entryKey = normalize(terms.join(' '));
                    if (!index.has(entryKey)) index.set(entryKey, []);
                    index.get(entryKey).push(entry);
                    maxTerms = Math.max(maxTerms, terms.length);
                }
            }
            return index.get(key) || [];
        }
        function findEntry(text) {
            const terms = text.match(WORD);
            if (!terms) return null;
            if (terms.length > 1) return findPhraseEntry(terms);
            for (const { key, part } of wordForms(terms[0])) {
                const entry = entries(key).find(item => !part || !item.詞性 || PARTS[part].test(item.詞性));
                if (entry) return entry;
            }
            return null;
        }
        function findPhraseEntry(terms) {
            const middle = terms.slice(1, -1).map(normalize);
            for (const first of wordForms(terms[0])) for (const last of wordForms(terms.at(-1))) {
                const entry = entries([first.key, ...middle, last.key].join(' '))[0];
                if (entry) return entry;
            }
            return null;
        }
        function findPhrase(tokens, position, text) {
            entries('');
            for (let length = Math.min(maxTerms, tokens.length); length > 1; length--) {
                for (let first = Math.max(0, position - length + 1); first <= position && first + length <= tokens.length; first++) {
                    const range = tokens.slice(first, first + length);
                    if (range.some((token, i) => i && !/^\s+$/.test(text.slice(range[i - 1].end, token.start)))) continue;
                    if (findPhraseEntry(range.map(token => token.word))) return range;
                }
            }
            return null;
        }

        // ---- 例句 ----
        function attach(target, { play } = {}) {
            const text = target.textContent;
            const tokens = Array.from(text.matchAll(WORD), match => ({ word: match[0], start: match.index, end: match.index + match[0].length }));
            const walker = document.createTreeWalker(target, NodeFilter.SHOW_TEXT), nodes = [];
            for (let offset = 0; walker.nextNode(); offset += walker.currentNode.length) nodes.push({ node: walker.currentNode, offset });
            const locate = (position, isEnd) => {
                const item = nodes.findLast(({ offset }) => isEnd ? offset < position : offset <= position);
                return [item.node, position - item.offset];
            };
            // 由後往前包，前面的文字位置才不會改變。
            for (const token of [...tokens].reverse()) {
                const range = document.createRange();
                range.setStart(...locate(token.start, false));
                range.setEnd(...locate(token.end, true));
                const node = element('span', undefined, 'wl-word');
                node.append(range.extractContents());
                range.insertNode(node);
                node.tabIndex = 0;
                node.setAttribute('role', 'button');
                node.onclick = event => { event.stopPropagation(); showMenu(target, token); };
                node.onkeydown = event => {
                    if (event.key !== 'Enter' && event.key !== ' ') return;
                    event.preventDefault(); event.stopPropagation();
                    showMenu(target, token);
                };
                token.node = node;
            }
            passages.set(target, { text, tokens, play });
        }

        // ---- 操作選單 ----
        function closeMenu(restoreFocus = false) {
            if (menu.hidden) return;
            menu.hidden = true;
            clearSelection?.();
            clearSelection = null;
            if (restoreFocus) anchor?.focus({ preventScroll: true });
            anchor = null;
        }
        function select(nodes, className) {
            for (const node of nodes) node.classList.add(className);
            clearSelection = () => { for (const node of nodes) node.classList.remove(className); };
        }
        function menuButton(label, callback) {
            return button(label, event => { event.stopPropagation(); closeMenu(true); callback(); });
        }
        function openMenu(target, rect, buttons) {
            menu.replaceChildren(...buttons);
            // 原生 dialog 位於最上層，選單要放在同一個 dialog 內才看得到。
            (target.closest('dialog') || document.body).append(menu);
            menu.hidden = false;
            const margin = 8, gap = 5;
            const left = Math.max(margin, Math.min((rect.left + rect.right - menu.offsetWidth) / 2, window.innerWidth - menu.offsetWidth - margin));
            const above = rect.top - menu.offsetHeight - gap;
            const top = above >= margin ? above : Math.max(margin, Math.min(rect.bottom + gap, window.innerHeight - menu.offsetHeight - margin));
            menu.style.left = `${left}px`; menu.style.top = `${top}px`;
            menu.firstElementChild.focus({ preventScroll: true });
        }
        // 點單字以外的地方：反白 target，並在點擊處顯示 ▶，按下才呼叫 play。
        // 這次點擊若剛收起選單，就不再跳出新的。
        function showPlayMenu(target, { clientX, clientY }, play) {
            if (menuDismissed) return;
            stopAll();
            anchor = target;
            select([target], 'wl-item-selected');
            const playButton = menuButton('▶', play);
            playButton.setAttribute('aria-label', '從反白位置播放');
            openMenu(target, { left: clientX, right: clientX, top: clientY, bottom: clientY }, [playButton]);
        }
        function showMenu(target, token) {
            stopAll();
            const { text, tokens, play } = passages.get(target);
            const phrase = findPhrase(tokens, tokens.indexOf(token), text);
            anchor = token.node;
            const selected = phrase || [token], start = selected[0].start;
            const nodes = selected.map(item => item.node);
            select(nodes, 'wl-selected');
            const surface = text.slice(start, selected.at(-1).end);
            const lookup = (label, value) => {
                const control = menuButton('', () => openWord(value, target));
                control.append(element('span', label));
                control.classList.toggle('wl-match', Boolean(findEntry(value)));
                return control;
            };
            const playButton = menuButton('▶', () => { if (play) play(start); else speak(target, { start }); });
            playButton.setAttribute('aria-label', '從反白位置播放');
            openMenu(target, anchor.getBoundingClientRect(), [
                ...(phrase ? [lookup('片語', surface)] : []),
                lookup('單字', token.word),
                menuButton('發音', () => say(surface, nodes)),
                playButton
            ]);
        }

        // ---- 朗讀 ----
        function stop() {
            finishSpeech?.();
            window.speechSynthesis?.cancel();
        }
        function stopAll() { closeMenu(); options.stop?.(); stop(); }
        function utter(text, { onstart, onboundary, onfinish, onend }) {
            stop();
            if (!window.speechSynthesis || !window.SpeechSynthesisUtterance) return;
            const speech = new SpeechSynthesisUtterance(text);
            options.configureSpeech(speech);
            const finish = () => { if (finishSpeech === finish) finishSpeech = null; onfinish(); };
            const active = () => finishSpeech === finish;
            finishSpeech = finish;
            speech.onstart = () => { if (active()) onstart?.(speech); };
            speech.onboundary = event => { if (active()) onboundary?.(event); };
            speech.onend = () => { if (active()) { finish(); onend?.(); } };
            speech.onerror = () => { if (active()) finish(); };
            speechSynthesis.speak(speech);
        }
        function say(text, nodes) {
            const mark = on => nodes.forEach(node => node.classList.toggle('wl-speaking', on));
            utter(text, { onfinish: () => mark(false) });
            if (finishSpeech) mark(true);
        }
        // 從 start 唸到句尾並逐字反白；語音沒有提供字詞位置時依字長估算。
        function speak(target, { start = 0, onend } = {}) {
            const { text, tokens } = passages.get(target);
            const from = start || text.match(/^[\s=]*/)[0].length;
            const words = tokens.filter(token => token.start >= from);
            let active = -1, timer, hasBoundaries = false, total = 0;
            const weights = words.map((token, i) => {
                const offset = total, gap = text.slice(token.end, words[i + 1]?.start);
                total += .7 + token.word.length * .15 + (/[.!?]/.test(gap) ? .8 : /[,;:]/.test(gap) ? .45 : 0);
                return offset;
            });
            const highlight = i => {
                words[active]?.node.classList.remove('wl-speaking');
                active = i;
                words[i]?.node.classList.add('wl-speaking');
            };
            utter(text.slice(from), {
                onend,
                onfinish() { clearTimeout(timer); highlight(-1); },
                onstart(speech) {
                    if (!words.length) return;
                    const startedAt = performance.now(), pace = 185 / speech.rate;
                    const estimate = () => {
                        if (hasBoundaries) return;
                        const elapsed = performance.now() - startedAt;
                        const next = weights.findIndex(weight => weight * pace > elapsed);
                        highlight(next < 0 ? words.length - 1 : next - 1);
                        if (next > 0) timer = setTimeout(estimate, Math.max(1, weights[next] * pace - elapsed));
                    };
                    estimate();
                },
                onboundary(event) {
                    if (event.name === 'sentence' || !Number.isFinite(event.charIndex)) return;
                    const i = words.findIndex(token => token.end > event.charIndex + from);
                    if (i < 0) return;
                    if (i > 0) { hasBoundaries = true; clearTimeout(timer); }
                    highlight(i);
                }
            });
        }
        // 使用者直接點例句：先停掉頁面上其他聲音再唸整句。
        function play(target) { stopAll(); speak(target); }

        // ---- 查詢視窗 ----
        function openWord(surface, source) {
            stopAll();
            // 從外面的例句查詢時重新開始；在視窗內的例句查詢時可返回上一個字。
            if (!dialog.contains(source)) history = [];
            history.push({ surface, meaning: '' });
            renderWord();
            if (!dialog.open) dialog.showModal();
            close.focus({ preventScroll: true });
        }
        function markerButton(entry) {
            const key = `${entry.sheet}/${entry.tag}/${entry.單字}`;
            const marker = document.createElement('div');
            marker.className = 'wl-marker';
            return StudyMarker.mount(marker, () => options.getMarker(key), value => options.setMarker(entry, value));
        }
        async function renderWord() {
            const item = history.at(-1), { surface } = item;
            back.hidden = history.length < 2;
            back.style.display = back.hidden ? 'none' : '';
            heading.textContent = /\s/.test(surface) ? '片語' : '單字';
            link.href = `https://translate.google.com/?sl=en&tl=zh-TW&text=${encodeURIComponent(surface)}&op=translate`;
            dialog.scrollTop = 0;
            if (options.ready) {
                body.replaceChildren(element('p', '查詢中…', 'wl-note'));
                await options.ready;
                if (history.at(-1) !== item) return;
            }
            body.replaceChildren();
            const entry = findEntry(surface);
            if (entry) {
                const category = element('div', undefined, 'wl-category');
                category.append(markerButton(entry), element('span', `${entry.sheet} · ${entry.tag}`));
                body.append(category);
            }
            const title = button(surface, () => { stopAll(); say(surface, [title]); }, 'wl-title');
            body.append(title);
            const base = entry && entry.單字.toLowerCase() !== surface.toLowerCase() ? entry.單字 : '';
            const detail = [base, entry?.音標].filter(Boolean).join('　');
            if (detail) body.append(element('p', detail, 'wl-note'));
            const meaningRow = element('p'), meaning = element('span', entry?.中文 || item.meaning || '查詢中…');
            if (entry?.詞性) meaningRow.append(element('span', entry.詞性, 'wl-part'));
            if (entry) {
                const formsButton = button('變化', null, 'verb-form-trigger');
                formsButton.setAttribute('aria-haspopup', 'dialog');
                bindVerbFormsButton(formsButton, entry);
                if (!formsButton.hidden) meaningRow.append(formsButton);
            }
            meaningRow.append(meaning);
            body.append(meaningRow);
            if (entry?.例句) {
                const example = element('div', undefined, 'wl-example'), sentence = element('div', entry.例句);
                attach(sentence);
                sentence.onclick = () => play(sentence);
                example.append(sentence);
                if (entry.翻譯) example.append(element('p', entry.翻譯, 'wl-note'));
                body.append(example);
            }
            if (entry?.備註) body.append(element('p', entry.備註, 'wl-note'));

            let addButton;
            if (!entry) {
                const feedback = element('p', '', 'wl-note');
                feedback.setAttribute('role', 'status');
                addButton = button('加入自訂', () => {
                    try {
                        options.addCustom({ word: surface, meaning: item.meaning });
                        renderWord();
                    } catch { feedback.textContent = '儲存失敗，請再試一次。'; }
                }, 'wl-button wl-add');
                addButton.disabled = !item.meaning;
                body.append(addButton, feedback);
            }
            if (entry?.中文 || item.meaning) return;
            try {
                item.meaning = await translate(surface);
                meaning.textContent = item.meaning;
            } catch {
                meaning.textContent = '目前無法顯示中文，請使用 Google 翻譯。';
                if (addButton) {
                    const input = element('input');
                    input.type = 'text'; input.placeholder = '可自行輸入中文'; input.setAttribute('aria-label', '中文');
                    input.oninput = () => { item.meaning = input.value.trim(); };
                    meaningRow.append(input);
                }
            }
            if (addButton) addButton.disabled = false;
        }

        dialog.addEventListener('close', () => { history = []; stopAll(); });
        document.addEventListener('pointerdown', event => {
            menuDismissed = !menu.hidden && !menu.contains(event.target);
            if (menuDismissed) closeMenu();
        }, true);
        document.addEventListener('click', () => setTimeout(() => { menuDismissed = false; }), true);
        document.addEventListener('scroll', event => { if (!menu.contains(event.target)) closeMenu(); }, { capture: true, passive: true });
        document.addEventListener('keydown', event => {
            if (event.key !== 'Escape' || menu.hidden) return;
            event.preventDefault(); event.stopPropagation();
            closeMenu(true);
        }, true);
        window.addEventListener('resize', () => closeMenu());

        return { attach, speak, play, stop, showPlayMenu, closeMenu, findEntry, findPhrase, bindVerbFormsButton };
    }

    return { create, createVerbForms };
})();
