const fs = require('node:fs/promises');
const path = require('node:path');

const samples = {
    position: [['po', 'pə'], ['si', 'ˈzɪ'], ['tion', 'ʃən']],
    between: [['be', 'bɪ'], ['tween', 'ˈtwin']],
    beside: [['be', 'bɪ'], ['side', 'ˈsaɪd']]
};

async function main() {
    const key = process.env.SPEECH_KEY || process.env.AZURE_SPEECH_KEY;
    const region = process.env.SPEECH_REGION || process.env.AZURE_SPEECH_REGION;
    if (!key || !region || !/^[a-z0-9]+$/i.test(region)) {
        throw new Error('請在本機設定 SPEECH_KEY 及 SPEECH_REGION。');
    }

    const directory = path.join(__dirname, '../docs/syllable-preview');
    await fs.mkdir(directory, { recursive: true });

    for (const [word, syllables] of Object.entries(samples)) {
        const segments = syllables.map(([text, phonetic]) =>
            `<phoneme alphabet="ipa" ph="${phonetic}">${text}</phoneme>`
        ).join('<break time="400ms"/>');
        const ssml = `<speak version="1.0" xmlns="http://www.w3.org/2001/10/synthesis" xml:lang="en-US"><voice name="en-US-AvaNeural">${segments}<break time="600ms"/>${word}</voice></speak>`;

        const response = await fetch(`https://${region}.tts.speech.microsoft.com/cognitiveservices/v1`, {
            method: 'POST',
            headers: {
                'Ocp-Apim-Subscription-Key': key,
                'Content-Type': 'application/ssml+xml',
                'X-Microsoft-OutputFormat': 'audio-24khz-48kbitrate-mono-mp3',
                'User-Agent': 'study-syllable-preview'
            },
            body: ssml,
            signal: AbortSignal.timeout(30000)
        });

        if (!response.ok) {
            throw new Error(`${word} 語音合成失敗（HTTP ${response.status}）`);
        }
        const audio = Buffer.from(await response.arrayBuffer());
        if (!audio.length) throw new Error(`${word} 未取得音檔`);
        const filename = path.join(directory, `${word}.mp3`);
        await fs.writeFile(filename, audio);
        console.log(`${word}: ${audio.length} bytes`);
    }
}

main().catch(error => {
    console.error(error.message);
    process.exitCode = 1;
});
