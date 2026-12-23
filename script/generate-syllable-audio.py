"""Generate Kokoro MP3 syllables and Microsoft Zira PCM WAV letter names for English study.

Run script/convert_en.js first. The ONNX model and voices are stored locally;
the browser receives only the resulting audio files and JSON index.
"""
import argparse
from concurrent.futures import ThreadPoolExecutor
import hashlib
import json
import os
import re
import string
import subprocess
import sys
import tempfile
import wave
from pathlib import Path


ROOT = Path(__file__).resolve().parents[1]
PREVIEW = ROOT / 'tmp/kokoro-preview'
VOICE = 'af_heart'
SAMPLE_RATE = 24000
FORMAT = 'kokoro-v1.0-fp32-af-heart-48kbps-v1'
LETTER_AUDIO_VOICE = 'zira-v1'
STRESS = {'ˈ', 'ˌ'}
VOWELS = {'i', 'ɪ', 'e', 'ɛ', 'æ', 'ɑ', 'ɔ', 'o', 'ʊ', 'u', 'ʌ', 'ɚ', 'ɝ', 'ə',
          'aɪ', 'aʊ', 'ɔɪ', 'eɪ', 'oʊ', 'l̩', 'm̩', 'n̩'}
PHONE_MAP = {'e': 'A', 'eɪ': 'A', 'o': 'O', 'oʊ': 'O', 'aɪ': 'I', 'aʊ': 'W', 'ɔɪ': 'Y',
             'ɚ': 'əɹ', 'ɝ': 'ɜɹ', 'r': 'ɹ', 'g': 'ɡ', 'tʃ': 'ʧ', 'dʒ': 'ʤ',
             'l̩': 'ᵊl', 'n̩': 'ᵊn', 'm̩': 'ᵊm'}
PHONE_PATTERN = re.compile(r'aɪ|aʊ|ɔɪ|eɪ|oʊ|tʃ|dʒ|tr|dr|[lmn]\u0329|.')
CONSONANT_HINTS = {'ch': {'tʃ'}, 'sh': {'ʃ'}, 'th': {'θ', 'ð'}, 'ph': {'f'}, 'ng': {'ŋ'},
                   'ck': {'k'}, 'dg': {'dʒ'}, 'tr': {'tr'}, 'dr': {'dr'}, 'gh': {'g', 'ɡ', 'f'},
                   'c': {'k', 's'}, 'g': {'g', 'ɡ', 'dʒ'}, 's': {'s', 'z', 'ʃ', 'ʒ'},
                   't': {'t', 'ʃ', 'tʃ'}, 'd': {'d', 'dʒ'}, 'x': {'k', 's', 'z'}, 'r': {'r'},
                   'y': {'j'}, 'n': {'n', 'ŋ'}}


def spelling_segments(word):
    spelling = word['單字']
    annotation = word.get('音節', '')
    if annotation.replace('-', '').lower() != spelling.replace('-', '').lower():
        annotation = spelling
    return [part for part in re.split(r'[-\s/()]+', annotation) if re.search('[A-Za-z]', part)]


def normalize_kk(text):
    return (text.strip().strip('[]').strip().replace('ˋ', 'ˈ').replace("'", 'ˈ')
            .replace('ˏ', 'ˌ').replace(',', 'ˌ').replace('!', 'l̩')
            .replace('ε', 'ɛ').replace('͡', '').replace('͜', ''))


def consonant_hints(spelling, initial):
    text = re.sub('[^a-z]', '', spelling.lower())
    match = re.match(r'[^aeiouy]*', text) if initial else re.search(r'[^aeiouy]*$', text)
    run = re.sub(r'(.)\1+', r'\1', match.group()) if match else ''
    graphemes = re.findall(r'ch|sh|th|ph|ng|ck|dg|tr|dr|gh|.', run)
    return [CONSONANT_HINTS.get(grapheme, {grapheme}) for grapheme in graphemes]


def hint_score(phones, hints, initial):
    if not initial:
        phones, hints = phones[::-1], hints[::-1]
    return sum(2 if phone in hint else -1 for phone, hint in zip(phones, hints)) - 0.75 * abs(len(phones) - len(hints))


def medial_boundary(cluster, left_spelling, right_spelling):
    default = len(cluster) // 2
    left_hints = consonant_hints(left_spelling, False)
    right_hints = consonant_hints(right_spelling, True)
    return max(range(len(cluster) + 1), key=lambda split: (
        hint_score(cluster[:split], left_hints, False) + hint_score(cluster[split:], right_hints, True),
        -abs(split - default)))


def syllabify(phones, spellings):
    """Preserve stress boundaries and use the written consonants to align the rest."""
    nuclei = [i for i, phone in enumerate(phones) if phone in VOWELS]
    if not nuclei:
        raise ValueError(f'Cannot find a syllable nucleus in {phones!r}')
    boundaries = [0]
    for index, (left, right) in enumerate(zip(nuclei, nuclei[1:])):
        stressed_boundary = next((i for i in range(left + 1, right) if phones[i] in STRESS), None)
        cluster = phones[left + 1:right]
        boundary = (stressed_boundary if stressed_boundary is not None else
                    left + 1 + medial_boundary(cluster, spellings[index], spellings[index + 1]))
        boundaries.append(boundary)
    boundaries.append(len(phones))
    return [phones[start:end] for start, end in zip(boundaries, boundaries[1:])]


def kokoro_phones(syllable):
    """Map KK vowels and syllabic consonants to Kokoro's Misaki inventory."""
    stress = next((phone for phone in syllable if phone in STRESS), '')
    output = []
    for phone in syllable:
        if phone in STRESS:
            continue
        if phone in VOWELS and stress:
            output.append(stress)
            stress = ''
        output.append(PHONE_MAP.get(phone, phone).replace('r', 'ɹ'))
    return ''.join(output)


def pronunciation_groups(word, variant):
    chunks = [PHONE_PATTERN.findall(chunk) for chunk in re.split(r'[\s.·-]+', variant.strip()) if chunk]
    counts = [sum(phone in VOWELS for phone in chunk) for chunk in chunks]
    indices = syllable_indices(word, sum(counts))
    spelling = spelling_segments(word)
    offset = 0
    groups = []
    phonetics = []
    complete = []
    for chunk, count in zip(chunks, counts):
        chunk_spellings = [spelling[index] for index in indices[offset:offset + count]]
        syllables = syllabify(chunk, chunk_spellings)
        tokens = [kokoro_phones(syllable) for syllable in syllables]
        groups.extend(tokens)
        phonetics.extend(''.join(syllable) for syllable in syllables)
        complete.append(''.join(tokens))
        offset += count
    separator = ' ' if re.search(r'[\s()/\-]', word['單字']) else ''
    return groups, phonetics, separator.join(complete)


def syllable_indices(word, count):
    spelling = spelling_segments(word)
    if len(spelling) == count:
        return list(range(count))
    # A printed abbreviation can correspond to several spoken syllables.
    indices = []
    for index, part in enumerate(spelling):
        repeat = {'sb': 3, 'sth': 2}.get(part.lower().rstrip('.'), 1)
        indices.extend([index] * repeat)
    if len(indices) == count:
        return indices
    raise ValueError(f'{word["單字"]} | {word["音節"]} | {word["音標"]}: {len(spelling)} spelling groups, {count} phonetic groups')


def entry_key(word):
    return json.dumps([word['單字'], word['音節'], word['音標']], ensure_ascii=False, separators=(',', ':'))


def build_plan(data):
    files = {}
    entries = {}
    errors = []

    def audio_file(phones):
        filename = hashlib.sha256(f'{FORMAT}\0{phones}'.encode()).hexdigest()[:24] + '.mp3'
        files[filename] = phones
        return filename

    for words in data.values():
        for word in words:
            key = entry_key(word)
            if key in entries or len(spelling_segments(word)) < 2:
                continue
            try:
                variants = []
                for variant in normalize_kk(word['音標']).split('/'):
                    groups, phonetics, whole = pronunciation_groups(word, variant)
                    indices = syllable_indices(word, len(groups))
                    variants.append({'syllables': [{'index': index, 'file': audio_file(phones), 'phonetic': phonetic}
                                                   for index, phones, phonetic in zip(indices, groups, phonetics)],
                                     'whole': audio_file(whole)})
                entries[key] = variants
            except ValueError as error:
                errors.append(str(error))
    return {'voice': VOICE, 'format': FORMAT, 'entries': entries, 'files': files}, sorted(set(errors))


def generate_letter_audio(letter_dir, np, regenerate=False):
    letter_dir.mkdir(parents=True, exist_ok=True)
    filenames = {letter: f'{letter}-{LETTER_AUDIO_VOICE}.wav' for letter in string.ascii_lowercase}
    if regenerate or any(not (letter_dir / name).is_file() for name in filenames.values()):
        # Use the English TTS engine's character spelling mode. Isolated Kokoro
        # phoneme tokens often have unnatural intonation for letter names.
        with tempfile.TemporaryDirectory(prefix='study-letter-voice-') as source_dir:
            powershell = r'''
$ErrorActionPreference = 'Stop'
Add-Type -AssemblyName System.Speech
$speaker = New-Object System.Speech.Synthesis.SpeechSynthesizer
try {
    $speaker.SelectVoice('Microsoft Zira Desktop')
    $format = New-Object System.Speech.AudioFormat.SpeechAudioFormatInfo(24000, [System.Speech.AudioFormat.AudioBitsPerSample]::Sixteen, [System.Speech.AudioFormat.AudioChannel]::Mono)
    foreach ($letter in 'ABCDEFGHIJKLMNOPQRSTUVWXYZ'.ToCharArray()) {
        $path = Join-Path $env:STUDY_LETTER_OUTPUT ($letter.ToString().ToLowerInvariant() + '.wav')
        $speaker.SetOutputToWaveFile($path, $format)
        $speaker.SpeakSsml('<speak version="1.0" xml:lang="en-US" xmlns="http://www.w3.org/2001/10/synthesis"><say-as interpret-as="characters">' + $letter + '</say-as></speak>')
        $speaker.SetOutputToNull()
    }
} finally {
    $speaker.Dispose()
}
'''
            subprocess.run(['powershell.exe', '-NoProfile', '-NonInteractive', '-Command', powershell],
                           env={**os.environ, 'STUDY_LETTER_OUTPUT': source_dir}, check=True)
            for letter, filename in filenames.items():
                with wave.open(str(Path(source_dir) / f'{letter}.wav'), 'rb') as source:
                    if (source.getnchannels(), source.getsampwidth(), source.getframerate()) != (1, 2, SAMPLE_RATE):
                        raise ValueError(f'Unexpected letter audio format: {letter}')
                    samples = np.frombuffer(source.readframes(source.getnframes()), dtype='<i2').astype(np.float32)
                peak = np.max(np.abs(samples))
                audible = np.flatnonzero(np.abs(samples) > max(8, peak * 0.002))
                if not len(audible) or peak < 100:
                    raise ValueError(f'Silent letter audio: {letter}')
                # Preserve quiet consonants while trimming the voice's long trailing silence.
                samples = samples[max(0, audible[0] - 1440):min(len(samples), audible[-1] + 1441)]
                samples *= 11000 / peak
                destination = letter_dir / filename
                temporary = destination.with_suffix('.tmp.wav')
                with wave.open(str(temporary), 'wb') as output:
                    output.setparams((1, 2, SAMPLE_RATE, 0, 'NONE', 'not compressed'))
                    output.writeframes(samples.astype('<i2').tobytes())
                temporary.replace(destination)
    return {letter: {'file': filename, 'bytes': (letter_dir / filename).stat().st_size}
            for letter, filename in filenames.items()}


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('--data', type=Path, default=ROOT / 'json/english.json')
    parser.add_argument('--model', type=Path, default=PREVIEW / 'model.onnx')
    parser.add_argument('--voices', type=Path, default=PREVIEW / 'voices.bin')
    parser.add_argument('--packages', type=Path, default=PREVIEW / 'packages')
    parser.add_argument('--plan-only', action='store_true')
    parser.add_argument('--regenerate-letters', action='store_true')
    args = parser.parse_args()

    plan, errors = build_plan(json.loads(args.data.read_text(encoding='utf-8')))
    print(f'{len(plan["entries"])} pronunciation entries, {len(plan["files"])} unique audio clips', flush=True)
    if errors:
        for error in errors:
            print(error, flush=True)
        raise SystemExit(f'{len(errors)} unmatched pronunciations')
    if args.plan_only:
        (PREVIEW / 'audio-plan.json').write_text(json.dumps(plan, ensure_ascii=False, indent=2), encoding='utf-8')
        return

    sys.path.insert(0, str(args.packages))
    import numpy as np
    import onnxruntime as ort
    try:
        import lameenc
    except ImportError:
        lameenc = None

    options = ort.SessionOptions()
    options.intra_op_num_threads = 6
    session = ort.InferenceSession(str(args.model), sess_options=options, providers=['CPUExecutionProvider'])
    vocab = None
    for value in session.get_modelmeta().custom_metadata_map.values():
        try:
            config = json.loads(value)
        except (TypeError, ValueError):
            continue
        if isinstance(config, dict) and isinstance(config.get('vocab'), dict):
            vocab = config['vocab']
            break
    if vocab is None:
        raise RuntimeError('The Kokoro ONNX model must contain its phoneme vocabulary.')
    with np.load(args.voices, allow_pickle=False) as voices:
        voice = np.asarray(voices[VOICE], dtype=np.float32)
    token_input = 'input_ids' if 'input_ids' in {item.name for item in session.get_inputs()} else 'tokens'
    missing = sorted({phone for phones in plan['files'].values() for phone in phones if phone not in vocab})
    if missing:
        raise ValueError(f'Unsupported Kokoro tokens: {missing}')

    audio_dir = ROOT / 'mp3/syllables'
    audio_dir.mkdir(parents=True, exist_ok=True)
    total = len(plan['files'])

    def synthesize(phones):
        tokens = [vocab[phone] for phone in phones]
        audio = np.asarray(session.run(None, {
            token_input: np.array([[0, *tokens, 0]], dtype=np.int64),
            'style': voice[min(len(tokens), len(voice)) - 1].reshape(1, 256),
            'speed': np.array([1.0], dtype=np.float32),
        })[0], dtype=np.float32).ravel()
        if not len(audio) or not np.isfinite(audio).all() or np.max(np.abs(audio)) < 0.001:
            raise ValueError(f'Silent or invalid audio: {phones!r}')
        # Keep a short margin around quiet consonants and remove long blank lead-in and tail.
        audible = np.flatnonzero(np.abs(audio) > max(0.0001, np.max(np.abs(audio)) * 0.002))
        if len(audible):
            audio = audio[max(0, audible[0] - 1440):min(len(audio), audible[-1] + 1441)]
        return audio

    plan['letters'] = generate_letter_audio(ROOT / 'audio/letters', np, args.regenerate_letters)

    def generate(item):
        filename, phones = item
        destination = audio_dir / filename
        if not destination.exists() or not destination.stat().st_size:
            audio = synthesize(phones)
            temporary = destination.with_suffix('.tmp.mp3')
            if lameenc is not None:
                encoder = lameenc.Encoder()
                encoder.set_bit_rate(48)
                encoder.set_in_sample_rate(SAMPLE_RATE)
                encoder.set_out_sample_rate(SAMPLE_RATE)
                encoder.set_channels(1)
                encoder.set_quality(2)
                pcm = (np.clip(audio, -1, 1) * 32767).astype('<i2').tobytes()
                temporary.write_bytes(encoder.encode(pcm) + encoder.flush())
            else:
                subprocess.run(['ffmpeg', '-hide_banner', '-loglevel', 'error', '-y', '-f', 'f32le',
                                '-ar', str(SAMPLE_RATE), '-ac', '1', '-i', 'pipe:0', '-b:a', '48k',
                                str(temporary)], input=audio.tobytes(), check=True)
            temporary.replace(destination)

    with ThreadPoolExecutor(max_workers=2) as executor:
        for index, _ in enumerate(executor.map(generate, plan['files'].items()), 1):
            if index % 100 == 0 or index == total:
                print(f'{index}/{total} audio clips ready', flush=True)

    plan['files'] = {filename: {'phonemes': phones, 'bytes': (audio_dir / filename).stat().st_size}
                     for filename, phones in plan['files'].items()}
    index_path = ROOT / 'json/syllable-audio.json'
    temporary = index_path.with_suffix('.tmp.json')
    temporary.write_text(json.dumps(plan, ensure_ascii=False, separators=(',', ':')), encoding='utf-8')
    temporary.replace(index_path)


if __name__ == '__main__':
    main()
