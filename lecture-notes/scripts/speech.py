"""Local Chinese speech recognition and short WAV excerpts, using installed software."""
from pathlib import Path
import argparse
import importlib.util
import shutil
import subprocess
import sys
import wave

RATE = 16000
# PyAV runs in the Python that has it installed. The recognizer may use another Python.
DECODE = """
import av, sys
with av.open(sys.argv[1]) as audio:
    resample = av.AudioResampler(format='s16', layout='mono', rate=16000)
    for frame in audio.decode(audio=0):
        for converted in resample.resample(frame):
            sys.stdout.buffer.write(converted.to_ndarray().tobytes())
    for converted in resample.resample(None):
        sys.stdout.buffer.write(converted.to_ndarray().tobytes())
"""

def decoder(path):
    ffmpeg = shutil.which("ffmpeg")
    if ffmpeg:
        return [ffmpeg, "-v", "error", "-i", str(path), "-vn", "-ac", "1",
                "-ar", str(RATE), "-f", "s16le", "pipe:1"]
    for interpreter in dict.fromkeys([sys.executable, shutil.which("python")]):
        if interpreter and subprocess.run([interpreter, "-c", "import av"], capture_output=True).returncode == 0:
            return [interpreter, "-c", DECODE, str(path)]
    raise RuntimeError("需要本机 ffmpeg 或已安装 PyAV 的 Python")

def recognizer(model):
    if model is None:
        root = Path.home() / "Documents" / "Codex"
        candidates = sorted(root.glob("*/**/models/*sense-voice*/model.int8.onnx"))
        if not candidates:
            raise RuntimeError("未找到本地 SenseVoice 模型，请指定 --model 或使用本机其他转录工具")
        model = candidates[-1].parent
    if not importlib.util.find_spec("sherpa_onnx"):
        deps = model.parent.parent / "asr_deps"
        if deps.is_dir():
            sys.path.insert(0, str(deps))
    import sherpa_onnx
    return sherpa_onnx.OfflineRecognizer.from_sense_voice(
        model=str(model / "model.int8.onnx"), tokens=str(model / "tokens.txt"),
        language="zh", use_itn=True, num_threads=5)

def clock(seconds):
    minutes, sec = divmod(seconds, 60)
    hours, minute = divmod(int(minutes), 60)
    return f"{hours:02d}:{minute:02d}:{sec:05.2f}"

def read_audio(stream, start, end):
    import numpy as np
    remaining = int(start * RATE)
    while remaining:
        block = stream.read(2 * min(remaining, RATE * 20))
        if not block:
            raise ValueError("起始时间超出录音时长")
        remaining -= len(block) // 2
    offset = int(start * RATE)
    tail = b""
    while True:
        count = RATE * 24
        if end is not None:
            count = min(count, int(end * RATE) - offset)
        if count <= 0:
            break
        chunk = tail + stream.read(count * 2 - len(tail))
        if not chunk:
            break
        samples = np.frombuffer(chunk, np.int16)
        length = len(samples)
        if length == RATE * 24:
            # Cut at a quiet point between 16 and 24 seconds, retaining every sample.
            window = RATE // 5
            silence = np.abs(samples[16*RATE:].astype("float32")).reshape(-1,window).mean(axis=1)
            length = 16*RATE + int(silence.argmin())*window + window//2
        tail = chunk[length*2:]
        yield offset/RATE, chunk[:length*2]
        offset += length

def main():
    parser = argparse.ArgumentParser()
    parser.add_argument("audio",type=Path)
    parser.add_argument("output",type=Path,help="新建 .txt 逐字稿，或 .wav 片段")
    parser.add_argument("--model",type=Path)
    parser.add_argument("--start",type=float,default=0)
    parser.add_argument("--end",type=float)
    args = parser.parse_args()
    if args.start < 0 or (args.end is not None and args.end <= args.start):
        parser.error("起止时间以秒计")
    clip = args.output.suffix.lower() == ".wav"
    if not clip and args.output.suffix.lower() != ".txt":
        parser.error("输出文件须为 .wav 或 .txt")
    if args.output.exists():
        parser.error("请用新文件名")
    if not clip:
        recognizer_model = recognizer(args.model)
        import numpy as np
    command = decoder(args.audio)
    args.output.parent.mkdir(parents=True,exist_ok=True)
    with subprocess.Popen(command,stdout=subprocess.PIPE) as proc:
        try:
            with args.output.open("xb") as raw:
                writer = wave.open(raw, "wb") if clip else None
                if clip:
                    writer.setparams((1,2,RATE,0,"NONE","NONE"))
                end = args.start
                for start, data in read_audio(proc.stdout, args.start, args.end):
                    end = start + len(data)/2/RATE
                    if clip:
                        writer.writeframesraw(data)
                    else:
                        stream = recognizer_model.create_stream()
                        samples = np.frombuffer(data,np.int16).astype("float32")/32768
                        stream.accept_waveform(RATE, samples)
                        recognizer_model.decode_stream(stream)
                        raw.write(f"{clock(start)} {stream.result.text}\n".encode("utf8"))
                        raw.flush()
                if clip:
                    writer.close()
            if end == args.start:
                raise ValueError("未读取到音频")
            if args.end is None and proc.wait() != 0:
                raise RuntimeError("解码未完成，请检查录音")
            print(f"已处理 {clock(args.start)}–{clock(end)}，输出 {args.output}")
        finally:
            if proc.poll() is None:
                proc.terminate()

if __name__ == "__main__":
    main()

