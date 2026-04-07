import React, { useState, useRef } from 'react';
import JSZip from 'jszip';
import { Upload, Play, Download, Trash2, Copy, Settings, Camera, ExternalLink } from 'lucide-react';

const optionRegex = /^\s*(#)?\s*([A-Da-d])[\.\)]\s*(.*)$/;

async function parseWordToHtmlString(file: File): Promise<string> {
  const arrayBuffer = await file.arrayBuffer();
  const zip = await JSZip.loadAsync(arrayBuffer);

  const imageRelMap = new Map<string, string>();
  const relsContent = await zip.file('word/_rels/document.xml.rels')?.async('string');
  if (relsContent) {
    const relPattern = /Id="(rId\d+)"[^>]*Target="([^"]+)"/g;
    let match: RegExpExecArray | null;
    while ((match = relPattern.exec(relsContent)) !== null) {
      const rId = match[1];
      const target = match[2];
      if (target.includes('media/')) {
        const filename = target.split('/').pop() || '';
        imageRelMap.set(rId, filename);
      }
    }
  }

  const images = new Map<string, string>();
  for (const [path, zipEntry] of Object.entries(zip.files)) {
    if (path.startsWith('word/media/') && !zipEntry.dir) {
      const filename = path.split('/').pop() || '';
      const data = await zipEntry.async('base64');
      const ext = filename.split('.').pop()?.toLowerCase() || '';
      const contentTypes: { [key: string]: string } = {
        png: 'image/png',
        jpg: 'image/jpeg',
        jpeg: 'image/jpeg',
        gif: 'image/gif',
        webp: 'image/webp',
        bmp: 'image/bmp',
        svg: 'image/svg+xml'
      };
      const contentType = contentTypes[ext] || 'image/png';
      const dataUri = `data:${contentType};base64,${data}`;
      
      let rId = '';
      for (const [rid, fname] of imageRelMap.entries()) {
        if (fname === filename) {
          rId = rid;
          break;
        }
      }
      if (rId) {
        images.set(rId, dataUri);
      }
    }
  }

  const documentXml = await zip.file('word/document.xml')?.async('string');
  if (!documentXml) throw new Error('Không tìm thấy document.xml trong file Word');

  const parser = new DOMParser();
  const xmlDoc = parser.parseFromString(documentXml, 'application/xml');

  const paragraphs: string[] = [];
  const pElements = xmlDoc.getElementsByTagName('w:p');

  for (let i = 0; i < pElements.length; i++) {
    const p = pElements[i];
    let pText = '';
    let hasUnderline = false;
    const runs = p.getElementsByTagName('w:r');

    for (let j = 0; j < runs.length; j++) {
      const run = runs[j];
      
      let runText = '';
      const wTextNodes = run.getElementsByTagName('w:t');
      for (let k = 0; k < wTextNodes.length; k++) runText += wTextNodes[k].textContent || '';

      const mTextNodes = run.getElementsByTagName('m:t');
      for (let k = 0; k < mTextNodes.length; k++) runText += mTextNodes[k].textContent || '';

      const instrNodes = run.getElementsByTagName('w:instrText');
      for (let k = 0; k < instrNodes.length; k++) runText += instrNodes[k].textContent || '';

      const brs = run.getElementsByTagName('w:br');
      if (brs.length > 0) runText += '\n'.repeat(brs.length);

      const rPr = run.getElementsByTagName('w:rPr')[0];
      const isUnderlined = rPr ? rPr.getElementsByTagName('w:u').length > 0 : false;
      if (isUnderlined && runText.trim()) {
        hasUnderline = true;
      }

      pText += runText;

      const imageRIds: string[] = [];
      const blips = run.getElementsByTagName('a:blip');
      for (let k = 0; k < blips.length; k++) {
        const embed = blips[k].getAttribute('r:embed');
        if (embed) imageRIds.push(embed);
      }

      const vImageData = run.getElementsByTagName('v:imagedata');
      for (let k = 0; k < vImageData.length; k++) {
        const rid = vImageData[k].getAttribute('r:id') || vImageData[k].getAttribute('o:relid');
        if (rid) imageRIds.push(rid);
      }

      const drawings = run.getElementsByTagName('w:drawing');
      for (let k = 0; k < drawings.length; k++) {
        const innerBlips = drawings[k].getElementsByTagName('a:blip');
        for (let l = 0; l < innerBlips.length; l++) {
          const embed = innerBlips[l].getAttribute('r:embed');
          if (embed && !imageRIds.includes(embed)) imageRIds.push(embed);
        }
      }

      for (const rId of imageRIds) {
        const dataUri = images.get(rId);
        if (dataUri) {
          pText += `\n<img src="${dataUri}" style="max-width: 100%; max-height: 200px; display: inline-block; margin: 4px 0;" />\n`;
        }
      }
    }

    pText = pText.normalize('NFC');
    pText = pText.replace(/\\\[([\s\S]*?)\\\]/g, '$$$1$$');
    pText = pText.replace(/\\\(([\s\S]*?)\\\)/g, '$$$1$$');
    pText = pText.replace(/\\begin\{align\*?\}/g, '\\begin{aligned}');
    pText = pText.replace(/\\end\{align\*?\}/g, '\\end{aligned}');
    
    // Markdown underline format: [X]{.underline}
    const markdownUnderlinePattern = /\[([A-Da-d])\]\{\.underline\}/g;
    let mdMatch: RegExpExecArray | null;
    while ((mdMatch = markdownUnderlinePattern.exec(pText)) !== null) {
      hasUnderline = true;
    }
    pText = pText.replace(/\[([A-Da-d])\]\{\.underline\}/g, '$1');

    if (pText.trim() || pText.includes('<img')) {
      let finalPara = pText.trim();
      if (hasUnderline && /^[A-Da-d][\.\)]/.test(finalPara)) {
        finalPara = '#' + finalPara;
      }
      paragraphs.push(finalPara);
    }
  }

  return paragraphs.join('\n');
}

function parseQuestionsFromText(text: string) {
  const normalized = text.replace(/\r\n/g, '\n');
  const rawBlocks = normalized
    .split(/\n(?=Câu\s+\d+\s*[\.:])/g)
    .map(b => b.trim())
    .filter(b => b.startsWith("Câu"));

  const parsed: any[] = [];
  const failed: string[] = [];

  rawBlocks.forEach(block => {
    const lines = block
      .split('\n')
      .map(l => l.trim())
      .filter(l => l.length > 0);

    if (!/^Câu\s+\d+/i.test(lines[0])) {
      failed.push(block);
      return;
    }

    const questionLines: string[] = [];
    const optionLines: string[] = [];
    let sawOption = false;
    let currentOptionIdx = -1;

    for (let i = 0; i < lines.length; i++) {
      const line = lines[i];
      if (/^L(?:ời|oi)\s*gi(?:ải|ai)/i.test(line) || /^[*\s]*(?:Đ|D)áp\s*(?:án|an)[:\s]*/i.test(line)) {
        break;
      }
      if (optionRegex.test(line)) {
        sawOption = true;
        optionLines.push(line);
        currentOptionIdx++;
      } else {
        if (!sawOption) {
          questionLines.push(line);
        } else {
          if (currentOptionIdx >= 0) {
            optionLines[currentOptionIdx] += '<br/>' + line;
          }
        }
      }
    }

    if (optionLines.length < 2) {
      failed.push(block);
      return;
    }

    const questionText = questionLines.join('<br/>');
    const tmpOptions: string[] = [];
    const correctRawIndices: number[] = [];

    optionLines.forEach(line => {
      const m = line.match(optionRegex);
      if (!m) return;
      const hasHash = !!m[1];
      const letter = m[2].toUpperCase();
      const content = m[3].trim();
      const idx = letter.charCodeAt(0) - 'A'.charCodeAt(0);
      tmpOptions[idx] = content;
      if (hasHash) correctRawIndices.push(idx);
    });

    const finalOptions: string[] = [];
    let correctIndex: number | null = null;

    for (let rawIdx = 0; rawIdx < tmpOptions.length; rawIdx++) {
      if (typeof tmpOptions[rawIdx] === 'string') {
        const newIndex = finalOptions.length;
        if (correctRawIndices.includes(rawIdx) && correctIndex === null) {
          correctIndex = newIndex;
        }
        finalOptions.push(tmpOptions[rawIdx]);
      }
    }

    if (finalOptions.length < 2 || correctIndex === null) {
      failed.push(block);
      return;
    }

    parsed.push({
      question: questionText,
      options: finalOptions,
      correct: correctIndex
    });
  });

  return { parsed, failed };
}

const generateGameHtml = (questions: any[], config: any) => {
  const { eventName, timeLimit } = config;
  const questionsJson = JSON.stringify(questions).replace(/</g, '\\u003c');

  return `<!DOCTYPE html>
<html lang="vi">
<head>
  <meta charset="UTF-8">
  <title>${eventName}</title>
  <meta name="viewport" content="width=device-width, initial-scale=1.0">
  <script src="https://cdn.tailwindcss.com"></script>
  <script>
    window.MathJax = {
      tex: {inlineMath: [['$','$'], ['\\\\(','\\\\)']], processEscapes: true},
      svg: {fontCache: 'global'}
    };
  </script>
  <script src="https://cdn.jsdelivr.net/npm/mathjax@3/es5/tex-mml-chtml.js" async></script>
  
  <!-- MediaPipe Face Mesh -->
  <script src="https://cdn.jsdelivr.net/npm/@mediapipe/camera_utils/camera_utils.js" crossorigin="anonymous"></script>
  <script src="https://cdn.jsdelivr.net/npm/@mediapipe/control_utils/control_utils.js" crossorigin="anonymous"></script>
  <script src="https://cdn.jsdelivr.net/npm/@mediapipe/drawing_utils/drawing_utils.js" crossorigin="anonymous"></script>
  <script src="https://cdn.jsdelivr.net/npm/@mediapipe/face_mesh/face_mesh.js" crossorigin="anonymous"></script>

  <style>
    @import url('https://fonts.googleapis.com/css2?family=Nunito:wght@400;700;900&display=swap');
    body { font-family: 'Nunito', sans-serif; background-color: #0f172a; color: white; overflow: hidden; user-select: none; margin: 0; padding: 0; }
    
    #video-bg {
      position: absolute;
      top: 0; left: 0; width: 100%; height: 100%;
      object-fit: cover;
      transform: scaleX(-1); /* Mirror */
      opacity: 0.3;
      z-index: -1;
    }

    .option-zone {
      position: absolute;
      background: rgba(30, 41, 59, 0.85);
      border: 4px solid rgba(255, 255, 255, 0.2);
      border-radius: 24px;
      display: flex;
      align-items: center;
      justify-content: center;
      text-align: center;
      font-size: 24px;
      font-weight: bold;
      transition: all 0.2s;
      backdrop-filter: blur(8px);
      padding: 20px;
      box-shadow: 0 10px 25px rgba(0,0,0,0.5);
      overflow: hidden;
    }

    .option-zone .progress {
      position: absolute;
      bottom: 0; left: 0; height: 100%; width: 0%;
      background: rgba(52, 211, 153, 0.4);
      z-index: -1;
      transition: width 0.1s linear;
    }

    .option-zone.active {
      border-color: #34d399;
      transform: scale(1.05);
      box-shadow: 0 0 30px rgba(52, 211, 153, 0.6);
    }

    .option-zone.correct {
      background: rgba(16, 185, 129, 0.95);
      border-color: #10b981;
    }

    .option-zone.wrong {
      background: rgba(239, 68, 68, 0.95);
      border-color: #ef4444;
    }

    /* Layout for options */
    #opt-0 { top: 50%; left: 40px; transform: translateY(-50%); width: 320px; min-height: 160px; }
    #opt-0.active { transform: translateY(-50%) scale(1.05); }
    
    #opt-1 { top: 50%; right: 40px; transform: translateY(-50%); width: 320px; min-height: 160px; }
    #opt-1.active { transform: translateY(-50%) scale(1.05); }
    
    #opt-2 { top: 40px; left: 50%; transform: translateX(-50%); width: 600px; min-height: 120px; }
    #opt-2.active { transform: translateX(-50%) scale(1.05); }
    
    #opt-3 { bottom: 40px; left: 50%; transform: translateX(-50%); width: 600px; min-height: 120px; }
    #opt-3.active { transform: translateX(-50%) scale(1.05); }

    .question-box {
      position: absolute;
      top: 50%; left: 50%;
      transform: translate(-50%, -50%);
      background: rgba(15, 23, 42, 0.9);
      padding: 40px;
      border-radius: 32px;
      border: 2px solid #334155;
      max-width: 800px;
      width: 100%;
      text-align: center;
      font-size: 36px;
      font-weight: 900;
      box-shadow: 0 25px 50px -12px rgba(0, 0, 0, 0.5);
      backdrop-filter: blur(12px);
    }

    .hud {
      position: absolute;
      top: 20px; left: 20px;
      display: flex;
      flex-direction: column;
      gap: 10px;
      z-index: 10;
    }

    .hud-pill {
      background: rgba(0,0,0,0.6);
      padding: 10px 24px;
      border-radius: 999px;
      font-size: 24px;
      font-weight: bold;
      border: 2px solid rgba(255,255,255,0.1);
      backdrop-filter: blur(4px);
    }

    #debug-canvas {
      position: absolute;
      bottom: 20px; right: 20px;
      width: 240px; height: 180px;
      background: rgba(0,0,0,0.5);
      border-radius: 12px;
      border: 2px solid #334155;
      transform: scaleX(-1);
      z-index: 10;
    }

    .direction-hint {
      position: absolute;
      font-size: 16px;
      color: #94a3b8;
      text-transform: uppercase;
      letter-spacing: 2px;
      background: rgba(0,0,0,0.5);
      padding: 4px 12px;
      border-radius: 999px;
    }
    #opt-0 .direction-hint { top: -35px; left: 50%; transform: translateX(-50%); }
    #opt-1 .direction-hint { top: -35px; left: 50%; transform: translateX(-50%); }
    #opt-2 .direction-hint { bottom: -35px; left: 50%; transform: translateX(-50%); }
    #opt-3 .direction-hint { top: -35px; left: 50%; transform: translateX(-50%); }

    mjx-container { max-width: 100%; overflow: hidden; vertical-align: middle; display: inline-block !important; }
    mjx-container > svg { display: inline !important; max-width: 100%; height: auto; }
    
    /* Loading screen */
    #loading {
      position: fixed; inset: 0; background: #0f172a; z-index: 100;
      display: flex; flex-direction: column; align-items: center; justify-content: center;
    }
    .spinner {
      width: 60px; height: 60px; border: 6px solid #334155; border-top-color: #3b82f6;
      border-radius: 50%; animation: spin 1s linear infinite;
    }
    @keyframes spin { to { transform: rotate(360deg); } }
    
    .content { width: 100%; word-break: break-word; }
  </style>
</head>
<body>

  <div id="loading">
    <div class="spinner mb-6"></div>
    <h2 class="text-3xl font-bold text-blue-400">Đang khởi tạo Camera & AI...</h2>
    <p class="text-gray-400 mt-2">Vui lòng cho phép truy cập Camera</p>
  </div>

  <video id="video-bg" autoplay playsinline></video>
  <canvas id="debug-canvas"></canvas>

  <div class="hud">
    <div class="hud-pill text-yellow-400">Câu: <span id="q-counter">1/10</span></div>
    <div class="hud-pill text-green-400">Điểm: <span id="score">0</span></div>
    <div class="hud-pill text-blue-400">Thời gian: <span id="timer">00:00</span></div>
  </div>

  <div class="question-box" id="question-text">
    Đang tải câu hỏi...
  </div>

  <div class="option-zone" id="opt-0">
    <div class="direction-hint">◀ Nghiêng Trái</div>
    <div class="progress"></div>
    <div class="content">A</div>
  </div>
  
  <div class="option-zone" id="opt-1">
    <div class="direction-hint">Nghiêng Phải ▶</div>
    <div class="progress"></div>
    <div class="content">B</div>
  </div>
  
  <div class="option-zone" id="opt-2">
    <div class="direction-hint">▲ Ngửa Lên</div>
    <div class="progress"></div>
    <div class="content">C</div>
  </div>
  
  <div class="option-zone" id="opt-3">
    <div class="direction-hint">▼ Cúi Xuống</div>
    <div class="progress"></div>
    <div class="content">D</div>
  </div>

  <!-- Overlay -->
  <div id="overlay" class="fixed inset-0 bg-black/95 z-50 flex flex-col items-center justify-center hidden backdrop-blur-sm">
    <h1 class="text-7xl font-black mb-4 text-center text-blue-400 drop-shadow-2xl">HOÀN THÀNH!</h1>
    <div class="text-5xl mb-12 text-yellow-400 font-bold">Tổng điểm: <span id="final-score">0</span></div>
    <button onclick="startGame()" class="px-10 py-5 bg-gradient-to-r from-blue-500 to-blue-700 hover:from-blue-600 hover:to-blue-800 text-white rounded-2xl text-3xl font-black transition-transform active:scale-95 shadow-xl border-4 border-blue-400">
      CHƠI LẠI
    </button>
  </div>

  <script>
    const QUESTIONS = ${questionsJson};
    const TIME_LIMIT = ${timeLimit};
    
    let currentQIndex = 0;
    let score = 0;
    let isAnswering = false;
    let timeLeft = TIME_LIMIT;
    let timerInterval;
    
    // Head pose state
    let activeDirection = null; // 0, 1, 2, 3
    let directionProgress = 0; // 0 to 100
    const PROGRESS_SPEED = 100; // Instant selection (1 frame)
    
    const videoElement = document.getElementById('video-bg');
    const canvasElement = document.getElementById('debug-canvas');
    const canvasCtx = canvasElement.getContext('2d');
    
    const qText = document.getElementById('question-text');
    const qCounter = document.getElementById('q-counter');
    const scoreEl = document.getElementById('score');
    const timerEl = document.getElementById('timer');
    const overlay = document.getElementById('overlay');
    
    const options = {
      0: document.getElementById('opt-0'),
      1: document.getElementById('opt-1'),
      2: document.getElementById('opt-2'),
      3: document.getElementById('opt-3')
    };

    function formatTime(sec) {
      const m = Math.floor(sec / 60).toString().padStart(2, '0');
      const s = (sec % 60).toString().padStart(2, '0');
      return \`\${m}:\${s}\`;
    }

    function renderQuestion() {
      if (currentQIndex >= QUESTIONS.length) {
        endGame();
        return;
      }
      
      isAnswering = false;
      activeDirection = null;
      directionProgress = 0;
      
      const q = QUESTIONS[currentQIndex];
      qCounter.innerText = \`\${currentQIndex + 1}/\${QUESTIONS.length}\`;
      qText.innerHTML = q.question;
      
      // Reset options
      [0, 1, 2, 3].forEach(idx => {
        options[idx].className = 'option-zone';
        options[idx].querySelector('.progress').style.width = '0%';
        options[idx].querySelector('.content').innerHTML = q.options[idx] || '';
        options[idx].style.display = q.options[idx] ? 'flex' : 'none';
      });
      
      if (window.MathJax) {
        MathJax.typesetPromise([qText, ...Object.values(options).map(o => o.querySelector('.content'))]).catch(err => console.log(err));
      }
    }

    function endGame() {
      clearInterval(timerInterval);
      overlay.classList.remove('hidden');
      document.getElementById('final-score').innerText = score;
    }

    function startGame() {
      currentQIndex = 0;
      score = 0;
      scoreEl.innerText = score;
      timeLeft = TIME_LIMIT;
      overlay.classList.add('hidden');
      
      clearInterval(timerInterval);
      timerEl.innerText = formatTime(timeLeft);
      timerInterval = setInterval(() => {
        timeLeft--;
        timerEl.innerText = formatTime(timeLeft);
        if (timeLeft <= 0) {
          clearInterval(timerInterval);
          endGame();
        }
      }, 1000);
      
      renderQuestion();
    }

    function handleAnswer(selectedIdx) {
      if (isAnswering) return;
      isAnswering = true;
      
      const q = QUESTIONS[currentQIndex];
      const isCorrect = selectedIdx === q.correct;
      
      options[selectedIdx].classList.add(isCorrect ? 'correct' : 'wrong');
      
      if (isCorrect) {
        score += 10;
        scoreEl.innerText = score;
        const audio = new Audio('https://assets.mixkit.co/active_storage/sfx/2013/2013-preview.mp3');
        audio.play().catch(e=>console.log(e));
      } else {
        if (q.correct !== undefined && options[q.correct]) {
          options[q.correct].classList.add('correct');
        }
        const audio = new Audio('https://assets.mixkit.co/active_storage/sfx/2003/2003-preview.mp3');
        audio.play().catch(e=>console.log(e));
      }
      
      setTimeout(() => {
        currentQIndex++;
        renderQuestion();
      }, 2000);
    }

    function onResults(results) {
      canvasCtx.save();
      canvasCtx.clearRect(0, 0, canvasElement.width, canvasElement.height);
      if (results.image) {
        canvasCtx.drawImage(results.image, 0, 0, canvasElement.width, canvasElement.height);
      }
      
      if (results.multiFaceLandmarks && results.multiFaceLandmarks.length > 0) {
        const landmarks = results.multiFaceLandmarks[0];
        drawConnectors(canvasCtx, landmarks, FACEMESH_TESSELATION, {color: '#C0C0C070', lineWidth: 1});
        
        const leftEye = landmarks[33];
        const rightEye = landmarks[263];
        const nose = landmarks[1];
        
        const eyeCenterX = (leftEye.x + rightEye.x) / 2;
        const eyeCenterY = (leftEye.y + rightEye.y) / 2;
        
        const dx = nose.x - eyeCenterX;
        const dy = nose.y - eyeCenterY;
        const eyeDist = Math.hypot(rightEye.x - leftEye.x, rightEye.y - leftEye.y);
        
        const yaw = dx / eyeDist; 
        const pitch = dy / eyeDist;
        
        let newDir = null;
        
        if (yaw < -0.16) newDir = 0; // Left
        else if (yaw > 0.16) newDir = 1; // Right
        else if (pitch < 0.40) newDir = 2; // Up
        else if (pitch > 0.75) newDir = 3; // Down
        
        if (!isAnswering) {
          if (newDir !== null && QUESTIONS[currentQIndex].options[newDir]) {
            if (activeDirection === newDir) {
              directionProgress += PROGRESS_SPEED;
              if (directionProgress >= 100) {
                directionProgress = 100;
                handleAnswer(newDir);
              }
            } else {
              activeDirection = newDir;
              directionProgress = 0;
            }
          } else {
            activeDirection = null;
            directionProgress = Math.max(0, directionProgress - PROGRESS_SPEED * 2);
          }
          
          [0, 1, 2, 3].forEach(idx => {
            const opt = options[idx];
            const prog = opt.querySelector('.progress');
            if (idx === activeDirection) {
              opt.classList.add('active');
              prog.style.width = directionProgress + '%';
            } else {
              opt.classList.remove('active');
              prog.style.width = '0%';
            }
          });
        }
      }
      canvasCtx.restore();
    }

    const faceMesh = new FaceMesh({locateFile: (file) => {
      return \`https://cdn.jsdelivr.net/npm/@mediapipe/face_mesh/\${file}\`;
    }});
    faceMesh.setOptions({
      maxNumFaces: 1,
      refineLandmarks: true,
      minDetectionConfidence: 0.5,
      minTrackingConfidence: 0.5
    });
    faceMesh.onResults(onResults);

    const camera = new Camera(videoElement, {
      onFrame: async () => {
        await faceMesh.send({image: videoElement});
      },
      width: 640,
      height: 480
    });
    
    camera.start().then(() => {
      document.getElementById('loading').style.display = 'none';
      canvasElement.width = 640;
      canvasElement.height = 480;
      startGame();
    }).catch(err => {
      document.getElementById('loading').innerHTML = '<h2 class="text-red-500 text-2xl">Lỗi Camera: ' + err.message + '</h2>';
    });

    // Keyboard fallback for testing
    window.addEventListener('keydown', (e) => {
      if (isAnswering || overlay.classList.contains('hidden') === false) return;
      const keyMap = { 'ArrowLeft': 0, 'ArrowRight': 1, 'ArrowUp': 2, 'ArrowDown': 3 };
      if (keyMap[e.key] !== undefined) {
        handleAnswer(keyMap[e.key]);
      }
    });
  </script>
</body>
</html>`;
};

export default function App() {
  const [inputText, setInputText] = useState('');
  const [generatedHtml, setGeneratedHtml] = useState('');
  const [status, setStatus] = useState('Chưa tạo game');
  const [questionCount, setQuestionCount] = useState(0);
  const [failedQuestions, setFailedQuestions] = useState<string[]>([]);
  
  const [config, setConfig] = useState({
    eventName: 'HỘI KHỎE PHÙ ĐỔNG BẢO QUANG',
    timeLimit: 180,
    fileName: 'nghieng_dau_tri_thuc.html'
  });

  const iframeRef = useRef<HTMLIFrameElement>(null);

  const handleFileUpload = async (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    if (!file) return;

    setStatus("Đang đọc file Word...");
    try {
      const text = await parseWordToHtmlString(file);
      setInputText(text);
      setStatus("Đã nạp văn bản từ Word, hãy bấm 'Tạo Game'.");
    } catch (err: any) {
      console.error(err);
      alert("Lỗi khi đọc file Word: " + err.message);
      setStatus("Lỗi khi đọc file Word.");
    }
  };

  const handleGenerate = () => {
    if (!inputText.trim()) {
      alert("Vui lòng dán nội dung hoặc tải file Word trước.");
      return;
    }

    const { parsed: questions, failed } = parseQuestionsFromText(inputText);
    setFailedQuestions(failed);

    if (!questions.length) {
      alert("Không tìm được câu hỏi hợp lệ. Kiểm tra lại format Câu 1., A./B./C./D. và dấu # cho đáp án đúng.");
      return;
    }

    const html = generateGameHtml(questions, config);
    setGeneratedHtml(html);
    setStatus("Đã tạo HTML game thành công.");
    setQuestionCount(questions.length);

    if (iframeRef.current) {
      iframeRef.current.srcdoc = html;
    }
  };

  const clearInput = () => {
    setInputText('');
    setGeneratedHtml('');
    setStatus('Chưa tạo game');
    setQuestionCount(0);
    setFailedQuestions([]);
    if (iframeRef.current) iframeRef.current.srcdoc = '';
  };

  const copyHtml = () => {
    if (!generatedHtml) {
      alert("Chưa có HTML để copy.");
      return;
    }
    navigator.clipboard.writeText(generatedHtml);
    alert("Đã copy HTML vào clipboard.");
  };

  const downloadHtml = () => {
    if (!generatedHtml) {
      alert("Chưa có HTML để tải.");
      return;
    }

    let fileName = config.fileName.trim() || "nghieng_dau_tri_thuc.html";
    if (!fileName.toLowerCase().endsWith(".html")) fileName += ".html";

    const blob = new Blob([generatedHtml], { type: "text/html;charset=utf-8" });
    const url = URL.createObjectURL(blob);
    const a = document.createElement("a");
    a.href = url;
    a.download = fileName;
    document.body.appendChild(a);
    a.click();
    a.remove();
    URL.revokeObjectURL(url);
  };

  const openInNewTab = () => {
    if (!generatedHtml) {
      alert("Chưa có HTML để mở.");
      return;
    }
    const blob = new Blob([generatedHtml], { type: "text/html;charset=utf-8" });
    const url = URL.createObjectURL(blob);
    window.open(url, '_blank');
  };

  return (
    <div className="min-h-screen bg-gray-50 text-gray-800 font-sans p-6">
      <div className="max-w-7xl mx-auto">
        
        <div className="text-center mb-10">
          <h1 className="text-4xl font-black text-teal-900 mb-3 flex items-center justify-center gap-3">
            <Camera size={40} className="text-teal-600" />
            Nghiêng Đầu Tri Thức Builder
          </h1>
          <p className="text-gray-600 text-lg">Dán nội dung hoặc tải Word → Tạo file HTML game Nghiêng Đầu Trả Lời (dùng Camera) để tải về và dùng offline.</p>
        </div>

        <div className="grid grid-cols-1 lg:grid-cols-12 gap-8">
          
          {/* LEFT: INPUT */}
          <div className="lg:col-span-5 space-y-6">
            <div className="bg-white rounded-2xl p-6 shadow-sm border border-gray-200">
              <h2 className="text-xl font-bold text-gray-800 mb-4 flex items-center gap-2">
                <Settings size={20} className="text-teal-500" />
                Cài đặt Game
              </h2>
              
              <div className="space-y-4">
                <div>
                  <label className="block text-sm font-medium text-gray-700 mb-1">Tên Sự Kiện</label>
                  <input 
                    type="text" 
                    value={config.eventName}
                    onChange={e => setConfig({...config, eventName: e.target.value})}
                    className="w-full px-4 py-2 rounded-xl border border-gray-300 focus:ring-2 focus:ring-teal-500 focus:border-teal-500 outline-none transition-all"
                  />
                </div>
                
                <div className="grid grid-cols-2 gap-4">
                  <div>
                    <label className="block text-sm font-medium text-gray-700 mb-1">Thời gian (giây)</label>
                    <input 
                      type="number" 
                      value={config.timeLimit}
                      onChange={e => setConfig({...config, timeLimit: parseInt(e.target.value) || 60})}
                      className="w-full px-4 py-2 rounded-xl border border-gray-300 focus:ring-2 focus:ring-teal-500 focus:border-teal-500 outline-none transition-all"
                    />
                  </div>
                  <div>
                    <label className="block text-sm font-medium text-gray-700 mb-1">Tên file tải về</label>
                    <input 
                      type="text" 
                      value={config.fileName}
                      onChange={e => setConfig({...config, fileName: e.target.value})}
                      className="w-full px-4 py-2 rounded-xl border border-gray-300 focus:ring-2 focus:ring-teal-500 focus:border-teal-500 outline-none transition-all"
                    />
                  </div>
                </div>
              </div>
            </div>

            <div className="bg-white rounded-2xl p-6 shadow-sm border border-gray-200">
              <h2 className="text-xl font-bold text-gray-800 mb-4 flex items-center gap-2">
                <Upload size={20} className="text-teal-500" />
                Nhập Câu Hỏi
              </h2>
              
              <textarea 
                value={inputText}
                onChange={e => setInputText(e.target.value)}
                className="w-full h-64 p-4 rounded-xl border border-gray-300 focus:ring-2 focus:ring-teal-500 focus:border-teal-500 outline-none transition-all font-mono text-sm resize-y"
                placeholder="Câu 1. Số đối của 9,32 là:
A. 9,32
#B. -9,32

Câu 2. ...
#A. ...
B. ..."
              ></textarea>

              <div className="mt-4 p-4 bg-teal-50 rounded-xl text-sm text-teal-800">
                <strong>Quy ước format:</strong><br/>
                - Câu hỏi bắt đầu bằng: <code>Câu 1.</code>, <code>Câu 2.</code><br/>
                - Phương án: <code>A.</code>, <code>B.</code>, <code>C.</code>, <code>D.</code><br/>
                - Đáp án đúng có dấu <code>#</code> ở trước (VD: <code>#B. -9,32</code>)
              </div>

              <div className="mt-6">
                <label className="block text-sm font-medium text-gray-700 mb-2">Hoặc tải file Word (.docx)</label>
                <input 
                  type="file" 
                  accept=".docx" 
                  onChange={handleFileUpload}
                  className="block w-full text-sm text-gray-500 file:mr-4 file:py-2 file:px-4 file:rounded-full file:border-0 file:text-sm file:font-semibold file:bg-teal-50 file:text-teal-700 hover:file:bg-teal-100 transition-all cursor-pointer"
                />
              </div>

              <div className="mt-6 flex flex-wrap gap-3">
                <button 
                  onClick={handleGenerate}
                  className="flex-1 bg-teal-600 hover:bg-teal-700 text-white px-6 py-3 rounded-xl font-bold flex items-center justify-center gap-2 transition-all active:scale-95"
                >
                  <Play size={20} /> Tạo Game
                </button>
                <button 
                  onClick={clearInput}
                  className="bg-gray-200 hover:bg-gray-300 text-gray-700 px-6 py-3 rounded-xl font-bold flex items-center justify-center gap-2 transition-all active:scale-95"
                >
                  <Trash2 size={20} /> Xóa
                </button>
              </div>

              <div className="mt-4 flex items-center justify-between text-sm">
                <span className="bg-gray-100 px-3 py-1 rounded-full text-gray-600 font-medium">{status}</span>
                {questionCount > 0 && <span className="font-bold text-green-600">{questionCount} câu hỏi hợp lệ</span>}
              </div>

              {failedQuestions.length > 0 && (
                <div className="mt-4 p-4 bg-red-50 border border-red-200 rounded-xl text-sm text-red-800 max-h-64 overflow-y-auto">
                  <strong className="block mb-2 text-red-900">⚠️ Có {failedQuestions.length} câu hỏi cần xem lại (thiếu đáp án đúng hoặc sai format):</strong>
                  <ul className="space-y-2">
                    {failedQuestions.map((q, idx) => {
                      const firstLine = q.split('\n')[0].replace(/<br\/>/g, ' ').replace(/<img[^>]*>/g, '[Hình ảnh]');
                      return (
                        <li key={idx} className="bg-white p-2 rounded border border-red-100">
                          <strong>{firstLine}</strong>
                          <details className="mt-1 cursor-pointer">
                            <summary className="text-xs text-red-600 hover:text-red-800">Xem chi tiết</summary>
                            <pre className="mt-2 text-xs whitespace-pre-wrap text-gray-700 bg-gray-50 p-2 rounded font-mono break-words" dangerouslySetInnerHTML={{ __html: q }}></pre>
                          </details>
                        </li>
                      );
                    })}
                  </ul>
                </div>
              )}
            </div>
          </div>

          {/* RIGHT: PREVIEW */}
          <div className="lg:col-span-7 space-y-6">
            <div className="bg-white rounded-2xl p-6 shadow-sm border border-gray-200 h-full flex flex-col">
              <div className="flex items-center justify-between mb-4">
                <h2 className="text-xl font-bold text-gray-800 flex items-center gap-2">
                  <Play size={20} className="text-teal-500" />
                  Xem Trước Game
                </h2>
                <div className="flex gap-2">
                  <button 
                    onClick={copyHtml}
                    className="bg-gray-100 hover:bg-gray-200 text-gray-700 px-4 py-2 rounded-lg font-semibold flex items-center gap-2 transition-all text-sm"
                  >
                    <Copy size={16} /> Copy HTML
                  </button>
                  <button 
                    onClick={openInNewTab}
                    className="bg-blue-500 hover:bg-blue-600 text-white px-4 py-2 rounded-lg font-semibold flex items-center gap-2 transition-all text-sm"
                  >
                    <ExternalLink size={16} /> Mở Tab Mới
                  </button>
                  <button 
                    onClick={downloadHtml}
                    className="bg-green-500 hover:bg-green-600 text-white px-4 py-2 rounded-lg font-semibold flex items-center gap-2 transition-all text-sm"
                  >
                    <Download size={16} /> Tải HTML
                  </button>
                </div>
              </div>

              <div className="flex-1 bg-gray-900 rounded-xl overflow-hidden border-4 border-gray-800 relative min-h-[500px]">
                {!generatedHtml && (
                  <div className="absolute inset-0 flex items-center justify-center text-gray-500">
                    Bấm "Tạo Game" để xem trước
                  </div>
                )}
                <iframe 
                  ref={iframeRef}
                  className="w-full h-full bg-white"
                  title="Game Preview"
                ></iframe>
              </div>
            </div>
          </div>

        </div>
      </div>
    </div>
  );
}
