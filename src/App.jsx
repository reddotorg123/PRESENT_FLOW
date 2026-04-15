import React, { useState, useEffect, useLayoutEffect, useRef, useCallback } from 'react';
import { 
  Plus, 
  FileText, 
  Video, 
  Database, 
  Mic, 
  MicOff, 
  ChevronLeft, 
  ChevronRight, 
  Upload, 
  BarChart3, 
  Layout, 
  History,
  Play,
  Maximize,
  Settings
} from 'lucide-react';
import { Chart as ChartJS, registerables } from 'chart.js';
import { Bar, Pie, Line } from 'react-chartjs-2';
import { motion, AnimatePresence } from 'framer-motion';
import Papa from 'papaparse';
import * as XLSX from 'xlsx';
import { parsePPTX, SlideRenderer } from '@kandiforge/pptx-renderer';
import * as pdfjsLib from 'pdfjs-dist';
import pdfWorker from 'pdfjs-dist/build/pdf.worker.mjs?url';
import mammoth from 'mammoth';

// Configure PDF.js worker
pdfjsLib.GlobalWorkerOptions.workerSrc = pdfWorker;

ChartJS.register(...registerables);

const App = () => {
  const [files, setFiles] = useState([]);
  const [activeFile, setActiveFile] = useState(null);
  const [currentSlide, setCurrentSlide] = useState(0);
  const [isListening, setIsListening] = useState(false);
  const [transcript, setTranscript] = useState('');
  const [commandLog, setCommandLog] = useState([]);
  const [activeTab, setActiveTab] = useState('Files');
  const [currentView, setCurrentView] = useState('ppt'); // 'ppt', 'video', 'dataset', 'pdf'
  const [isFullscreen, setIsFullscreen] = useState(false);
  const [datasetData, setDatasetData] = useState(null);
  const [pptxSlides, setPptxSlides] = useState([]);
  const [slideTitles, setSlideTitles] = useState([]); // Dynamic navigation titles
  const [slideImages, setSlideImages] = useState({}); // Pre-rendered PNG snapshots
  const [manualInput, setManualInput] = useState('');
  const [aiOutput, setAiOutput] = useState('');
  const [pptxDeckSize, setPptxDeckSize] = useState({ width: 960, height: 540 });
  const [isDragging, setIsDragging] = useState(false);
  const [isSlideLoading, setIsSlideLoading] = useState(false);
  const [scale, setScale] = useState(0); // 0 = not yet computed — slide is hidden until this resolves
  const [pdfDoc, setPdfDoc] = useState(null);
  const [pdfPage, setPdfPage] = useState(1);
  const [pdfNumPages, setPdfNumPages] = useState(0);
  const [hasGesture, setHasGesture] = useState(false);
  const [docxContent, setDocxContent] = useState('');

  const recognitionRef = useRef(null);
  const videoRef = useRef(null);
  const filesRef = useRef(files);
  const pptxSlidesRef = useRef(pptxSlides);
  const slideTitlesRef = useRef([]);
  // Internal mutable ref so ResizeObserver / layout effect can always read latest deck size
  const deckSizeRef = useRef(pptxDeckSize);
  useEffect(() => { deckSizeRef.current = pptxDeckSize; }, [pptxDeckSize]);

  // ─── Scaling Engine ────────────────────────────────────────────────────────
  // Uses a callback ref so measurement fires the INSTANT the container mounts,
  // avoiding the race condition where useEffect runs before the element exists.
  const roRef = useRef(null);
  const containerRef = useRef(null);

  const measureContainer = useCallback((el) => {
    containerRef.current = el;
    if (!el) {
      // container unmounted – clean up observer
      if (roRef.current) { roRef.current.disconnect(); roRef.current = null; }
      return;
    }
    const compute = () => {
      const { clientWidth: w, clientHeight: h } = el;
      if (w === 0 || h === 0) return;
      const deck = deckSizeRef.current;
      setScale(Math.min(w / deck.width, h / deck.height));
    };
    // Measure now (synchronous layout read via useLayoutEffect context)
    compute();
    // Keep measuring on every resize / container size change
    if (roRef.current) roRef.current.disconnect();
    const ro = new ResizeObserver(compute);
    ro.observe(el);
    roRef.current = ro;
  }, []); // stable – no deps needed because deckSizeRef is a mutable ref

  // Re-trigger measurement when deck size or fullscreen changes
  useLayoutEffect(() => {
    setScale(0); // hide while re-measuring
    // If the container is already mounted, re-measure now
    if (containerRef.current) {
      measureContainer(containerRef.current);
    }
  }, [pptxDeckSize, isFullscreen, measureContainer]);
  // ──────────────────────────────────────────────────────────────────────────

  // Sync references for handleVoiceCommand closure
  useEffect(() => { filesRef.current = files; }, [files]);
  useEffect(() => { pptxSlidesRef.current = pptxSlides; }, [pptxSlides]);
  useEffect(() => { slideTitlesRef.current = slideTitles; }, [slideTitles]);

  // Handle media reset when switching views
  useEffect(() => {
    if (currentView !== 'video' && videoRef.current) {
      videoRef.current.pause();
    }
  }, [currentView]);

  // Handle automatic view switching based on active file type
  useEffect(() => {
    if (activeFile) {
      if (activeFile.type.includes('pdf')) {
        setCurrentView('pdf');
      } else if (activeFile.type.includes('presentation') || activeFile.name?.toLowerCase().endsWith('.pptx')) {
        setCurrentView('ppt');
      } else if (activeFile.type.startsWith('video/')) {
        setCurrentView('video');
      } else if (activeFile.type.includes('csv') || activeFile.type.includes('spreadsheet')) {
        setCurrentView('dataset');
      }
    }
  }, [activeFile]);

  const slideRef = useRef(null);
  // Auto-focus slide for keyboard navigation in fullscreen
  useEffect(() => {
    if (isFullscreen && slideRef.current) {
      slideRef.current.focus();
    }
  }, [isFullscreen]);

  // Synchronize state with Native Fullscreen Events
  useEffect(() => {
    const handleFsChange = () => {
      setIsFullscreen(!!document.fullscreenElement);
    };
    document.addEventListener('fullscreenchange', handleFsChange);
    return () => document.removeEventListener('fullscreenchange', handleFsChange);
  }, []);

  const enableMasterSync = () => {
    setHasGesture(true);
    // Dummy speech recognition trigger to ensure permission
    if (recognitionRef.current) {
      try {
        recognitionRef.current.start();
        setTimeout(() => recognitionRef.current.stop(), 100);
      } catch (e) {}
    }
    setAiOutput("SYSTEM: Immersive Flow Synced. Voice & Presentation commands enabled.");
  };

  // (Scaling engine is now above, using measureContainer callback ref)

  useEffect(() => {
    if (pptxSlides.length > 0 && pptxSlides[currentSlide]) {
       // Logic-only pre-processing, no canvas needed for HTML-first rendering
       console.log(`SYSTEM: Transitioning to HTML-Stage for slide ${currentSlide + 1}`);
    }
    return () => {};
  }, [currentSlide, pptxSlides, pptxDeckSize]);

  // Initialize Speech Recognition once
  useEffect(() => {
    const SpeechRecognition = window.SpeechRecognition || window.webkitSpeechRecognition;
    if (SpeechRecognition && !recognitionRef.current) {
      const recognition = new SpeechRecognition();
      recognition.continuous = true;
      recognition.interimResults = true;

      recognition.onresult = (event) => {
        const current = event.resultIndex;
        const resultTranscript = event.results[current][0].transcript.toLowerCase();
        setTranscript(resultTranscript);

        if (event.results[current].isFinal) {
          handleVoiceCommand(resultTranscript);
        }
      };

      recognition.onend = () => {
        // Only restart if isListening is still true (accessed via ref to avoid stale closure)
        if (isListeningRef.current) {
          try {
            recognition.start();
          } catch (e) {
            console.error("Speech Recognition restart failed:", e);
          }
        }
      };
      
      recognitionRef.current = recognition;
    }
  }, []);

  // Track isListening in a ref to avoid stale closures in recognition.onend
  const isListeningRef = useRef(isListening);
  useEffect(() => {
    isListeningRef.current = isListening;
  }, [isListening]);

  const toggleListening = () => {
    if (isListening) {
      recognitionRef.current?.stop();
      setIsListening(false);
    } else {
      if (recognitionRef.current) {
        try {
          recognitionRef.current.start();
          setIsListening(true);
        } catch (e) {
          console.error("Speech Recognition Restart Error:", e);
        }
      }
    }
  };

  // Supported Applications for System Control (Core Launcher Logic)
  const SUPPORTED_APPS = {
    'chrome': 'chrome',
    'google chrome': 'chrome',
    'vs code': 'vs code',
    'visual studio code': 'vs code',
    'vscode': 'vs code',
    'notepad': 'notepad',
    'text editor': 'notepad',
    'calculator': 'calculator',
    'maths': 'calculator',
    'file explorer': 'file explorer',
    'explorer': 'file explorer',
    'documents': 'file explorer',
    'my pc': 'file explorer',
    'edge': 'edge',
    'microsoft edge': 'edge',
    'cmd': 'cmd',
    'terminal': 'cmd',
    'powershell': 'powershell',
    'paint': 'paint',
    'control panel': 'control panel'
  };

  const handleVoiceCommand = (cmd) => {
    const text = cmd.toLowerCase().trim();
    const logEntry = { id: Date.now(), text: cmd, timestamp: new Date().toLocaleTimeString() };
    setCommandLog(prev => [logEntry, ...prev].slice(0, 10));

    // 1. PRESENTATION MODE DETECTION (Rule: High Priority Intent)
    const currentFiles = filesRef.current;
    if (text.includes('start presentation') || text.includes('full screen')) {
       document.documentElement.requestFullscreen().catch(() => {});
       setIsFullscreen(true);
       setCurrentView('ppt');
       setAiOutput(`COMMAND: Entering IMMERSIVE full screen presentation mode. (Tip: Press F11 if browser UI is still visible)`);
       return;
    } else if (text.includes('exit presentation') || text.includes('back to normal')) {
       if (document.fullscreenElement) {
           document.exitFullscreen().catch(() => {});
       }
       setIsFullscreen(false);
       setAiOutput(`COMMAND: Exiting IMMERSIVE full screen presentation mode.`);
       return;
    } else if (text.includes('dataset') || text.includes('analysis') || text.includes('data')) {
       setCurrentView('dataset');
       const dataFile = currentFiles.find(f => f.type.includes('csv') || f.type.includes('spreadsheet'));
       if (dataFile) setActiveFile(dataFile);
       setAiOutput(`COMMAND: Switching to DATASET VISUALIZATION stage.`);
       return;
    } else if (text.includes('video') || text.includes('demo') || text.includes('play')) {
       setCurrentView('video');
       const videoFile = currentFiles.find(f => f.type.startsWith('video/'));
       if (videoFile) setActiveFile(videoFile);
       setAiOutput(`COMMAND: Switching to DEMO VIDEO stage.`);
       return;
    } else if (text.includes('slide') || text.includes('show slides') || text.includes('ppt')) {
       setCurrentView('ppt');
       setAiOutput(`COMMAND: Returning to PRESENTATION stage.`);
       return;
    } else if (text.includes('next slide') || text.includes('go forward')) {
       nextSlide();
       setAiOutput(`COMMAND: Moving to next slide.`);
       return;
    } else if (text.includes('previous slide') || text.includes('go back')) {
       prevSlide();
       setAiOutput(`COMMAND: Returning to previous slide.`);
       return;
    } else if (text.includes('next page') || text.includes('page down')) {
       if (currentView === 'pdf') {
         setPdfPage(prev => Math.min(pdfNumPages, prev + 1));
         setAiOutput(`COMMAND: Moving to next PDF page.`);
         return;
       }
    } else if (text.includes('previous page') || text.includes('page up')) {
       if (currentView === 'pdf') {
         setPdfPage(prev => Math.max(1, prev - 1));
         setAiOutput(`COMMAND: Returning to previous PDF page.`);
         return;
       }
    }

    // 2. APPLICATION LAUNCHER & PORT INTENT (Rule: If speech starts with noise/action words or localhost)
    const noiseWords = ['open', 'launch', 'start', 'please', 'can you', 'show me', 'go to', 'visit'];
    let launcherIntent = false;
    let strippedText = text;
    
    noiseWords.forEach(word => {
        if (text.startsWith(word + ' ')) {
            launcherIntent = true;
            strippedText = text.replace(word, '').trim();
        }
    });

    // Check for Localhost/Port Intent
    const portMatch = text.match(/\b(?:localhost|port|at|on)\s*(\d{4,5})\b/i);
    if (portMatch) {
        const port = portMatch[1];
        setAiOutput(`COMMAND: Attempting to open localhost:${port}...`);
        fetch('/api/launch', {
            method: 'POST',
            headers: { 'Content-Type': 'application/json' },
            body: JSON.stringify({ port })
        }).catch(err => console.error("Port Launcher Error:", err));
        return;
    }

    // Check for direct app name detection even without intent words
    let detectedApp = null;
    Object.entries(SUPPORTED_APPS).forEach(([keyword, appName]) => {
      // Direct match or partial match on stripped text
      if (strippedText === keyword || strippedText.includes(keyword)) {
        detectedApp = appName;
      }
    });

    if (detectedApp || launcherIntent) {
      const targetApp = detectedApp || strippedText;
      if (!targetApp) return;

      setAiOutput(`COMMAND: Launching ${targetApp.toUpperCase()} via system shell...`);
      
      // Execute System Command (Launcher Objective)
      fetch('/api/launch', {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({ app: targetApp })
      }).then(res => res.json())
        .then(data => {
          if (!data.success) setAiOutput(`SYSTEM: App "${targetApp}" not found or launch failed.`);
        })
        .catch(err => console.error("System Launcher Error:", err));
      
      // Visual feedback via Mock Switches
      if (targetApp.includes('video') || targetApp.includes('youtube')) setActiveTab('Videos');
      if (targetApp.includes('presentation') || targetApp.includes('slides')) setActiveTab('Slides');
      
      return;
    }

    // 3. TARGETED SLIDE NAVIGATION (Rule: NLP Match)
    // Remove complex filler words/prefixes for intent accuracy
    const fillers = /\b(now|let's|so|ok|please|slide|section|go to|open|show|explain|move to|start with|why|are|part|want|can|you|display|visit|view|launch|switch|bring up|tell me about|could you|would you)\b/gi;
    const cleanCmd = text.replace(fillers, '').trim();

    // Determine target slide
    const navResult = navigateByTitle(cleanCmd);
    
    if (navResult.action === 'navigate') {
      setAiOutput(`COMMAND: Navigating to slide: ${navResult.slide.toUpperCase()}`);
      console.log(`AI: Decided [PRESENTATION MODE] -> Slide Match via Fuzzy Logic`);
      return;
    }

    // Default Fallback Matching (If fuzzy matching fails)
    const slideMatch = pptxSlidesRef.current.find(s => cleanCmd.length > 3 && s.title.toLowerCase().includes(cleanCmd));
    if (slideMatch) {
      setCurrentSlide(slideMatch.index - 1);
      setCurrentView('ppt');
      setAiOutput(`COMMAND: Navigating to slide: ${slideMatch.title.toUpperCase()}`);
      return;
    }

    setAiOutput(`COMMAND: Processing "${cleanCmd.toUpperCase()}" - No precise slide match found.`);
  };

  const navigateByTitle = (cleanSpoken) => {
    const currentTitles = slideTitlesRef.current;
    const currentSlides = pptxSlidesRef.current;

    if (!cleanSpoken || currentTitles.length === 0) return { action: "none" };

    let bestMatchIdx = -1;
    let highestScore = 0;
    
    // Normalize cleaned spoken text
    const spokenNormalized = cleanSpoken.toLowerCase().replace(/[^\w\s]/g, '').trim();
    if (spokenNormalized.length < 2) return { action: "none" };
    
    const spokenWords = spokenNormalized.split(/\s+/).filter(w => w.length > 2);

    currentTitles.forEach((title, index) => {
      const cleanTitle = title.toLowerCase().replace(/[^\w\s]/g, '').trim();
      if (!cleanTitle) return;

      let score = 0;

      // Match Priority 1: Exact Match
      if (cleanTitle === spokenNormalized) {
        score = 1.0;
      }
      // Match Priority 2: Direct Inclusion
      else if (cleanTitle.includes(spokenNormalized) || spokenNormalized.includes(cleanTitle)) {
        score = 0.9;
      }
      // Match Priority 3: Keyword overlap
      else if (spokenWords.length > 0) {
        const titleWords = cleanTitle.split(/\s+/).filter(w => w.length > 2);
        let commonWords = 0;
        spokenWords.forEach(word => {
          if (titleWords.some(tw => tw === word || tw.includes(word) || word.includes(tw))) {
              commonWords++;
          }
        });
        
        const wordScore = commonWords / Math.max(titleWords.length, 1);
        score = wordScore * 0.8;
      }

      // Match Priority 4: Slide Content Search fallback
      if (score < 0.7) {
        const slidePayload = currentSlides[index]?.content?.toLowerCase() || "";
        if (slidePayload.includes(spokenNormalized) && spokenNormalized.length >= 4) {
          score = Math.max(score, 0.75);
        }
      }

      if (score > highestScore) {
        highestScore = score;
        bestMatchIdx = index;
      }
    });

    // If confidence threshold (60%) reached, perform action
    if (highestScore >= 0.6 && bestMatchIdx !== -1) {
      setCurrentSlide(bestMatchIdx);
      setCurrentView('ppt');
      return { 
        action: "navigate", 
        slide: currentTitles[bestMatchIdx],
        score: highestScore
      };
    }
    
    return { action: "none" };
  };

  const handleManualSubmit = (e) => {
    e.preventDefault();
    if (manualInput.trim()) {
      handleVoiceCommand(manualInput);
      setManualInput('');
    }
  };

  const loadDemoData = () => {
    const demoFiles = [
      { id: 'demo1', name: 'Annual_Report.pdf', type: 'application/pdf', url: 'https://www.w3.org/WAI/ER/tests/xhtml/testfiles/resources/pdf/dummy.pdf' },
      { id: 'demo2', name: 'Market_Trends.csv', type: 'text/csv', url: '#', isDemo: true },
      { id: 'demo3', name: 'Product_Demo.mp4', type: 'video/mp4', url: 'https://interactive-examples.mdn.mozilla.net/media/cc0-videos/flower.mp4' },
      { id: 'demo4', name: 'Mock_Pitch.pptx', type: 'application/vnd.openxmlformats-officedocument.presentationml.presentation', isMockPpt: true }
    ];
    setFiles(prev => [...prev, ...demoFiles]);
    setActiveFile(demoFiles[0]);
    
    // Mock CSV data for demo
    if (demoFiles[1].isDemo) {
        processChartData([
            { Month: 'Jan', Value: 420 },
            { Month: 'Feb', Value: 580 },
            { Month: 'Mar', Value: 240 },
            { Month: 'Apr', Value: 890 },
            { Month: 'May', Value: 610 },
            { Month: 'Jun', Value: 720 },
            { Month: 'Jul', Value: 950 }
        ]);
    }
  };

  const handleFileUpload = (e) => {
    const uploadedFiles = Array.from(e.target.files);
    processFiles(uploadedFiles);
  };

  const processFiles = (uploadedFiles) => {
    const newFiles = uploadedFiles.map(file => ({
      id: Math.random().toString(36).substr(2, 9),
      name: file.name,
      type: file.type || getFileType(file.name),
      url: URL.createObjectURL(file),
      raw: file
    }));
    setFiles(prev => [...prev, ...newFiles]);
    if (!activeFile && newFiles.length > 0) setActiveFile(newFiles[0]);
  };

  const getFileType = (name) => {
    if (name.endsWith('.pdf')) return 'application/pdf';
    if (name.endsWith('.csv')) return 'text/csv';
    if (name.endsWith('.xlsx')) return 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet';
    if (name.endsWith('.docx')) return 'application/vnd.openxmlformats-officedocument.wordprocessingml.document';
    if (name.endsWith('.mp4')) return 'video/mp4';
    return 'application/octet-stream';
  };

  const nextSlide = () => {
    if (currentView === 'pdf') {
      setPdfPage(prev => Math.min(pdfNumPages, prev + 1));
    } else {
      setCurrentSlide(prev => prev + 1);
    }
  };
  const prevSlide = () => {
    if (currentView === 'pdf') {
      setPdfPage(prev => Math.max(1, prev - 1));
    } else {
      setCurrentSlide(prev => Math.max(0, prev - 1));
    }
  };

  const onDragOver = (e) => {
    e.preventDefault();
    setIsDragging(true);
  };

  const onDragLeave = () => {
    setIsDragging(false);
  };

  const onDrop = (e) => {
    e.preventDefault();
    setIsDragging(false);
    const uploadedFiles = Array.from(e.dataTransfer.files);
    processFiles(uploadedFiles);
  };

  // Dataset Processing
  useEffect(() => {
    if (activeFile && (activeFile.type === 'text/csv' || activeFile.type.includes('spreadsheet'))) {
      if (!activeFile.raw) return; // Skip if no raw file (e.g. demo datasets)
      
      const reader = new FileReader();
      reader.onload = (e) => {
        if (activeFile.type === 'text/csv') {
          Papa.parse(e.target.result, {
            header: true,
            complete: (results) => {
              processChartData(results.data);
            }
          });
        } else {
          const data = new Uint8Array(e.target.result);
          const workbook = XLSX.read(data, { type: 'array' });
          const firstSheet = workbook.Sheets[workbook.SheetNames[0]];
          const json = XLSX.utils.sheet_to_json(firstSheet);
          processChartData(json);
        }
      };
      if (activeFile.type === 'text/csv') {
        reader.readAsText(activeFile.raw);
      } else {
        reader.readAsArrayBuffer(activeFile.raw);
      }
    }
  }, [activeFile]);

  // PDF Processing
  useEffect(() => {
    if (activeFile && (activeFile.type.includes('pdf') || activeFile.type.includes('wordprocessingml') || activeFile.name.endsWith('.docx'))) {
      const loadDocument = async () => {
        setIsSlideLoading(true);
        try {
          let url = activeFile.url;

          // Handle DOCX to HTML conversion via Mammoth
          if (activeFile.type.includes('wordprocessingml') || activeFile.name.endsWith('.docx')) {
            const arrayBuffer = await activeFile.raw.arrayBuffer();
            const result = await mammoth.convertToHtml({ arrayBuffer });
            setDocxContent(result.value);
            setCurrentView('docx');
            setIsSlideLoading(false);
            return;
          }

          const loadingTask = pdfjsLib.getDocument(url);
          const pdf = await loadingTask.promise;
          setPdfDoc(pdf);
          setPdfNumPages(pdf.numPages);
          setPdfPage(1);
          setIsSlideLoading(false);
        } catch (err) {
          console.error("Document Loading Error:", err);
          setIsSlideLoading(false);
        }
      };
      loadDocument();
    } else {
      setPdfDoc(null);
      setDocxContent('');
    }
  }, [activeFile]);

  // PDF Page Rendering
  const pdfCanvasRef = useRef(null);
  useEffect(() => {
    if (pdfDoc && currentView === 'pdf' && pdfCanvasRef.current) {
      const renderPage = async () => {
        try {
          const page = await pdfDoc.getPage(pdfPage);
          const canvas = pdfCanvasRef.current;
          const context = canvas.getContext('2d');
          
          const viewport = page.getViewport({ scale: 2 }); // High quality
          canvas.height = viewport.height;
          canvas.width = viewport.width;

          const renderContext = {
            canvasContext: context,
            viewport: viewport
          };
          await page.render(renderContext).promise;
        } catch (err) {
          console.error("PDF Page Render Error:", err);
        }
      };
      renderPage();
    }
  }, [pdfDoc, pdfPage, currentView]);

  const processChartData = (data) => {
    if (!data || data.length === 0) return;
    const keys = Object.keys(data[0]);
    const labels = data.slice(0, 10).map(row => row[keys[0]]);
    const values = data.slice(0, 10).map(row => parseFloat(row[keys[1]]) || 0);

    setDatasetData({
      labels,
      datasets: [{
        label: keys[1],
        data: values,
        backgroundColor: [
          'rgba(0, 210, 255, 0.6)',
          'rgba(157, 80, 187, 0.6)',
          'rgba(255, 99, 132, 0.6)',
          'rgba(54, 162, 235, 0.6)',
          'rgba(255, 206, 86, 0.6)',
        ],
        borderColor: '#ffffff33',
        borderWidth: 1,
      }]
    });
  };

  // PPTX Processing
  useEffect(() => {
    if (activeFile && (activeFile.type.includes('presentation') || activeFile.name.toLowerCase().endsWith('.pptx'))) {
      const loadPpt = async () => {
        setIsSlideLoading(true);
        try {

          if (activeFile.isMockPpt) {
            const mockSlides = [
              { index: 1, title: 'Future of Presentation Flow', content: 'Our AI system renders slides locally and supports voice commands.', background: 'linear-gradient(135deg, #0a0a0f 0%, #1a1a2e 100%)', visualShapes: [
                { type: 'text', x: 100, y: 150, w: 760, h: 100, paragraphs: [{ text: 'Present Flow: Voice-First Era', style: { fontSize: 56, color: '#00d2ff', bold: true } }] },
                { type: 'text', x: 100, y: 300, w: 760, h: 200, paragraphs: [{ text: 'Experience seamless transitions and intelligent automated navigation.', style: { fontSize: 28, color: '#ccc' } }] }
              ]},
              { index: 2, title: 'Key Features Breakdown', content: 'Supports PDF, PPTX, and CSV formats with live analysis.', background: '#0a0a0f', visualShapes: [
                { type: 'text', x: 100, y: 80, w: 760, h: 80, paragraphs: [{ text: 'Dynamic Presentation Support', style: { fontSize: 42, color: '#9d50bb', bold: true } }] },
                { type: 'text', x: 120, y: 200, w: 700, h: 300, paragraphs: [{ text: '• PDF Integrated Rendering\n• PPTX Shape Processing\n• Live Data Visualization\n• System Command Launcher', style: { fontSize: 24, color: '#eee' } }] }
              ]},
              { index: 3, title: 'Voice Intelligence', content: 'Neural command processing and fuzzy matching.', background: '#0f0f1a', visualShapes: [
                { type: 'text', x: 100, y: 100, w: 760, h: 80, paragraphs: [{ text: 'Voice Control Engine', style: { fontSize: 42, color: '#00d2ff', bold: true } }] },
                { type: 'text', x: 100, y: 220, w: 760, h: 200, paragraphs: [{ text: 'Say "Go to introduction" or "Show features" to navigate instantly. Our neural engine handles natural speech and fillers with 95% accuracy.', style: { fontSize: 22, color: '#aaa' } }] }
              ]},
              { index: 4, title: 'Data Insights Demo', content: 'CSV and XLSX analysis module.', background: '#0a1a1f', visualShapes: [
                { type: 'text', x: 100, y: 150, w: 760, h: 100, paragraphs: [{ text: 'Real-time Charting', style: { fontSize: 48, color: '#7ed56f', bold: true } }] },
                { type: 'text', x: 100, y: 280, w: 760, h: 150, paragraphs: [{ text: 'Switch to the "Dataset" view using your voice to see live trend analysis from any spreadsheet.', style: { fontSize: 24, color: '#ccc' } }] }
              ]},
              { index: 5, title: 'Integrated Ecosystem', content: 'Works with Chrome, VS Code and more.', background: '#1a0a0f', visualShapes: [
                { type: 'text', x: 100, y: 100, w: 760, h: 80, paragraphs: [{ text: 'System Interactivity', style: { fontSize: 42, color: '#ff4b2b', bold: true } }] },
                { type: 'text', x: 100, y: 200, w: 700, h: 200, paragraphs: [{ text: 'Launch your tools directly from your voice. The integrated system launcher bridges the gap between presenting and doing.', style: { fontSize: 24, color: '#eee' } }] }
              ]}
            ];
            setPptxSlides(mockSlides);
            setSlideTitles(mockSlides.map(s => s.title));
            setCurrentSlide(0);
            setIsSlideLoading(false);
            return;
          }

          const arrayBuffer = await activeFile.raw.arrayBuffer();
          const pptxData = await parsePPTX(arrayBuffer);
          
          if (pptxData.size) {
            setPptxDeckSize({
                width: pptxData.size.width || 960,
                height: pptxData.size.height || 540
            });
          }

          const slides = pptxData.slides.map((slide, i) => {
            let title = '';
            let allText = '';
            
            const texts = [];
            const processedShapes = (slide.shapes || []).map(shape => {
                if (shape.text) texts.push(shape.text);
                if (shape.paragraphs) {
                    shape.paragraphs.forEach(p => {
                        if (p.runs) texts.push(...p.runs.map(r => r.text));
                    });
                }
                
                return {
                    type: shape.type,
                    x: shape.x,
                    y: shape.y,
                    w: shape.width,
                    h: shape.height,
                    text: shape.text,
                    paragraphs: shape.paragraphs,
                    src: shape.src,
                    style: {
                        color: shape.style?.color || '#333',
                        fontSize: shape.style?.fontSize || 18,
                        fontFamily: shape.style?.fontFace || 'Inter, sans-serif',
                        textAlign: shape.style?.align || 'left',
                        bold: shape.style?.bold || false,
                        fill: shape.fill?.color || (shape.type === 'text' ? 'transparent' : 'rgba(255,255,255,0.1)'),
                        opacity: shape.style?.opacity || 1
                    }
                };
            });
            
            allText = texts.join(' ');
            if (texts.length > 0) {
               title = texts[0].length > 3 ? texts[0] : (texts[1] || `Slide ${i + 1}`);
            } else {
               title = `Slide ${i + 1}`;
            }

            return {
              index: i + 1,
              title: title.substring(0, 40),
              content: allText,
              rawSlide: slide,
              visualShapes: processedShapes,
              background: slide.background?.color || slide.fill?.color || 'white'
            };
          });

          // PRE-RENDERING PIPELINE: Convert all slides to PNG snapshots during upload
          const renderCache = {};
          const offscreenCanvas = document.createElement('canvas');
          offscreenCanvas.width = pptxData.size?.width || 960;
          offscreenCanvas.height = pptxData.size?.height || 540;
          
          try {
              const renderer = new SlideRenderer(offscreenCanvas, {
                 width: offscreenCanvas.width,
                 height: offscreenCanvas.height,
                 scale: 2 // High quality
              });

              console.log(`SYSTEM: Pre-rendering ${slides.length} slides to PNG format...`);
              for(let i=0; i < pptxData.slides.length; i++) {
                 await renderer.renderSlide(pptxData.slides[i]);
                 renderCache[i] = offscreenCanvas.toDataURL('image/png');
                 // Periodic progress log
                 if ((i+1) % 5 === 0) console.log(`SYSTEM: Pre-rendered ${i+1}/${slides.length} slides...`);
              }
              setSlideImages(renderCache);
              console.log("SYSTEM: All slides pre-rendered successfully.");
          } catch(renderErr) {
              console.error("SYSTEM: Pre-rendering pipeline failed, falling back to live mode.", renderErr);
          }

          setPptxSlides(slides);
          setSlideTitles(slides.map(s => s.title));
          setCurrentSlide(0);
          // Force min delay for smooth transition
          setTimeout(() => {
             setIsSlideLoading(false);
          }, 400); 
        } catch (err) {
          console.error("PPTX Parsing Error:", err);
          setIsSlideLoading(false);
        }

      };
      loadPpt();
    } else {
        setPptxSlides([]);
    }
  }, [activeFile]);

  return (
    <div className={`flex h-screen w-screen bg-[#0a0a0f] text-white overflow-hidden font-sans transition-all duration-700 ${isFullscreen ? 'p-0' : ''}`}>
      {/* Left Sidebar - Hidden in Fullscreen */}
      {!isFullscreen && (
        <div className="w-80 flex flex-col glass-panel border-r border-white/10 p-4 gap-6">
        <div className="flex items-center gap-2 mb-2">
          <div className="w-10 h-10 rounded-xl bg-gradient-to-br from-neon-blue to-neon-purple flex items-center justify-center">
            <Layout size={24} className="text-white" />
          </div>
          <h1 className="text-xl font-bold tracking-tight neon-glow">Present Flow</h1>
        </div>

        {/* Upload Section */}
        <div 
          onDragOver={onDragOver}
          onDragLeave={onDragLeave}
          onDrop={onDrop}
          className={`relative border-2 border-dashed rounded-2xl p-6 transition-all duration-300 flex flex-col items-center justify-center gap-3 cursor-pointer
            ${isDragging ? 'border-neon-blue bg-neon-blue/10' : 'border-white/10 hover:border-white/20'}`}
        >
          <input type="file" className="absolute inset-0 opacity-0 cursor-pointer" multiple onChange={handleFileUpload} />
          <Upload className={`w-8 h-8 ${isDragging ? 'text-neon-blue' : 'text-gray-400'}`} />
          <p className="text-sm text-center text-gray-400">Drag & Drop or <span className="text-neon-blue">Browse</span></p>
          <div className="flex gap-2 mt-1">
            <span className="text-[10px] px-2 py-0.5 rounded bg-white/5 text-gray-400">PDF</span>
            <span className="text-[10px] px-2 py-0.5 rounded bg-white/5 text-gray-400">PPTX</span>
            <span className="text-[10px] px-2 py-0.5 rounded bg-white/5 text-gray-400">CSV</span>
          </div>
        </div>

        {/* Tabs */}
        <div className="flex p-1 bg-white/5 rounded-xl">
          {['Slides', 'Datasets', 'Videos'].map(tab => (
            <button
              key={tab}
              onClick={() => setActiveTab(tab)}
              className={`flex-1 py-2 text-xs font-medium rounded-lg transition-all
                ${activeTab === tab ? 'bg-white/10 text-neon-blue' : 'text-gray-400 hover:text-white'}`}
            >
              {tab}
            </button>
          ))}
        </div>

        {/* Asset Library */}
        <div className="flex-1 overflow-y-auto space-y-2 pr-2">
          <div className="flex justify-between items-center mb-2">
            <p className="text-[10px] font-semibold uppercase tracking-wider text-gray-500">Recent Files</p>
            <button 
              onClick={loadDemoData}
              className="text-[10px] text-neon-blue hover:underline font-bold"
            >
              Load Demo
            </button>
          </div>
          {files.map(file => (
            <div 
              key={file.id}
              onClick={() => setActiveFile(file)}
              className={`p-3 rounded-xl flex items-center gap-3 cursor-pointer transition-all border
                ${activeFile?.id === file.id ? 'bg-neon-blue/10 border-neon-blue/50' : 'bg-white/5 border-transparent hover:bg-white/10'}`}
            >
              {file.type.includes('pdf') || file.type.includes('presentation') ? <FileText size={18} className="text-neon-blue" /> :
               file.type.includes('video') ? <Video size={18} className="text-neon-purple" /> :
               <Database size={18} className="text-yellow-400" />}
              <div className="flex-1 min-w-0">
                <p className="text-sm font-medium truncate">{file.name}</p>
                <p className="text-[10px] text-gray-500 uppercase">{file.type.split('/')[1]}</p>
              </div>
            </div>
          ))}
        </div>
      </div>
      )}

      {/* Center Stage */}
      <div className={`flex-1 flex flex-col relative transition-all duration-700 ${isFullscreen ? 'w-screen h-screen' : ''}`}>
        {!isFullscreen && (
          <header className="p-4 flex items-center justify-between glass-panel border-b border-white/10 z-10">
            <div className="flex items-center gap-4">
              <span className="text-sm font-medium text-gray-400 px-3 py-1 bg-white/5 rounded-full border border-white/10 uppercase tracking-tighter">
                Presenting: {activeFile?.name || 'No file selected'}
              </span>
            </div>
            <div className="flex gap-2">
              <button className="p-2 hover:bg-white/5 rounded-lg text-gray-400 transition-colors"><Maximize size={18}/></button>
              <button className="p-2 hover:bg-white/5 rounded-lg text-gray-400 transition-colors"><Settings size={18}/></button>
            </div>
          </header>
        )}

        <main className={`flex-1 relative flex items-center justify-center overflow-hidden transition-all duration-700 
          ${isFullscreen ? 'p-0 bg-black' : 'p-6 bg-[url("https://www.transparenttextures.com/patterns/carbon-fibre.png")]'}`}>
          <AnimatePresence mode="wait">
            {!activeFile ? (
              <motion.div 
                initial={{ opacity: 0, scale: 0.9 }} 
                animate={{ opacity: 1, scale: 1 }}
                className="text-center space-y-4"
              >
                <div className="w-24 h-24 rounded-3xl bg-white/5 border border-white/10 flex items-center justify-center mx-auto mb-6">
                  <Play size={40} className="text-neon-blue opacity-50" />
                </div>
                <h2 className="text-2xl font-bold">Ready to Present</h2>
                <p className="text-gray-400 max-w-sm">Upload a file or select one from the library to begin. Use voice commands to control your flow.</p>
                {!hasGesture && (
                  <button 
                    onClick={enableMasterSync}
                    className="mt-4 px-6 py-3 rounded-xl bg-neon-blue text-black font-bold hover:scale-105 transition-all shadow-lg shadow-neon-blue/20"
                  >
                    Sync Immersive Features
                  </button>
                )}
              </motion.div>
            ) : (
              <motion.div 
                key={activeFile.id + isFullscreen}
                initial={{ opacity: 0 }}
                animate={{ opacity: 1 }}
                exit={{ opacity: 0 }}
                transition={{ duration: 0.3 }}
                className={`flex items-center justify-center relative shadow-2xl transition-all duration-500 
                   ${isFullscreen ? 'w-screen h-screen max-w-none bg-black rounded-none shadow-none' : 'w-full h-full max-w-5xl glass-panel rounded-2xl shadow-neon-blue/20'}`}
              >
                {currentView === 'ppt' ? (
                  /*
                   * SLIDE STAGE
                   * ─────────────────────────────────────────────────────────
                   * Outer container: position:relative + overflow:hidden.
                   * It fills the motion.div completely and is what we measure.
                   * The callback ref `measureContainer` fires the moment this
                   * div mounts, so scale is always resolved before the slide
                   * becomes visible.
                   *
                   * Inner slide canvas: position:absolute, native 960×540 px.
                   * Centered via top/left 50% + translate(-50%,-50%), then
                   * scaled from its center.  Because it's absolute it has ZERO
                   * layout footprint — it can never overflow or shift siblings.
                   */
                  <div
                    ref={measureContainer}
                    style={{
                      position: 'relative',
                      width: '100%',
                      height: '100%',
                      overflow: 'hidden',
                      background: isFullscreen ? 'black' : 'transparent',
                      display: 'flex',
                      alignItems: 'center',
                      justifyContent: 'center'
                    }}
                  >
                    {/* Loading overlay — always in flow above the slide */}
                    {isSlideLoading && (
                      <div style={{
                        position: 'absolute', inset: 0, zIndex: 100,
                        display: 'flex', flexDirection: 'column',
                        alignItems: 'center', justifyContent: 'center',
                        background: 'rgba(0,0,0,0.85)', backdropFilter: 'blur(4px)',
                        borderRadius: isFullscreen ? '0' : '12px'
                      }}>
                        <div className="w-12 h-12 border-4 border-neon-blue/30 border-t-neon-blue rounded-full animate-spin mb-4" />
                        <p className="text-neon-blue font-bold tracking-widest text-xs uppercase animate-pulse">Synchronizing Core Engine...</p>
                      </div>
                    )}

                    {/* Slide canvas — absolutely centered, scaled from center */}
                    <div
                      ref={slideRef}
                      tabIndex={0}
                      className="outline-none"
                      style={{
                        position: 'absolute',
                        width: `${pptxDeckSize.width}px`,
                        height: `${pptxDeckSize.height}px`,
                        top: '50%',
                        left: '50%',
                        /* translate(-50%,-50%) centers the element, then scale() zooms from that center */
                        transform: `translate(-50%, -50%) scale(${scale > 0 ? scale : 0})`,
                        transformOrigin: 'center center',
                        /* Hidden until first scale is resolved — no FOUC */
                        opacity: scale > 0 ? 1 : 0,
                        transition: 'opacity 0.3s ease',
                        willChange: 'transform, opacity'
                      }}
                    >
                      {/* Slide background + shapes */}
                      <AnimatePresence mode="wait">
                        <motion.div
                          key={currentSlide}
                          initial={{ opacity: 0 }}
                          animate={{ opacity: isSlideLoading ? 0 : 1 }}
                          exit={{ opacity: 0 }}
                          transition={{ duration: 0.3 }}
                          style={{
                            position: 'absolute',
                            inset: 0,
                            background: pptxSlides[currentSlide]?.background || '#ffffff'
                          }}
                        >
                          {slideImages[currentSlide] ? (
                            <img
                              src={slideImages[currentSlide]}
                              style={{ width: '100%', height: '100%', objectFit: 'fill', display: 'block' }}
                              alt="Slide"
                            />
                          ) : (
                            (pptxSlides[currentSlide]?.visualShapes || []).map((shape, idx) => (
                              <div key={idx} style={{
                                position: 'absolute',
                                left: `${shape.x}px`,
                                top: `${shape.y}px`,
                                width: `${shape.w}px`,
                                height: `${shape.h}px`,
                                zIndex: idx + 1,
                                backgroundColor: shape.style?.fill || 'transparent',
                                display: 'flex',
                                flexDirection: 'column',
                                justifyContent: 'center',
                                opacity: shape.style?.opacity,
                                pointerEvents: 'none',
                                overflow: 'hidden'
                              }}>
                                {shape.src ? (
                                  <img src={shape.src} style={{ width: '100%', height: '100%', objectFit: 'contain' }} alt="" />
                                ) : (
                                  shape.paragraphs?.map((p, pi) => (
                                    <div key={pi} style={{
                                      fontSize: `${p.style?.fontSize || 18}px`,
                                      color: p.style?.color || '#333',
                                      textAlign: p.style?.align || 'left',
                                      fontWeight: p.style?.bold ? 'bold' : 'normal',
                                      fontFamily: p.style?.fontFace || 'Inter',
                                      lineHeight: 1.2,
                                      whiteSpace: 'pre-wrap'
                                    }}>{p.text || (p.runs?.map(r => r.text).join(''))}</div>
                                  ))
                                )}
                              </div>
                            ))
                          )}
                        </motion.div>
                      </AnimatePresence>
                    </div>
                  </div>
                ) : currentView === 'video' ? (
                  <div className="w-full h-full bg-black flex items-center justify-center p-8">
                    <video 
                        ref={videoRef}
                        src={activeFile?.type.includes('video') ? activeFile.url : (filesRef.current.find(f => f.type.startsWith('video/'))?.url)} 
                        controls 
                        autoPlay
                        className={`max-w-full max-h-full rounded-xl border border-white/10 ${isFullscreen ? 'w-screen h-screen rounded-none border-none' : ''}`}
                    />
                  </div>
                ) : currentView === 'pdf' ? (
                  <div className={`w-full h-full bg-zinc-900 flex flex-col items-center overflow-auto p-4 ${isFullscreen ? 'p-0 bg-black' : ''}`}>
                    <div className="relative shadow-2xl bg-white">
                      <canvas 
                        ref={pdfCanvasRef} 
                        className={`max-w-full h-auto ${isFullscreen ? 'h-screen w-auto' : ''}`}
                      />
                      {pdfNumPages > 0 && !isFullscreen && (
                        <div className="absolute bottom-4 right-4 px-3 py-1 bg-black/50 backdrop-blur-md rounded text-white text-xs">
                          Page {pdfPage} / {pdfNumPages}
                        </div>
                      )}
                    </div>
                  </div>
                ) : currentView === 'docx' ? (
                   <div className="w-full h-full bg-white text-black overflow-auto p-12 docx-container">
                     <div dangerouslySetInnerHTML={{ __html: docxContent }} className="max-w-3xl mx-auto prose" />
                   </div>
                ) : (
                  <div className="w-full h-full p-8 flex flex-col gap-6 bg-[#0a0a0f]">
                    <div className="flex items-center justify-between">
                      <h3 className="text-2xl font-bold bg-gradient-to-r from-neon-blue to-neon-purple bg-clip-text text-transparent uppercase tracking-tighter">Dataset Insights</h3>
                      <div className="px-4 py-1 rounded-full bg-white/5 border border-white/10 text-[10px] text-gray-500 font-mono italic">REAL-TIME TELEMETRY ACTIVE</div>
                    </div>
                    <div className="flex-1 w-full glass-panel rounded-3xl p-8 flex flex-col gap-8 overflow-hidden">
                        {datasetData ? (
                            <div className="grid grid-cols-1 md:grid-cols-2 gap-8 h-full">
                                <div className="bg-white/5 p-6 rounded-2xl border border-white/5 flex flex-col gap-4">
                                  <p className="text-[10px] font-bold text-gray-500 uppercase">Growth Velocity</p>
                                  <div className="flex-1 min-h-0"><Bar data={datasetData} options={{ maintainAspectRatio: false, plugins: { legend: { display: false } } }} /></div>
                                </div>
                                <div className="bg-white/5 p-6 rounded-2xl border border-white/5 flex flex-col gap-4">
                                  <p className="text-[10px] font-bold text-gray-500 uppercase">Trend Analysis</p>
                                  <div className="flex-1 min-h-0"><Line data={datasetData} options={{ maintainAspectRatio: false, plugins: { legend: { display: false } } }} /></div>
                                </div>
                                <div className="bg-white/5 p-6 rounded-2xl border border-white/5 col-span-1 md:col-span-2 flex flex-col gap-4 items-center">
                                  <p className="text-[10px] font-bold text-gray-500 uppercase">Distribution Matrix</p>
                                  <div className="h-64 w-64"><Pie data={datasetData} options={{ maintainAspectRatio: false }} /></div>
                                </div>
                            </div>
                        ) : (
                          <div className="flex-1 flex flex-col items-center justify-center text-center space-y-4 opacity-50">
                            <div className="w-16 h-16 rounded-full bg-white/5 flex items-center justify-center border border-white/10"><Database size={32} className="text-gray-600" /></div>
                            <p className="text-gray-500 max-w-xs text-sm">No dataset loaded. Upload a CSV or say "Show dataset analysis" to start telemetry visualization.</p>
                          </div>
                        )}
                    </div>
                  </div>
                )}

                {/* Navigation Overlay */}
                {(currentView === 'ppt' || currentView === 'pdf') && !isFullscreen && (
                  <div className="absolute inset-x-0 bottom-8 flex justify-center items-center gap-4 pointer-events-none">
                    <button 
                      onClick={prevSlide}
                      className="p-3 rounded-full bg-black/60 backdrop-blur-md border border-white/10 hover:bg-black/80 transition-all pointer-events-auto"
                    >
                      <ChevronLeft size={24}/>
                    </button>
                    <span className="px-4 py-2 rounded-full bg-black/60 backdrop-blur-md border border-white/10 text-sm font-medium tabular-nums">
                      {currentView === 'pdf' ? `Page ${pdfPage} / ${pdfNumPages}` : `Slide ${currentSlide + 1}`}
                    </span>
                    <button 
                      onClick={nextSlide}
                      className="p-3 rounded-full bg-black/60 backdrop-blur-md border border-white/10 hover:bg-black/80 transition-all pointer-events-auto"
                    >
                      <ChevronRight size={24}/>
                    </button>
                  </div>
                )}
              </motion.div>
            )}
          </AnimatePresence>
        </main>

        {!isFullscreen && (
          <footer className="p-6 glass-panel border-t border-white/10">
            <div className="max-w-4xl mx-auto flex items-center gap-6">
            <div className="relative group">
              <button 
                onClick={toggleListening}
                className={`w-14 h-14 rounded-2xl flex items-center justify-center transition-all duration-500 shadow-xl
                  ${isListening ? 'bg-red-500 shadow-red-500/40' : 'bg-neon-blue shadow-neon-blue/40 hover:scale-105'}`}
              >
                {isListening ? <MicOff size={24}/> : <Mic size={24}/>}
              </button>
              {isListening && (
                <div className="absolute -top-1 -right-1 w-4 h-4 rounded-full bg-red-400 animate-ping" />
              )}
            </div>

            <div className="flex-1 flex flex-col gap-2">
              <form onSubmit={handleManualSubmit} className="flex items-center gap-3">
                <div className="flex-1 h-12 bg-white/5 border border-white/10 rounded-xl flex items-center px-4 focus-within:border-neon-blue/50 transition-all">
                  <input 
                    type="text"
                    value={manualInput}
                    onChange={(e) => setManualInput(e.target.value)}
                    placeholder={isListening ? "Listening..." : "Type a natural language command (e.g. 'Show dataset results')"}
                    className="w-full bg-transparent border-none outline-none text-sm placeholder:text-gray-600"
                  />
                </div>
                {transcript && (
                  <div className="absolute -top-8 left-20 px-3 py-1 bg-neon-blue/20 rounded-lg border border-neon-blue/30 text-[10px] text-neon-blue animate-pulse">
                    Detected: {transcript}
                  </div>
                )}
                <div className="h-12 w-24 bg-white/5 border border-white/10 rounded-xl flex items-center justify-center overflow-hidden">
                    {/* Mock Waveform */}
                    <div className="flex items-end gap-1 h-6">
                        {[1,2,3,4,5,6].map(i => (
                            <motion.div
                                key={i}
                                animate={isListening ? { height: [4, 16, 4, 12, 4] } : { height: 4 }}
                                transition={{ repeat: Infinity, duration: 0.5, delay: i * 0.1 }}
                                className="w-1 bg-neon-blue rounded-full"
                            />
                        ))}
                    </div>
                </div>
              </form>
            </div>
            </div>
          </footer>
        )}
      </div>

      {/* Right Panel - Hidden in Fullscreen */}
      {!isFullscreen && (
        <div className="w-72 glass-panel border-l border-white/10 p-4 flex flex-col gap-6">
        <div className="space-y-4">
          <div className="flex items-center justify-between">
            <h3 className="text-sm font-semibold uppercase tracking-wider text-gray-400">Preview</h3>
            <span className="text-[10px] text-neon-blue bg-neon-blue/10 px-2 py-0.5 rounded-full border border-neon-blue/30 font-bold">LIVE</span>
          </div>
          <div className="aspect-video bg-black rounded-xl border border-white/10 overflow-hidden relative shadow-lg">
             {activeFile ? (
               <div className="w-full h-full flex items-center justify-center bg-zinc-900 text-[10px] text-gray-500 text-center p-4">
                 {activeFile.name} preview active
               </div>
             ) : (
               <div className="w-full h-full bg-zinc-900/50 flex items-center justify-center">
                 <Layout size={24} className="text-zinc-800" />
               </div>
             )}
          </div>
        </div>

        <div className="flex-1 flex flex-col min-h-0">
          <div className="flex items-center gap-2 mb-4">
            <History size={16} className="text-gray-500" />
            <h3 className="text-sm font-semibold uppercase tracking-wider text-gray-400">Command Log</h3>
          </div>
          <div className="flex-1 overflow-y-auto space-y-3 pr-2 scrollbar-none">
            {commandLog.map(log => (
              <motion.div 
                initial={{ opacity: 0, x: 10 }}
                animate={{ opacity: 1, x: 0 }}
                key={log.id} 
                className="p-3 bg-white/5 rounded-xl border border-white/5 space-y-1"
              >
                <div className="flex justify-between items-center text-[10px]">
                  <span className="text-neon-blue font-bold uppercase">Success</span>
                  <span className="text-gray-600 font-mono">{log.timestamp}</span>
                </div>
                <p className="text-sm text-gray-300 italic">"{log.text}"</p>
              </motion.div>
            ))}
            {commandLog.length === 0 && (
              <div className="h-full flex flex-col items-center justify-center text-center opacity-30 grayscale">
                <Mic size={32} className="mb-2" />
                <p className="text-xs">No voice activity</p>
              </div>
            )}
          </div>
        </div>

        <div className="p-4 bg-neon-purple/10 border border-neon-purple/30 rounded-2xl">
          <p className="text-[11px] font-bold text-neon-purple uppercase mb-1">AI Insight</p>
          {aiOutput ? (
            <pre className="text-xs text-neon-blue bg-black/40 p-2 rounded break-all whitespace-pre-wrap">
              {aiOutput}
            </pre>
          ) : (
            <p className="text-xs text-gray-300 leading-relaxed">
              Present Flow offline AI is active. Try saying <span className="text-white italic">"Start with introduction"</span> or <span className="text-white italic">"Show existing method"</span>.
            </p>
          )}
        </div>
      </div>
      )}
    </div>
  );
};

export default App;
