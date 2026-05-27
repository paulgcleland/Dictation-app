import React, { useState, useEffect, useRef } from "react";
import {
  Mic,
  MicOff,
  Save,
  Download,
  Settings,
  Info,
  Trash2,
  ChevronRight,
  Command,
  Plus,
  X,
  Search,
  RotateCcw,
  Sparkles,
  HelpCircle,
  Video,
  Bold,
  Italic,
  Underline,
  Heading1
} from "lucide-react";
import { motion, AnimatePresence } from "motion/react";
import ReactQuill from "react-quill-new";
import { Document, Packer, Paragraph, TextRun } from "docx";
import { saveAs } from "file-saver";
import { float32ToInt16, base64Encode } from "./lib/audio-utils";
import { GoogleGenAI, Modality } from "@google/genai";
import "react-quill-new/dist/quill.snow.css";

interface CommandMapping {
  [key: string]: string;
}

const DEFAULT_COMMANDS: CommandMapping = {
  "full stop": ".",
  "period": ".",
  "comma": ",",
  "question mark": "?",
  "exclamation mark": "!",
  "colon": ":",
  "semicolon": ";",
  "new line": "\n",
  "new paragraph": "\n\n",
  "open quote": "\"",
  "close quote": "\"",
  "open parenthesis": "(",
  "close parenthesis": ")",
  "hyph": "-",
  "dash": "-"
};

const LOCAL_STORAGE_KEY = "scribe_custom_commands";
const EDITOR_CONTENT_KEY = "scribe_editor_content";

export default function App() {
  const [isRecording, setIsRecording] = useState(false);
  const [editorContent, setEditorContent] = useState("");
  const [status, setStatus] = useState<"idle" | "connecting" | "recording" | "error">("idle");
  const [lastSaved, setLastSaved] = useState<Date | null>(null);

  // Ref hook to prevent state closure sync issue in onaudioprocess
  const statusRef = useRef(status);
  useEffect(() => {
    statusRef.current = status;
  }, [status]);

  // Rich Text voice formatting command styles
  const [isBold, setIsBold] = useState(false);
  const [isItalic, setIsItalic] = useState(false);
  const [isUnderline, setIsUnderline] = useState(false);
  const [isHeader, setIsHeader] = useState(false);
  
  // Modals & UI States
  const [showSettings, setShowSettings] = useState(false);
  const [showHelp, setShowHelp] = useState(false);
  const [searchQuery, setSearchQuery] = useState("");
  
  // Custom command states
  const [commands, setCommands] = useState<CommandMapping>(() => {
    try {
      const saved = localStorage.getItem(LOCAL_STORAGE_KEY);
      if (saved) {
        return JSON.parse(saved);
      }
    } catch (e) {
      console.error("Error reading custom commands:", e);
    }
    return DEFAULT_COMMANDS;
  });

  const [newTrigger, setNewTrigger] = useState("");
  const [newResult, setNewResult] = useState(".");
  const [commandError, setCommandError] = useState("");

  const quillRef = useRef<any>(null);
  const audioContextRef = useRef<AudioContext | null>(null);
  const processorRef = useRef<ScriptProcessorNode | null>(null);
  const streamRef = useRef<MediaStream | null>(null);
  const sessionRef = useRef<any>(null);

  // Load editor content on mount
  useEffect(() => {
    try {
      const saved = localStorage.getItem(EDITOR_CONTENT_KEY);
      if (saved) {
        setEditorContent(saved);
      }
    } catch (e) {
      console.error("Error reloading saved content:", e);
    }
  }, []);

  // Auto-save editor content to localStorage
  useEffect(() => {
    if (editorContent) {
      try {
        localStorage.setItem(EDITOR_CONTENT_KEY, editorContent);
      } catch (e) {
        console.error("Error auto-saving content:", e);
      }
    }
  }, [editorContent]);

  // Persist custom commands to localStorage on update
  useEffect(() => {
    try {
      localStorage.setItem(LOCAL_STORAGE_KEY, JSON.stringify(commands));
    } catch (e) {
      console.error("Error saving custom commands:", e);
    }
  }, [commands]);

  const applyFormattingCommand = (formatType: string) => {
    const editor = quillRef.current?.getEditor();
    if (!editor) return;

    const range = editor.getSelection();
    
    if (formatType === "bold") {
      if (range && range.length > 0) {
        const currentFormat = editor.getFormat(range);
        editor.format('bold', !currentFormat.bold);
      } else {
        setIsBold(prev => !prev);
      }
    } else if (formatType === "italics") {
      if (range && range.length > 0) {
        const currentFormat = editor.getFormat(range);
        editor.format('italic', !currentFormat.italic);
      } else {
        setIsItalic(prev => !prev);
      }
    } else if (formatType === "underline") {
      if (range && range.length > 0) {
        const currentFormat = editor.getFormat(range);
        editor.format('underline', !currentFormat.underline);
      } else {
        setIsUnderline(prev => !prev);
      }
    } else if (formatType === "heading") {
      if (range && range.length > 0) {
        const currentFormat = editor.getFormat(range);
        editor.format('header', currentFormat.header === 1 ? false : 1);
      } else {
        setIsHeader(prev => !prev);
      }
    } else if (formatType === "regular") {
      if (range && range.length > 0) {
        editor.removeFormat(range.index, range.length);
      } else {
        setIsBold(false);
        setIsItalic(false);
        setIsUnderline(false);
        setIsHeader(false);
      }
    }
  };

  const processFormattingOrInsert = (text: string) => {
    const cleanText = text.trim().toLowerCase().replace(/[.,\/#!$%\^&\*;:{}=\-_`~()]/g, "");
    
    // Command word exact matches
    if (cleanText === "bold" || cleanText === "make bold" || cleanText === "toggle bold") {
      applyFormattingCommand("bold");
      return;
    }
    if (cleanText === "italics" || cleanText === "italic" || cleanText === "make italic" || cleanText === "make italics" || cleanText === "toggle italic" || cleanText === "toggle italics") {
      applyFormattingCommand("italics");
      return;
    }
    if (cleanText === "underline" || cleanText === "make underline" || cleanText === "toggle underline") {
      applyFormattingCommand("underline");
      return;
    }
    if (cleanText === "heading one" || cleanText === "heading 1" || cleanText === "make heading 1" || cleanText === "make heading one") {
      applyFormattingCommand("heading");
      return;
    }
    if (cleanText === "clear formatting" || cleanText === "plain text" || cleanText === "regular" || cleanText === "stop formatting") {
      applyFormattingCommand("regular");
      return;
    }

    // Check punctuation dictionary on incoming text if it matches a custom command
    const lowerText = text.toLowerCase().trim();
    for (const cue of Object.keys(commands)) {
      if (lowerText === cue) {
        insertAtCursor(commands[cue]);
        return;
      }
    }

    insertAtCursor(text);
  };

  const insertAtCursor = (text: string) => {
    const editor = quillRef.current?.getEditor();
    if (!editor) return;

    const range = editor.getSelection();
    const index = range ? range.index : editor.getLength() - 1;
    
    editor.insertText(index, text);
    
    const textLength = text.length;
    if (textLength > 0) {
      if (isBold) {
        editor.formatText(index, textLength, 'bold', true);
      }
      if (isItalic) {
        editor.formatText(index, textLength, 'italic', true);
      }
      if (isUnderline) {
        editor.formatText(index, textLength, 'underline', true);
      }
      if (isHeader) {
        editor.formatText(index, textLength, 'header', 1);
      }
    }
    
    editor.setSelection(index + textLength);
  };

  const startStreaming = async () => {
    setStatus("connecting");
    setCommandError("");

    try {
      const ai = new GoogleGenAI({ apiKey: process.env.GEMINI_API_KEY });
      
      // Dynamic instructions utilizing currently configured custom command mappings of formatting & rich text commands
      const systemInstruction = `You are a professional, real-time dictation and formatting assistant.
Your absolute only task is to transcribe the user's spoken audio accurately into text.
INTERPRET and apply verbal command cues immediately into symbols or text modifications.
Current active commands dictionary is as follows:
${Object.entries(commands)
  .map(([cue, action]) => {
    let actionDesc = action;
    if (action === "\n") actionDesc = "[NEW LINE]";
    if (action === "\n\n") actionDesc = "[NEW PARAGRAPH]";
    return `- "${cue}" -> "${actionDesc}"`;
  })
  .join("\n")}

Rule 1: If the user says any of the verbal cues from the dictionary, insert the exact mapped output.
Rule 2: Apply proper automatic sentence-level capitalization and spacing when adding punctuation.
Rule 3: NEVER speak audio back to the user under any circumstance.
Rule 4: Do not include explanations, prefixes, tags, metadata or chatbot commentary. Return ONLY the transcribed text.
Rule 5: When the user says formatting cues like "bold", "italics" (or "italic"), "underline", "heading one" (or "heading 1"), or "clear formatting" (or "plain text" or "regular") as direct formatting instructions, output ONLY that command word so the client-side system can intercept and apply it. Do not convert them or translate them unless it is part of a longer sentence (e.g., "He made a bold claim").`;

      const sessionPromise = ai.live.connect({
        model: "gemini-3.1-flash-live-preview",
        callbacks: {
          onopen: () => {
            console.log("Gemini Dictation Live Session opened");
            sessionPromise.then(session => {
              setupAudio(session);
              setStatus("recording");
              setIsRecording(true);
            });
          },
          onmessage: (message) => {
            console.log("Message received from Live Channel:", message);
            
            // 1. Handle Model's Formatted Text Response
            const textParts = message.serverContent?.modelTurn?.parts;
            let textInserted = false;
            if (textParts) {
              textParts.forEach(part => {
                if (part.text) {
                  processFormattingOrInsert(part.text);
                  textInserted = true;
                }
              });
            }

            // 2. Fallback: inputAudioTranscription (if model response format fluctuates)
            // @ts-ignore
            const inputTranscription = message.serverContent?.inputAudioTranscription;
            if (inputTranscription?.text && inputTranscription.final && !textInserted) {
              console.log("Fallback input audio transcription used:", inputTranscription.text);
              const lowerText = inputTranscription.text.toLowerCase().trim();
              
              // Process standard key match if model didn't format
              let processedText = inputTranscription.text;
              let foundCommand = false;
              
              for (const [cue, action] of Object.entries(commands)) {
                if (lowerText === cue) {
                  processedText = action;
                  foundCommand = true;
                  break;
                }
              }
              
              if (foundCommand) {
                insertAtCursor(processedText);
              } else {
                processFormattingOrInsert(processedText + " ");
              }
            }
          },
          onclose: (event) => {
            console.log("Gemini session closed:", event);
            stopStreaming();
          },
          onerror: (err) => {
            console.error("Gemini Live API error event:", err);
            setStatus("error");
            stopStreaming();
          }
        },
        config: {
          responseModalities: [Modality.AUDIO],
          systemInstruction,
          // @ts-ignore
          inputAudioTranscription: { enabled: true },
        },
      });
      sessionRef.current = sessionPromise;
    } catch (error) {
      console.error("Failed to connect to Live Dictation API:", error);
      setStatus("error");
    }
  };

  const setupAudio = async (session: any) => {
    try {
      const stream = await navigator.mediaDevices.getUserMedia({ audio: true });
      streamRef.current = stream;
      
      const audioContext = new AudioContext({ sampleRate: 16000 });
      audioContextRef.current = audioContext;
      
      if (audioContext.state === 'suspended') {
        await audioContext.resume();
      }

      const source = audioContext.createMediaStreamSource(stream);
      const processor = audioContext.createScriptProcessor(4096, 1, 1);
      processorRef.current = processor;

      processor.onaudioprocess = (e) => {
        if (!session || statusRef.current !== "recording") return;
        const inputData = e.inputBuffer.getChannelData(0);
        const pcm16 = float32ToInt16(inputData);
        session.sendRealtimeInput({
          audio: {
            data: base64Encode(pcm16),
            mimeType: "audio/pcm;rate=16000"
          }
        });
      };

      source.connect(processor);
      processor.connect(audioContext.destination);
    } catch (err) {
      console.error("Audio device initialization error:", err);
      setStatus("error");
      stopStreaming();
    }
  };

  const stopStreaming = () => {
    if (sessionRef.current) {
      sessionRef.current.then((s: any) => {
        try { s.close(); } catch (e) {}
      });
      sessionRef.current = null;
    }
    if (processorRef.current) {
      processorRef.current.disconnect();
      processorRef.current = null;
    }
    if (audioContextRef.current) {
      audioContextRef.current.close().catch(() => {});
      audioContextRef.current = null;
    }
    if (streamRef.current) {
      streamRef.current.getTracks().forEach(t => t.stop());
      streamRef.current = null;
    }
    setIsRecording(false);
    if (statusRef.current === "recording" || statusRef.current === "connecting") {
      setStatus("idle");
    }
  };

  const handleSave = () => {
    try {
      localStorage.setItem(EDITOR_CONTENT_KEY, editorContent);
      setLastSaved(new Date());
      setTimeout(() => setLastSaved(null), 2000);
    } catch (e) {
      console.error("Save error:", e);
    }
  };

  const handleExportDocx = async () => {
    // Strip HTML and export paragraphs clean
    const rawText = editorContent.replace(/<[^>]+>/g, '\n').replace(/\n\n+/g, '\n');
    const lines = rawText.split('\n').filter(line => line.trim());
    
    const doc = new Document({
      sections: [{
        children: lines.map(line => new Paragraph({
          children: [new TextRun({ text: line, size: 24, font: "Georgia" })]
        })),
      }],
    });
    
    const blob = await Packer.toBlob(doc);
    saveAs(blob, `Gemini_Dictation_${new Date().toISOString().slice(0, 10)}.docx`);
  };

  // Command Customization Methods
  const handleAddCommand = () => {
    const cue = newTrigger.trim().toLowerCase();
    if (!cue) {
      setCommandError("Trigger verbal cue cannot be empty.");
      return;
    }
    if (commands[cue]) {
      setCommandError(`"${cue}" is already a configured command trigger.`);
      return;
    }
    
    setCommands(prev => ({
      ...prev,
      [cue]: newResult
    }));
    
    setNewTrigger("");
    setCommandError("");
  };

  const handleEditCommandKey = (oldCue: string, newCue: string) => {
    const cleanOld = oldCue.trim().toLowerCase();
    const cleanNew = newCue.trim().toLowerCase();
    
    if (!cleanNew) return;
    if (cleanNew === cleanOld) return;
    
    // Prevent overriding another command by accident
    if (commands[cleanNew] && cleanNew !== cleanOld) {
      alert(`The verbal trigger "${cleanNew}" is already assigned to "${commands[cleanNew]}".`);
      return;
    }
    
    const value = commands[cleanOld];
    const updated = { ...commands };
    delete updated[cleanOld];
    updated[cleanNew] = value;
    
    setCommands(updated);
  };

  const handleEditCommandValue = (cue: string, newValue: string) => {
    setCommands(prev => ({
      ...prev,
      [cue]: newValue
    }));
  };

  const handleDeleteCommand = (cue: string) => {
    const updated = { ...commands };
    delete updated[cue];
    setCommands(updated);
  };

  const handleResetDefaults = () => {
    if (confirm("Reset punctuation and formatting commands back to default?")) {
      setCommands(DEFAULT_COMMANDS);
      setSearchQuery("");
      setCommandError("");
    }
  };

  // Filter commands by search query
  const filteredCommands = Object.entries(commands).filter(([key, value]) => {
    const query = searchQuery.trim().toLowerCase();
    if (!query) return true;
    return key.includes(query) || (value as string).includes(query);
  });

  return (
    <div className="flex flex-col h-screen bg-bg-surface overflow-hidden text-primary font-sans antialiased">
      {/* Upper geometric header */}
      <header className="h-16 flex items-center justify-between px-8 bg-white border-b border-gray-200 shrink-0">
        <div className="flex items-center gap-6">
          <div className="flex items-center gap-2">
            <div className="w-8 h-8 bg-accent-blue rounded-lg flex items-center justify-center text-white font-bold tracking-wider">G</div>
            <span className="font-semibold text-lg tracking-tight text-gray-900">Gemini Scribe</span>
          </div>
          <div className="h-6 w-px bg-gray-200 mx-1" />
          <div className="flex items-center gap-2 text-sm font-medium text-gray-500">
            <span className={`w-2.5 h-2.5 rounded-full ${
              status === 'recording' ? 'bg-accent-red animate-pulse' : 
              status === 'connecting' ? 'bg-amber-400 animate-bounce' : 'bg-accent-green'
            }`} />
            <span className="capitalize font-medium">
              {status === 'recording' ? 'Recording live' : status === 'connecting' ? 'Connecting to Gemini...' : 'Ready to record'}
            </span>
          </div>
        </div>

        <div className="flex items-center gap-3">
          <button 
            onClick={isRecording ? stopStreaming : startStreaming}
            id="mic-toggle-btn"
            className={`flex items-center gap-2.5 px-6 py-2 rounded-full border text-sm font-semibold tracking-wide transition-all duration-200 shadow-sm
              ${isRecording 
                ? 'bg-accent-red text-white border-accent-red hover:bg-red-700 hover:shadow' 
                : 'bg-red-50 text-accent-red border-red-100 hover:bg-red-100 hover:border-red-200'}`}
          >
            {isRecording ? <MicOff size={16} /> : <Mic size={16} />}
            <span>{isRecording ? 'Stop Dictation' : 'Start Dictation'}</span>
          </button>
          
          <div className="h-6 w-px bg-gray-200 mx-1" />
          
          <ToolbarButton 
            id="save-btn"
            icon={<Save size={18} />} 
            label={lastSaved ? "Saved!" : "Save Draft"} 
            onClick={handleSave} 
            active={!!lastSaved} 
          />
          <ToolbarButton 
            id="export-btn"
            icon={<Download size={18} />} 
            label="Export DOCX" 
            onClick={handleExportDocx} 
          />
          <ToolbarButton 
            id="settings-btn"
            icon={<Settings size={18} />} 
            label="Command Triggers" 
            onClick={() => setShowSettings(true)} 
          />
          <ToolbarButton 
            id="help-btn"
            icon={<Info size={18} />} 
            label="Voice Dictionary" 
            onClick={() => setShowHelp(true)} 
          />
          <ToolbarButton 
            id="clear-btn"
            icon={<Trash2 size={18} />} 
            label="Clear Canvas" 
            onClick={() => {
              if (confirm("Are you sure you want to clear your document canvas?")) {
                setEditorContent("");
                localStorage.removeItem(EDITOR_CONTENT_KEY);
              }
            }} 
          />
        </div>
      </header>

      {/* Frame / Sidebar and content structure */}
      <main className="flex-1 flex overflow-hidden">
        {/* Commands Side Panel */}
        <aside className="w-80 border-r border-gray-200 bg-white flex flex-col shrink-0 overflow-hidden">
          <div className="p-6 border-b border-gray-100 shrink-0 bg-gray-50/50">
            <h2 className="text-xs font-bold text-gray-400 uppercase tracking-widest mb-1.5">Voice Dictation</h2>
            <p className="text-xs text-gray-500 leading-relaxed">
              Speak into your microphone. Say triggers below to apply punctuation or paragraph changes automatically.
            </p>
          </div>

          <div className="p-6 flex-1 overflow-y-auto space-y-6">
            <div className="space-y-3">
              <div className="flex items-center justify-between">
                <span className="text-[10px] font-bold text-gray-400 uppercase tracking-wider">Common Triggers</span>
                <button 
                  onClick={() => setShowSettings(true)}
                  className="text-[10px] text-accent-blue font-semibold hover:underline"
                >
                  Edit / Add
                </button>
              </div>
              <div className="grid grid-cols-2 gap-2">
                {Object.entries(commands).slice(0, 6).map(([cmd, symbol]) => (
                  <div key={cmd} className="bg-gray-50 p-2.5 rounded border border-gray-100 flex flex-col justify-between hover:border-gray-200 transition-colors">
                    <span className="text-[10px] text-gray-400 capitalize truncate font-mono">{cmd}</span>
                    <span className="text-sm font-bold text-gray-700 mt-1 font-mono">
                      {symbol === "\n" ? "↵ Line" : symbol === "\n\n" ? "↵↵ Parag" : symbol}
                    </span>
                  </div>
                ))}
              </div>
            </div>

            <div className="space-y-3">
              <span className="text-[10px] font-bold text-gray-400 uppercase tracking-wider block">Formatting Cues</span>
              <div className="space-y-2">
                <div className="flex justify-between items-center p-2.5 bg-gray-50 rounded border border-gray-100 hover:border-gray-200 transition-colors">
                  <span className="text-xs text-gray-600 font-semibold uppercase tracking-tight">New Line</span>
                  <span className="text-xs font-semibold px-2 py-0.5 bg-white border rounded font-mono text-gray-500">↵</span>
                </div>
                <div className="flex justify-between items-center p-2.5 bg-gray-50 rounded border border-gray-100 hover:border-gray-200 transition-colors">
                  <span className="text-xs text-gray-600 font-semibold uppercase tracking-tight">New Paragraph</span>
                  <span className="text-xs font-semibold px-2 py-0.5 bg-white border rounded font-mono text-gray-500">↵↵</span>
                </div>
              </div>
            </div>

            <div className="space-y-3">
              <span className="text-[10px] font-bold text-gray-400 uppercase tracking-wider block">Voice Formatting Commands</span>
              <p className="text-[11px] text-gray-500 leading-relaxed mb-2">
                Say these words standalone to format active selections or style subsequent dictation inputs:
              </p>
              <div className="space-y-1.5">
                <div className="flex justify-between items-center p-2 rounded-lg border border-gray-100 bg-gray-50/50 hover:bg-gray-50 transition-colors">
                  <span className="text-xs text-gray-700 flex items-center gap-1.5">
                    <span className="w-1.5 h-1.5 rounded-full bg-accent-blue" />
                    Say <span className="font-mono text-gray-950 bg-gray-100 px-1 py-0.5 rounded text-[11px] font-bold">"bold"</span>
                  </span>
                  <button 
                    onClick={() => applyFormattingCommand("bold")}
                    className={`flex items-center gap-1 text-[11px] font-bold px-2.5 py-1 rounded transition-colors ${isBold ? 'bg-accent-blue text-white font-semibold' : 'bg-gray-100 text-gray-600 hover:bg-gray-200'}`}
                  >
                    <Bold size={11} />
                    <span>{isBold ? "Active" : "Toggle"}</span>
                  </button>
                </div>

                <div className="flex justify-between items-center p-2 rounded-lg border border-gray-100 bg-gray-50/50 hover:bg-gray-50 transition-colors">
                  <span className="text-xs text-gray-700 flex items-center gap-1.5">
                    <span className="w-1.5 h-1.5 rounded-full bg-accent-blue" />
                    Say <span className="font-mono text-gray-950 bg-gray-100 px-1 py-0.5 rounded text-[11px] font-bold">"italics"</span>
                  </span>
                  <button 
                    onClick={() => applyFormattingCommand("italics")}
                    className={`flex items-center gap-1 text-[11px] font-bold px-2.5 py-1 rounded transition-colors ${isItalic ? 'bg-accent-blue text-white font-semibold' : 'bg-gray-100 text-gray-600 hover:bg-gray-200'}`}
                  >
                    <Italic size={11} />
                    <span>{isItalic ? "Active" : "Toggle"}</span>
                  </button>
                </div>

                <div className="flex justify-between items-center p-2 rounded-lg border border-gray-100 bg-gray-50/50 hover:bg-gray-50 transition-colors">
                  <span className="text-xs text-gray-700 flex items-center gap-1.5">
                    <span className="w-1.5 h-1.5 rounded-full bg-accent-blue" />
                    Say <span className="font-mono text-gray-950 bg-gray-100 px-1 py-0.5 rounded text-[11px] font-bold">"underline"</span>
                  </span>
                  <button 
                    onClick={() => applyFormattingCommand("underline")}
                    className={`flex items-center gap-1 text-[11px] font-bold px-2.5 py-1 rounded transition-colors ${isUnderline ? 'bg-accent-blue text-white font-semibold' : 'bg-gray-100 text-gray-600 hover:bg-gray-200'}`}
                  >
                    <Underline size={11} />
                    <span>{isUnderline ? "Active" : "Toggle"}</span>
                  </button>
                </div>

                <div className="flex justify-between items-center p-2 rounded-lg border border-gray-100 bg-gray-50/50 hover:bg-gray-50 transition-colors">
                  <span className="text-xs text-gray-700 flex items-center gap-1.5">
                    <span className="w-1.5 h-1.5 rounded-full bg-accent-blue" />
                    Say <span className="font-mono text-gray-950 bg-gray-100 px-1.5 py-0.5 rounded text-[10px] font-bold">"heading one"</span>
                  </span>
                  <button 
                    onClick={() => applyFormattingCommand("heading")}
                    className={`flex items-center gap-1 text-[11px] font-bold px-2.5 py-1 rounded transition-colors ${isHeader ? 'bg-accent-blue text-white font-semibold' : 'bg-gray-100 text-gray-600 hover:bg-gray-200'}`}
                  >
                    <Heading1 size={11} />
                    <span>{isHeader ? "Active" : "Toggle"}</span>
                  </button>
                </div>

                <div className="flex justify-between items-center p-2 rounded-lg border border-gray-100 bg-gray-50/50 hover:bg-gray-50 transition-colors">
                  <span className="text-xs text-gray-700 flex items-center gap-1.5">
                    <span className="w-1.5 h-1.5 rounded-full bg-gray-400" />
                    Say <span className="font-mono text-gray-950 bg-gray-100 px-1 py-0.5 rounded text-[11px] font-bold">"regular"</span>
                  </span>
                  <button 
                    onClick={() => applyFormattingCommand("regular")}
                    className="flex items-center gap-1 text-[11px] font-bold px-2.5 py-1 rounded bg-gray-100 text-[#4B5563] hover:bg-gray-200 transition-colors"
                  >
                    Clear Styles
                  </button>
                </div>
              </div>
            </div>

            <div className="p-4 rounded-xl border border-blue-50 bg-blue-50/30 space-y-1.5">
              <div className="flex items-center gap-1.5 text-blue-900 font-bold text-xs">
                <Sparkles size={14} className="text-accent-blue" />
                <span>Autosave Engaged</span>
              </div>
              <p className="text-[11px] text-blue-700 leading-relaxed">
                Your draft is securely stored in your local browser storage. You can safely close or refresh your browser.
              </p>
            </div>
          </div>
        </aside>

        {/* Text canvas editor area */}
        <section className="flex-1 bg-[#F3F4F6] p-10 flex justify-center overflow-y-auto">
          <div className="w-full max-w-4xl bg-white shadow-xl rounded-sm flex flex-col border border-gray-200 h-fit min-h-full">
            <ReactQuill
              // @ts-ignore
              ref={(el) => { (quillRef as any).current = el; }}
              theme="snow"
              value={editorContent}
              onChange={setEditorContent}
              placeholder="Press 'Start Dictation' above and begin speaking to transcribe and format text with your real-time verbal punctuation commands..."
              modules={{
                toolbar: [
                  [{ header: [1, 2, false] }],
                  ['bold', 'italic', 'underline', 'strike'],
                  [{ list: 'ordered' }, { list: 'bullet' }],
                  ['clean']
                ],
              }}
              className="flex-1 flex flex-col"
            />
          </div>
        </section>
      </main>

      {/* Aesthetic Footer */}
      <footer className="h-10 bg-white border-t border-gray-200 flex items-center justify-between px-8 text-[10px] font-bold text-gray-400 uppercase tracking-widest shrink-0">
        <div className="flex gap-4">
          <div>Workspace State: <span className="text-accent-green font-mono">Synchronized</span></div>
          <div>API Connection: <span className="text-accent-blue font-mono">Gemini-3.1 Live Ready</span></div>
        </div>
        <div className="flex gap-6">
          <span>Storage: {((editorContent.length * 2) / 1024).toFixed(2)} KB Draft</span>
          <span>Last Saved: {lastSaved ? lastSaved.toLocaleTimeString() : "Auto"}</span>
          <button onClick={() => setShowSettings(true)} className="hover:text-amber-500 transition-colors uppercase">Configs</button>
        </div>
      </footer>

      {/* Embedded Quill Styles overrides for Geometric Minimal look */}
      <style>{`
        .ql-container.ql-snow { border: none !important; flex: 1; display: flex; flex-direction: column; }
        .ql-toolbar.ql-snow { 
          border: none !important; 
          border-b: 1px solid #F1F5F9 !important;
          padding: 0.75rem 1.5rem !important;
          background: #F8FAFC;
        }
        .ql-editor { 
          flex: 1;
          padding: 3rem !important;
          font-family: ui-serif, Georgia, Cambria, "Times New Roman", Times, serif;
          font-size: 1.125rem;
          line-height: 1.85;
          color: #1F2937;
          min-height: 65vh;
        }
        .ql-editor.ql-blank::before { left: 3rem !important; font-style: italic; opacity: 0.4; color: #9CA3AF; }
        .ql-snow .ql-stroke { stroke: #6B7280; }
        .ql-snow .ql-fill { fill: #6B7280; }
        .ql-snow.ql-toolbar button:hover .ql-stroke, .ql-snow .ql-toolbar button:hover .ql-stroke { stroke: #2563EB; }
        .custom-scrollbar::-webkit-scrollbar { width: 4px; }
        .custom-scrollbar::-webkit-scrollbar-track { background: transparent; }
        .custom-scrollbar::-webkit-scrollbar-thumb { background: #D1D5DB; border-radius: 10px; }
      `}</style>

      {/* Main Settings & Command Customization Modal */}
      <Modal isOpen={showSettings} onClose={() => { setShowSettings(false); setCommandError(""); }} title="Configure Command Triggers">
        <div className="space-y-5">
          <p className="text-xs text-gray-500 leading-relaxed -mt-2">
            Change custom voice triggers below. When Gemini detects these words, they will immediately be substituted with the configured format symbols.
          </p>

          <div className="flex items-center gap-2 bg-gray-50 border border-gray-200 rounded-lg px-3 py-1.5">
            <Search size={14} className="text-gray-400" />
            <input 
              type="text"
              placeholder="Search current verbal triggers..."
              className="bg-transparent border-none text-xs w-full focus:outline-none focus:ring-0 text-gray-700"
              value={searchQuery}
              onChange={(e) => setSearchQuery(e.target.value)}
            />
            {searchQuery && (
              <button onClick={() => setSearchQuery("")} className="text-gray-400 hover:text-gray-600">
                <X size={14} />
              </button>
            )}
          </div>

          <div className="space-y-2">
            <div className="flex items-center justify-between">
              <h3 className="text-[10px] font-bold uppercase tracking-wider text-gray-400">Commands List</h3>
              <span className="text-[10px] text-gray-400 font-medium">{filteredCommands.length} triggers</span>
            </div>
            
            <div className="space-y-2 md:max-h-[220px] max-h-[180px] overflow-y-auto pr-1.5 custom-scrollbar border border-gray-100 rounded-lg p-2.5 bg-gray-50/50">
              {filteredCommands.length === 0 ? (
                <div className="text-center py-6 text-xs text-gray-400">
                  No matching voice commands found.
                </div>
              ) : (
                filteredCommands.map(([key, value]) => (
                  <div key={key} className="flex items-center gap-2 bg-white p-2 rounded-lg border border-gray-100 shadow-sm relative group">
                    <div className="flex-1 min-w-0">
                      <input 
                        className="w-full bg-transparent border-0 focus:border-b focus:border-accent-blue focus:ring-0 text-xs font-mono font-medium text-gray-700 focus:outline-none p-0.5"
                        value={key}
                        title="Click to edit verbal trigger in-place"
                        onChange={(e) => handleEditCommandKey(key, e.target.value)}
                      />
                    </div>
                    <div className="text-gray-400 text-[10px] select-none">→</div>
                    
                    <select
                      className="bg-gray-50 border border-gray-200 rounded px-1.5 py-0.5 text-xs font-mono font-bold text-gray-700 focus:outline-none focus:ring-1 focus:ring-accent-blue"
                      value={value}
                      onChange={(e) => handleEditCommandValue(key, e.target.value)}
                    >
                      <option value=".">.</option>
                      <option value=",">,</option>
                      <option value="?">?</option>
                      <option value="!">!</option>
                      <option value=":">:</option>
                      <option value=";">;</option>
                      <option value="\n">New Line</option>
                      <option value="\n\n">Paragraph</option>
                      <option value={'"'}>&quot;</option>
                      <option value="(">(</option>
                      <option value=")">)</option>
                      <option value="-">-</option>
                    </select>

                    <button 
                      onClick={() => handleDeleteCommand(key)}
                      title="Delete trigger"
                      className="p-1 text-gray-300 hover:text-accent-red hover:bg-red-50 rounded transition-colors shrink-0"
                    >
                      <Trash2 size={13} />
                    </button>
                  </div>
                ))
              )}
            </div>
          </div>

          {/* Add triggers form */}
          <div className="pt-2.5 border-t border-gray-100 space-y-2">
            <h4 className="text-[10px] font-bold uppercase tracking-wider text-gray-400">Add Custom Voice Trigger</h4>
            <div className="flex gap-2">
              <input 
                id="new-trigger-input"
                placeholder="Verbal trigger (e.g. 'indent')"
                className="flex-1 bg-white border border-gray-200 rounded-lg px-3 py-1.5 text-xs text-gray-700 focus:outline-none focus:ring-1 focus:ring-accent-blue"
                value={newTrigger}
                onChange={(e) => {
                  setNewTrigger(e.target.value);
                  setCommandError("");
                }}
                onKeyDown={(e) => {
                  if (e.key === 'Enter') handleAddCommand();
                }}
              />
              <select 
                id="new-result-select"
                className="w-24 bg-white border border-gray-200 rounded-lg px-2 py-1.5 text-xs font-semibold focus:outline-none focus:ring-1 focus:ring-accent-blue"
                value={newResult}
                onChange={(e) => setNewResult(e.target.value)}
              >
                <option value=".">. (Period)</option>
                <option value=",">, (Comma)</option>
                <option value="?">? (Quest)</option>
                <option value="!">! (Excl)</option>
                <option value=":">: (Colon)</option>
                <option value=";">; (Semicolon)</option>
                <option value="\n">↵ (Line)</option>
                <option value="\n\n">↵↵ (Parag)</option>
                <option value={'"'}>&quot; (Quote)</option>
                <option value="(">( (Paren)</option>
                <option value=")">) (Paren)</option>
                <option value="-">- (Dash)</option>
              </select>
              <button 
                id="add-trigger-btn"
                onClick={handleAddCommand}
                disabled={!newTrigger.trim()}
                className="bg-accent-blue text-white px-3 py-1.5 rounded-lg font-semibold hover:bg-blue-600 transition-colors flex items-center justify-center disabled:opacity-50 disabled:cursor-not-allowed"
              >
                <Plus size={15} />
              </button>
            </div>
            {commandError && (
              <p className="text-[11px] text-accent-red font-medium" id="command-error-msg">{commandError}</p>
            )}
          </div>

          <div className="flex gap-3 pt-2">
            <button 
              id="reset-defaults-btn"
              onClick={handleResetDefaults} 
              className="flex-1 py-2 border border-gray-200 text-gray-500 text-[10px] font-bold uppercase tracking-wider rounded-lg hover:bg-gray-50 transition-colors flex items-center justify-center gap-1.5"
            >
              <RotateCcw size={12} />
              <span>Reset to Defaults</span>
            </button>
            <button 
              id="close-settings-btn"
              onClick={() => { setShowSettings(false); setCommandError(""); }}
              className="flex-1 py-2 bg-gray-900 text-white text-[10px] font-bold uppercase tracking-wider rounded-lg hover:bg-black transition-colors"
            >
              Done Configure
            </button>
          </div>
        </div>
      </Modal>

      {/* Voice Dictionary/Help modal */}
      <Modal isOpen={showHelp} onClose={() => setShowHelp(false)} title="Punctuation Dictionary & Verbal Guidelines">
        <div className="space-y-4">
          <p className="text-xs text-gray-500 leading-relaxed -mt-2">
            Speak natural conversations clearly. Pause briefly before and after trigger words to achieve high accuracy formatting.
          </p>

          <div className="grid grid-cols-2 gap-2.5 max-h-[300px] overflow-y-auto pr-1.5 custom-scrollbar">
            {Object.entries(commands).map(([cmd, res]) => (
              <div key={cmd} className="flex justify-between items-center p-2.5 bg-gray-50 rounded-lg border border-gray-100">
                <span className="text-xs font-mono text-gray-600 font-medium">"{cmd}"</span>
                <span className="text-xs font-bold px-2.5 py-1 bg-white border rounded shadow-sm text-gray-800 font-mono">
                  {res === "\n" ? "New Line" : res === "\n\n" ? "New Paragraph" : res}
                </span>
              </div>
            ))}
          </div>

          <div className="p-3 bg-blue-50/50 border-l-4 border-accent-blue rounded text-xs text-blue-700 space-y-1">
            <h4 className="font-bold uppercase tracking-wider text-[10px]">Real-time Pro-tip</h4>
            <p className="leading-relaxed">
              If a punctuation fails to render, check that the trigger matches your active command settings under **Command Triggers** configuration.
            </p>
          </div>

          <button 
            onClick={() => setShowHelp(false)} 
            className="w-full py-2 bg-gray-900 text-white text-[10px] font-bold uppercase tracking-wider rounded-lg hover:bg-black transition-colors"
          >
            Dismiss Dictionary
          </button>
        </div>
      </Modal>
    </div>
  );
}

interface ToolbarButtonProps {
  id?: string;
  icon: React.ReactNode;
  label: string;
  onClick: () => void;
  active?: boolean;
}

function ToolbarButton({ id, icon, label, onClick, active }: ToolbarButtonProps) {
  return (
    <button 
      id={id}
      onClick={onClick}
      className={`p-2 rounded-lg transition-all duration-150 relative group
        ${active ? 'bg-blue-50 text-accent-blue border border-blue-100' : 'text-gray-400 hover:bg-gray-100 hover:text-gray-700'}`}
      title={label}
    >
      {icon}
      <span className="absolute -bottom-8 left-1/2 -translate-x-1/2 bg-gray-800 text-white text-[9px] uppercase px-2 py-1 rounded opacity-0 group-hover:opacity-100 transition-opacity pointer-events-none whitespace-nowrap z-50 tracking-wide font-semibold shadow-sm">
        {label}
      </span>
    </button>
  );
}

interface ModalProps {
  isOpen: boolean;
  onClose: () => void;
  title: string;
  children: React.ReactNode;
}

function Modal({ isOpen, onClose, title, children }: ModalProps) {
  return (
    <AnimatePresence>
      {isOpen && (
        <div className="fixed inset-0 z-[100] flex items-center justify-center">
          {/* Overlay with subtle blur */}
          <motion.div 
            initial={{ opacity: 0 }} 
            animate={{ opacity: 1 }} 
            exit={{ opacity: 0 }} 
            onClick={onClose} 
            className="absolute inset-0 bg-gray-900/40 backdrop-blur-sm" 
          />
          
          {/* Geometric card content container */}
          <motion.div 
            initial={{ opacity: 0, scale: 0.96, y: 12 }} 
            animate={{ opacity: 1, scale: 1, y: 0 }} 
            exit={{ opacity: 0, scale: 0.96, y: 12 }} 
            transition={{ type: "spring", duration: 0.25 }}
            className="relative w-full max-w-md bg-white shadow-2xl p-7 rounded-xl border border-gray-100 overflow-hidden z-10"
          >
            <div className="flex justify-between items-center mb-5 pb-2.5 border-b border-gray-100">
              <h2 className="text-sm font-bold uppercase tracking-widest text-gray-400 flex items-center gap-2">
                <Command size={14} className="text-accent-blue" />
                <span>{title}</span>
              </h2>
              <button 
                onClick={onClose} 
                className="text-gray-300 hover:text-gray-500 rounded p-1 hover:bg-gray-50 transition-colors"
              >
                <X size={16} />
              </button>
            </div>
            {children}
          </motion.div>
        </div>
      )}
    </AnimatePresence>
  );
}
