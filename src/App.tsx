import { useState, useCallback, useRef } from "react";
import { parseDocx, type ParsedDocx, type DocxComment } from "./docxParser";
import {
  convertToMarkdown,
  getDocumentStats,
  defaultOptions,
  type ConversionOptions,
  type DocumentStats,
} from "./markdownConverter";

// ─── Icons ───────────────────────────────────────────────────────────────────

function UploadIcon() {
  return (
    <svg className="w-16 h-16 text-blue-400" fill="none" viewBox="0 0 24 24" stroke="currentColor" strokeWidth={1.5}>
      <path strokeLinecap="round" strokeLinejoin="round" d="M19.5 14.25v-2.625a3.375 3.375 0 00-3.375-3.375h-1.5A1.125 1.125 0 0113.5 7.125v-1.5a3.375 3.375 0 00-3.375-3.375H8.25m6.75 12l-3-3m0 0l-3 3m3-3v6m-1.5-15H5.625c-.621 0-1.125.504-1.125 1.125v17.25c0 .621.504 1.125 1.125 1.125h12.75c.621 0 1.125-.504 1.125-1.125V11.25a9 9 0 00-9-9z" />
    </svg>
  );
}

function FileIcon() {
  return (
    <svg className="w-5 h-5" fill="none" viewBox="0 0 24 24" stroke="currentColor" strokeWidth={2}>
      <path strokeLinecap="round" strokeLinejoin="round" d="M19.5 14.25v-2.625a3.375 3.375 0 00-3.375-3.375h-1.5A1.125 1.125 0 0113.5 7.125v-1.5a3.375 3.375 0 00-3.375-3.375H8.25m2.25 0H5.625c-.621 0-1.125.504-1.125 1.125v17.25c0 .621.504 1.125 1.125 1.125h12.75c.621 0 1.125-.504 1.125-1.125V11.25a9 9 0 00-9-9z" />
    </svg>
  );
}

function CommentIcon() {
  return (
    <svg className="w-5 h-5" fill="none" viewBox="0 0 24 24" stroke="currentColor" strokeWidth={2}>
      <path strokeLinecap="round" strokeLinejoin="round" d="M7.5 8.25h9m-9 3H12m-9.75 1.51c0 1.6 1.123 2.994 2.707 3.227 1.087.16 2.185.283 3.293.369V21l4.076-4.076a1.526 1.526 0 011.037-.443 48.282 48.282 0 005.68-.494c1.584-.233 2.707-1.626 2.707-3.228V6.741c0-1.602-1.123-2.995-2.707-3.228A48.394 48.394 0 0012 3c-2.392 0-4.744.175-7.043.513C3.373 3.746 2.25 5.14 2.25 6.741v6.018z" />
    </svg>
  );
}

function DownloadIcon() {
  return (
    <svg className="w-5 h-5" fill="none" viewBox="0 0 24 24" stroke="currentColor" strokeWidth={2}>
      <path strokeLinecap="round" strokeLinejoin="round" d="M3 16.5v2.25A2.25 2.25 0 005.25 21h13.5A2.25 2.25 0 0021 18.75V16.5M16.5 12L12 16.5m0 0L7.5 12m4.5 4.5V3" />
    </svg>
  );
}

function CopyIcon() {
  return (
    <svg className="w-5 h-5" fill="none" viewBox="0 0 24 24" stroke="currentColor" strokeWidth={2}>
      <path strokeLinecap="round" strokeLinejoin="round" d="M15.666 3.888A2.25 2.25 0 0013.5 2.25h-3c-1.03 0-1.9.693-2.166 1.638m7.332 0c.055.194.084.4.084.612v0a.75.75 0 01-.75.75H9.75a.75.75 0 01-.75-.75v0c0-.212.03-.418.084-.612m7.332 0c.646.049 1.288.11 1.927.184 1.1.128 1.907 1.077 1.907 2.185V19.5a2.25 2.25 0 01-2.25 2.25H6.75A2.25 2.25 0 014.5 19.5V6.257c0-1.108.806-2.057 1.907-2.185a48.208 48.208 0 011.927-.184" />
    </svg>
  );
}

function GearIcon() {
  return (
    <svg className="w-5 h-5" fill="none" viewBox="0 0 24 24" stroke="currentColor" strokeWidth={2}>
      <path strokeLinecap="round" strokeLinejoin="round" d="M9.594 3.94c.09-.542.56-.94 1.11-.94h2.593c.55 0 1.02.398 1.11.94l.213 1.281c.063.374.313.686.645.87.074.04.147.083.22.127.324.196.72.257 1.075.124l1.217-.456a1.125 1.125 0 011.37.49l1.296 2.247a1.125 1.125 0 01-.26 1.431l-1.003.827c-.293.24-.438.613-.431.992a6.759 6.759 0 010 .255c-.007.378.138.75.43.99l1.005.828c.424.35.534.954.26 1.43l-1.298 2.247a1.125 1.125 0 01-1.369.491l-1.217-.456c-.355-.133-.75-.072-1.076.124a6.57 6.57 0 01-.22.128c-.331.183-.581.495-.644.869l-.213 1.28c-.09.543-.56.941-1.11.941h-2.594c-.55 0-1.02-.398-1.11-.94l-.213-1.281c-.062-.374-.312-.686-.644-.87a6.52 6.52 0 01-.22-.127c-.325-.196-.72-.257-1.076-.124l-1.217.456a1.125 1.125 0 01-1.369-.49l-1.297-2.247a1.125 1.125 0 01.26-1.431l1.004-.827c.292-.24.437-.613.43-.992a6.932 6.932 0 010-.255c.007-.378-.138-.75-.43-.99l-1.004-.828a1.125 1.125 0 01-.26-1.43l1.297-2.247a1.125 1.125 0 011.37-.491l1.216.456c.356.133.751.072 1.076-.124.072-.044.146-.087.22-.128.332-.183.582-.495.644-.869l.214-1.281z" />
      <path strokeLinecap="round" strokeLinejoin="round" d="M15 12a3 3 0 11-6 0 3 3 0 016 0z" />
    </svg>
  );
}

function CheckIcon() {
  return (
    <svg className="w-5 h-5" fill="none" viewBox="0 0 24 24" stroke="currentColor" strokeWidth={2}>
      <path strokeLinecap="round" strokeLinejoin="round" d="M4.5 12.75l6 6 9-13.5" />
    </svg>
  );
}

function CommentItem({ comment, idx }: { comment: DocxComment; idx: number }) {
  const [copied, setCopied] = useState(false);

  const handleCopy = async () => {
    try {
      await navigator.clipboard.writeText(comment.text);
      setCopied(true);
      setTimeout(() => setCopied(false), 2000);
    } catch {
      const textarea = document.createElement("textarea");
      textarea.value = comment.text;
      document.body.appendChild(textarea);
      textarea.select();
      document.execCommand("copy");
      document.body.removeChild(textarea);
      setCopied(true);
      setTimeout(() => setCopied(false), 2000);
    }
  };

  return (
    <div className="bg-slate-700/40 border border-slate-600/50 rounded-xl p-4 hover:bg-slate-700/60 transition-colors group">
      <div className="flex items-start justify-between gap-3">
        <div className="flex items-center gap-2 mb-2">
          <span className="w-7 h-7 bg-blue-500/30 text-blue-300 rounded-full flex items-center justify-center text-xs font-bold">
            {idx + 1}
          </span>
          <div>
            <span className="font-medium text-sm">{comment.author}</span>
            {comment.date && (
              <span className="text-xs text-slate-500 ml-2">
                {new Date(comment.date).toLocaleDateString("es-ES", {
                  year: "numeric",
                  month: "short",
                  day: "numeric",
                })}
              </span>
            )}
          </div>
        </div>
        <div className="flex items-center gap-2">
          <button
            onClick={handleCopy}
            className="opacity-0 group-hover:opacity-100 transition-opacity flex items-center gap-1.5 px-2 py-1 text-xs bg-slate-600/50 hover:bg-slate-500/70 text-slate-300 rounded-lg"
            title="Copiar comentario"
          >
            {copied ? (
              <>
                <CheckIcon /> Copiado
              </>
            ) : (
              <>
                <CopyIcon /> Copiar
              </>
            )}
          </button>
          <span className="text-xs bg-slate-600/50 px-2 py-1 rounded-lg text-slate-400 whitespace-nowrap">
            [^{idx + 1}]
          </span>
        </div>
      </div>
      <p className="text-sm text-slate-300 ml-9">{comment.text}</p>
    </div>
  );
}

// ─── Main App ────────────────────────────────────────────────────────────────

type ActiveTab = "preview" | "markdown" | "comments";

export default function App() {
  const [parsedDoc, setParsedDoc] = useState<ParsedDocx | null>(null);
  const [markdown, setMarkdown] = useState<string>("");
  const [stats, setStats] = useState<DocumentStats | null>(null);
  const [fileName, setFileName] = useState<string>("");
  const [error, setError] = useState<string>("");
  const [loading, setLoading] = useState(false);
  const [activeTab, setActiveTab] = useState<ActiveTab>("preview");
  const [copied, setCopied] = useState(false);
  const [showSettings, setShowSettings] = useState(false);
  const [options, setOptions] = useState<ConversionOptions>({ ...defaultOptions });
  const [dragActive, setDragActive] = useState(false);

  const fileInputRef = useRef<HTMLInputElement>(null);

  const processFile = useCallback(
    async (file: File) => {
      if (
        !file.name.endsWith(".docx") &&
        file.type !==
          "application/vnd.openxmlformats-officedocument.wordprocessingml.document"
      ) {
        setError("Por favor selecciona un archivo .docx válido");
        return;
      }

      setLoading(true);
      setError("");
      setParsedDoc(null);
      setMarkdown("");
      setStats(null);

      try {
        const parsed = await parseDocx(file);
        setParsedDoc(parsed);
        setFileName(file.name);

        const md = convertToMarkdown(parsed, options);
        setMarkdown(md);

        const docStats = getDocumentStats(parsed);
        setStats(docStats);

        setActiveTab(docStats.totalComments > 0 ? "markdown" : "preview");
      } catch (err) {
        setError(
          `Error al procesar el archivo: ${err instanceof Error ? err.message : "Error desconocido"}`
        );
      } finally {
        setLoading(false);
      }
    },
    [options]
  );

  // reconvert is handled inline in option changes

  const handleFileChange = (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    if (file) processFile(file);
  };

  const handleDrop = (e: React.DragEvent) => {
    e.preventDefault();
    setDragActive(false);
    const file = e.dataTransfer.files[0];
    if (file) processFile(file);
  };

  const handleDragOver = (e: React.DragEvent) => {
    e.preventDefault();
    setDragActive(true);
  };

  const handleDragLeave = () => {
    setDragActive(false);
  };

  const downloadMarkdown = () => {
    const blob = new Blob([markdown], { type: "text/markdown;charset=utf-8" });
    const url = URL.createObjectURL(blob);
    const a = document.createElement("a");
    a.href = url;
    a.download = fileName.replace(/\.docx$/i, "") + ".md";
    a.click();
    URL.revokeObjectURL(url);
  };

  const copyToClipboard = async () => {
    try {
      await navigator.clipboard.writeText(markdown);
      setCopied(true);
      setTimeout(() => setCopied(false), 2000);
    } catch {
      // Fallback
      const textarea = document.createElement("textarea");
      textarea.value = markdown;
      document.body.appendChild(textarea);
      textarea.select();
      document.execCommand("copy");
      document.body.removeChild(textarea);
      setCopied(true);
      setTimeout(() => setCopied(false), 2000);
    }
  };

  const resetApp = () => {
    setParsedDoc(null);
    setMarkdown("");
    setStats(null);
    setFileName("");
    setError("");
    setActiveTab("preview");
    if (fileInputRef.current) fileInputRef.current.value = "";
  };

  return (
    <div className="min-h-screen bg-gradient-to-br from-slate-900 via-slate-800 to-slate-900 text-white">
      {/* Header */}
      <header className="border-b border-slate-700/50 bg-slate-900/80 backdrop-blur-sm sticky top-0 z-50">
        <div className="max-w-7xl mx-auto px-4 sm:px-6 py-4 flex items-center justify-between">
          <div className="flex items-center gap-3">
            <div className="bg-blue-500/20 p-2 rounded-xl">
              <CommentIcon />
            </div>
            <div>
              <h1 className="text-xl font-bold bg-gradient-to-r from-blue-400 to-cyan-400 bg-clip-text text-transparent">
                DOCX → Markdown
              </h1>
              <p className="text-xs text-slate-400">
                Comentarios como notas al pie
              </p>
            </div>
          </div>
          <div className="flex items-center gap-2">
            {parsedDoc && (
              <>
                <button
                  onClick={() => setShowSettings(!showSettings)}
                  className={`p-2 rounded-lg transition-colors ${showSettings ? "bg-blue-500/30 text-blue-300" : "hover:bg-slate-700 text-slate-400"}`}
                  title="Opciones"
                >
                  <GearIcon />
                </button>
                <button
                  onClick={resetApp}
                  className="px-3 py-1.5 text-sm bg-slate-700 hover:bg-slate-600 rounded-lg transition-colors"
                >
                  Nuevo archivo
                </button>
              </>
            )}
          </div>
        </div>
      </header>

      <main className="max-w-7xl mx-auto px-4 sm:px-6 py-6">
        {/* Error message */}
        {error && (
          <div className="mb-6 p-4 bg-red-500/10 border border-red-500/30 rounded-xl text-red-300 flex items-start gap-3">
            <span className="text-red-400 text-xl leading-none">⚠</span>
            <div>
              <p className="font-medium">Error</p>
              <p className="text-sm mt-1">{error}</p>
            </div>
          </div>
        )}

        {/* Upload area */}
        {!parsedDoc && !loading && (
          <div className="max-w-2xl mx-auto mt-12">
            <div
              onDrop={handleDrop}
              onDragOver={handleDragOver}
              onDragLeave={handleDragLeave}
              onClick={() => fileInputRef.current?.click()}
              className={`
                border-2 border-dashed rounded-2xl p-16 text-center cursor-pointer
                transition-all duration-300 group
                ${
                  dragActive
                    ? "border-blue-400 bg-blue-500/10 scale-[1.02]"
                    : "border-slate-600 hover:border-blue-400/50 hover:bg-slate-800/50"
                }
              `}
            >
              <div className="flex justify-center mb-6">
                <div className={`transition-transform duration-300 ${dragActive ? "scale-110 -translate-y-2" : "group-hover:scale-105"}`}>
                  <UploadIcon />
                </div>
              </div>
              <h2 className="text-2xl font-semibold mb-2">
                Arrastra tu archivo DOCX aquí
              </h2>
              <p className="text-slate-400 mb-6">
                o haz clic para seleccionar un archivo
              </p>
              <div className="inline-flex items-center gap-2 px-6 py-3 bg-blue-500/20 text-blue-300 rounded-xl text-sm font-medium">
                <FileIcon />
                Seleccionar archivo .docx
              </div>
              <input
                ref={fileInputRef}
                type="file"
                accept=".docx,application/vnd.openxmlformats-officedocument.wordprocessingml.document"
                onChange={handleFileChange}
                className="hidden"
              />
            </div>

            {/* Feature cards */}
            <div className="grid grid-cols-1 sm:grid-cols-3 gap-4 mt-10">
              <div className="bg-slate-800/50 border border-slate-700/50 rounded-xl p-5">
                <div className="text-2xl mb-3">📝</div>
                <h3 className="font-semibold mb-1">Conversión completa</h3>
                <p className="text-sm text-slate-400">
                  Convierte encabezados, listas, negritas, cursivas y más
                </p>
              </div>
              <div className="bg-slate-800/50 border border-slate-700/50 rounded-xl p-5">
                <div className="text-2xl mb-3">💬</div>
                <h3 className="font-semibold mb-1">Comentarios → Notas</h3>
                <p className="text-sm text-slate-400">
                  Cada comentario se convierte en una nota al pie con autor y fecha
                </p>
              </div>
              <div className="bg-slate-800/50 border border-slate-700/50 rounded-xl p-5">
                <div className="text-2xl mb-3">📑</div>
                <h3 className="font-semibold mb-1">Índice automático</h3>
                <p className="text-sm text-slate-400">
                  Genera un índice de contenidos basado en los encabezados
                </p>
              </div>
            </div>
          </div>
        )}

        {/* Loading */}
        {loading && (
          <div className="flex flex-col items-center justify-center py-32">
            <div className="w-12 h-12 border-4 border-blue-400/30 border-t-blue-400 rounded-full animate-spin mb-6" />
            <p className="text-slate-300 text-lg">Procesando documento...</p>
            <p className="text-slate-500 text-sm mt-1">
              Extrayendo contenido y comentarios
            </p>
          </div>
        )}

        {/* Results */}
        {parsedDoc && !loading && (
          <div className="space-y-6">
            {/* Settings panel */}
            {showSettings && (
              <div className="bg-slate-800/80 border border-slate-700/50 rounded-xl p-5 animate-in">
                <h3 className="font-semibold mb-4 flex items-center gap-2">
                  <GearIcon /> Opciones de conversión
                </h3>
                <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-4 gap-4">
                  <label className="flex items-center gap-3 cursor-pointer group">
                    <input
                      type="checkbox"
                      checked={options.includeAuthor}
                      onChange={(e) => {
                        const newOpts = { ...options, includeAuthor: e.target.checked };
                        setOptions(newOpts);
                        if (parsedDoc) setMarkdown(convertToMarkdown(parsedDoc, newOpts));
                      }}
                      className="w-4 h-4 rounded border-slate-600 bg-slate-700 text-blue-500 focus:ring-blue-500 focus:ring-offset-0 accent-blue-500"
                    />
                    <span className="text-sm text-slate-300 group-hover:text-white transition-colors">
                      Incluir autor del comentario
                    </span>
                  </label>
                  <label className="flex items-center gap-3 cursor-pointer group">
                    <input
                      type="checkbox"
                      checked={options.includeDate}
                      onChange={(e) => {
                        const newOpts = { ...options, includeDate: e.target.checked };
                        setOptions(newOpts);
                        if (parsedDoc) setMarkdown(convertToMarkdown(parsedDoc, newOpts));
                      }}
                      className="w-4 h-4 rounded border-slate-600 bg-slate-700 text-blue-500 focus:ring-blue-500 focus:ring-offset-0 accent-blue-500"
                    />
                    <span className="text-sm text-slate-300 group-hover:text-white transition-colors">
                      Incluir fecha del comentario
                    </span>
                  </label>
                  <label className="flex items-center gap-3 cursor-pointer group">
                    <input
                      type="checkbox"
                      checked={options.generateTOC}
                      onChange={(e) => {
                        const newOpts = { ...options, generateTOC: e.target.checked };
                        setOptions(newOpts);
                        if (parsedDoc) setMarkdown(convertToMarkdown(parsedDoc, newOpts));
                      }}
                      className="w-4 h-4 rounded border-slate-600 bg-slate-700 text-blue-500 focus:ring-blue-500 focus:ring-offset-0 accent-blue-500"
                    />
                    <span className="text-sm text-slate-300 group-hover:text-white transition-colors">
                      Generar índice (TOC)
                    </span>
                  </label>
                  <div className="flex items-center gap-2">
                    <label className="text-sm text-slate-400 whitespace-nowrap">Etiqueta:</label>
                    <input
                      type="text"
                      value={options.footnoteLabel}
                      onChange={(e) => {
                        const newOpts = { ...options, footnoteLabel: e.target.value };
                        setOptions(newOpts);
                        if (parsedDoc) setMarkdown(convertToMarkdown(parsedDoc, newOpts));
                      }}
                      className="flex-1 bg-slate-700 border border-slate-600 rounded-lg px-3 py-1.5 text-sm text-white focus:outline-none focus:border-blue-500 min-w-0"
                      placeholder="Comentario"
                    />
                  </div>
                </div>
              </div>
            )}

            {/* Stats cards */}
            {stats && (
              <div className="grid grid-cols-2 sm:grid-cols-4 gap-3">
                <div className="bg-slate-800/60 border border-slate-700/50 rounded-xl p-4 text-center">
                  <div className="text-3xl font-bold text-blue-400">
                    {stats.totalParagraphs}
                  </div>
                  <div className="text-xs text-slate-400 mt-1">Párrafos</div>
                </div>
                <div className="bg-slate-800/60 border border-slate-700/50 rounded-xl p-4 text-center">
                  <div className="text-3xl font-bold text-emerald-400">
                    {stats.totalHeadings}
                  </div>
                  <div className="text-xs text-slate-400 mt-1">Encabezados</div>
                </div>
                <div className="bg-slate-800/60 border border-slate-700/50 rounded-xl p-4 text-center">
                  <div className="text-3xl font-bold text-amber-400">
                    {stats.totalComments}
                  </div>
                  <div className="text-xs text-slate-400 mt-1">Comentarios</div>
                </div>
                <div className="bg-slate-800/60 border border-slate-700/50 rounded-xl p-4 text-center">
                  <div className="text-3xl font-bold text-purple-400">
                    {stats.commentAuthors.length}
                  </div>
                  <div className="text-xs text-slate-400 mt-1">Autores</div>
                </div>
              </div>
            )}

            {/* Warning if no comments */}
            {stats && stats.totalComments === 0 && (
              <div className="p-4 bg-amber-500/10 border border-amber-500/30 rounded-xl text-amber-300 flex items-start gap-3">
                <span className="text-amber-400 text-xl leading-none">ℹ</span>
                <div>
                  <p className="font-medium">Sin comentarios detectados</p>
                  <p className="text-sm mt-1 text-amber-300/70">
                    El documento no contiene comentarios. La conversión a Markdown se realizó,
                    pero no se generaron notas al pie.
                  </p>
                </div>
              </div>
            )}

            {/* Tab bar */}
            <div className="flex items-center gap-1 bg-slate-800/60 border border-slate-700/50 rounded-xl p-1">
              <button
                onClick={() => setActiveTab("preview")}
                className={`flex-1 sm:flex-none px-4 py-2 rounded-lg text-sm font-medium transition-colors ${
                  activeTab === "preview"
                    ? "bg-blue-500/20 text-blue-300"
                    : "text-slate-400 hover:text-white hover:bg-slate-700/50"
                }`}
              >
                📄 Vista previa
              </button>
              <button
                onClick={() => setActiveTab("markdown")}
                className={`flex-1 sm:flex-none px-4 py-2 rounded-lg text-sm font-medium transition-colors ${
                  activeTab === "markdown"
                    ? "bg-blue-500/20 text-blue-300"
                    : "text-slate-400 hover:text-white hover:bg-slate-700/50"
                }`}
              >
                📝 Markdown
              </button>
              <button
                onClick={() => setActiveTab("comments")}
                className={`flex-1 sm:flex-none px-4 py-2 rounded-lg text-sm font-medium transition-colors relative ${
                  activeTab === "comments"
                    ? "bg-blue-500/20 text-blue-300"
                    : "text-slate-400 hover:text-white hover:bg-slate-700/50"
                }`}
              >
                💬 Comentarios
                {stats && stats.totalComments > 0 && (
                  <span className="ml-1.5 bg-amber-500/30 text-amber-300 text-xs px-1.5 py-0.5 rounded-full">
                    {stats.totalComments}
                  </span>
                )}
              </button>

              {/* Actions */}
              <div className="hidden sm:flex items-center gap-1 ml-auto">
                <button
                  onClick={copyToClipboard}
                  className="flex items-center gap-1.5 px-3 py-2 text-sm text-slate-400 hover:text-white hover:bg-slate-700/50 rounded-lg transition-colors"
                  title="Copiar Markdown"
                >
                  {copied ? <CheckIcon /> : <CopyIcon />}
                  {copied ? "Copiado" : "Copiar"}
                </button>
                <button
                  onClick={downloadMarkdown}
                  className="flex items-center gap-1.5 px-3 py-2 text-sm bg-blue-500/20 text-blue-300 hover:bg-blue-500/30 rounded-lg transition-colors"
                  title="Descargar .md"
                >
                  <DownloadIcon />
                  Descargar .md
                </button>
              </div>
            </div>

            {/* Mobile action buttons */}
            <div className="flex sm:hidden items-center gap-2">
              <button
                onClick={copyToClipboard}
                className="flex-1 flex items-center justify-center gap-1.5 px-3 py-2.5 text-sm bg-slate-700 text-slate-300 hover:bg-slate-600 rounded-xl transition-colors"
              >
                {copied ? <CheckIcon /> : <CopyIcon />}
                {copied ? "¡Copiado!" : "Copiar MD"}
              </button>
              <button
                onClick={downloadMarkdown}
                className="flex-1 flex items-center justify-center gap-1.5 px-3 py-2.5 text-sm bg-blue-600 text-white hover:bg-blue-500 rounded-xl transition-colors"
              >
                <DownloadIcon />
                Descargar .md
              </button>
            </div>

            {/* Content panels */}
            <div className="bg-slate-800/60 border border-slate-700/50 rounded-xl overflow-hidden">
              {/* Preview tab */}
              {activeTab === "preview" && (
                <div className="p-6 max-h-[70vh] overflow-y-auto">
                  <div className="prose prose-invert prose-sm max-w-none">
                    {parsedDoc.paragraphs.map((para, idx) => {
                      const style = para.style;
                      const text = para.runs.map((r) => {
                        let t = r.text;
                        if (r.bold && r.italic) return <strong key={Math.random()}><em>{t}</em></strong>;
                        if (r.bold) return <strong key={Math.random()}>{t}</strong>;
                        if (r.italic) return <em key={Math.random()}>{t}</em>;
                        if (r.strikethrough) return <s key={Math.random()}>{t}</s>;
                        return t;
                      });

                      if (!para.text.trim()) return <br key={idx} />;

                      const commentMarkers = para.runs
                        .flatMap((r) => r.commentIds)
                        .filter((id, i, arr) => arr.indexOf(id) === i);
                      const hasComments = commentMarkers.some((id) =>
                        parsedDoc.comments.has(id)
                      );

                      const wrapper = (children: React.ReactNode) => (
                        <div
                          key={idx}
                          className={`${hasComments ? "border-l-2 border-amber-400/50 pl-3 bg-amber-500/5 rounded-r" : ""}`}
                        >
                          {children}
                          {hasComments && (
                            <div className="flex flex-wrap gap-1 mt-1">
                              {commentMarkers.map((cId) => {
                                const comment = parsedDoc.comments.get(cId);
                                if (!comment) return null;
                                return (
                                  <span
                                    key={cId}
                                    className="inline-flex items-center gap-1 text-xs bg-amber-500/20 text-amber-300 px-2 py-0.5 rounded-full"
                                  >
                                    💬 {comment.author}: {comment.text.substring(0, 50)}
                                    {comment.text.length > 50 ? "..." : ""}
                                  </span>
                                );
                              })}
                            </div>
                          )}
                        </div>
                      );

                      if (/heading.*1|^title$/i.test(style) || style === "Heading1" || style === "Ttulo1" || style === "Titulo1")
                        return wrapper(<h1 className="text-2xl font-bold mt-6 mb-2">{text}</h1>);
                      if (/heading.*2|^subtitle$/i.test(style) || style === "Heading2" || style === "Ttulo2")
                        return wrapper(<h2 className="text-xl font-bold mt-5 mb-2">{text}</h2>);
                      if (/heading.*3/i.test(style) || style === "Heading3")
                        return wrapper(<h3 className="text-lg font-semibold mt-4 mb-1">{text}</h3>);
                      if (/heading.*4/i.test(style) || style === "Heading4")
                        return wrapper(<h4 className="text-base font-semibold mt-3 mb-1">{text}</h4>);
                      if (/list|prrafo/i.test(style) || para.numLevel !== null)
                        return wrapper(
                          <div className="flex gap-2" style={{ paddingLeft: `${(para.numLevel || 0) * 16}px` }}>
                            <span className="text-slate-500">•</span>
                            <span>{text}</span>
                          </div>
                        );
                      if (/quote|cita/i.test(style))
                        return wrapper(
                          <blockquote className="border-l-4 border-slate-500 pl-4 italic text-slate-300">{text}</blockquote>
                        );

                      return wrapper(<p className="mb-2">{text}</p>);
                    })}
                  </div>
                </div>
              )}

              {/* Markdown tab */}
              {activeTab === "markdown" && (
                <div className="relative">
                  <pre className="p-6 max-h-[70vh] overflow-auto text-sm text-emerald-300 font-mono leading-relaxed whitespace-pre-wrap break-words">
                    {markdown}
                  </pre>
                </div>
              )}

              {/* Comments tab */}
              {activeTab === "comments" && (
                <div className="p-6 max-h-[70vh] overflow-y-auto">
                  {parsedDoc.comments.size === 0 ? (
                    <div className="text-center py-16 text-slate-500">
                      <div className="text-5xl mb-4">💬</div>
                      <p className="text-lg">No se encontraron comentarios</p>
                      <p className="text-sm mt-2">
                        Este documento no contiene comentarios de revisión
                      </p>
                    </div>
                  ) : (
                    <div className="space-y-3">
                      {Array.from(parsedDoc.comments.values()).map(
                        (comment, idx) => (
                          <CommentItem key={comment.id} comment={comment} idx={idx} />
                        )
                      )}
                    </div>
                  )}
                </div>
              )}
            </div>

            {/* File info footer */}
            <div className="text-center text-xs text-slate-600 pb-4">
              Archivo: {fileName} • {markdown.length.toLocaleString()} caracteres en Markdown
            </div>
          </div>
        )}
      </main>
    </div>
  );
}
