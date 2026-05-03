import React, { useState, useEffect } from "react";
import {
  FileSpreadsheet,
  Presentation,
  FileText,
  Loader2,
  Sparkles,
  CheckCircle2,
  File as FileIcon,
  FileCode,
  Clock,
  RotateCcw,
  AlertCircle,
  Plus,
  Trash2,
  Download,
  Search,
  ChevronLeft,
  ChevronRight,
  FileJson,
  Image as ImageIcon,
  ChevronDown,
  ChevronUp,
  Type,
  Palette,
  AlignLeft,
  AlignCenter,
  AlignRight,
  AlignJustify,
  Upload,
  Eye,
  EyeOff,
  X,
  Table,
  Menu,
  Settings,
  FileArchive,
  Filter,
  SlidersHorizontal,
  MessageSquare,
  Camera,
  Link,
  ImagePlus,
  SearchCode,
  Globe,
  Undo2,
  Redo2,
  PieChart,
  Moon,
  Sun,
  Copy,
  Share2,
  Printer,
  Mic,
  Save,
  Bookmark,
  Send,
  LogOut,
  User,
  CreditCard,
  ScanLine,
  Scan,
  Lock,
  QrCode,
  ShieldCheck,
} from "lucide-react";
import {
  generateExcelData,
  generatePptData,
  generateWordData,
  generatePdfData,
  generateHtmlData,
  generateAnalysisData,
  generateImage,
  summarizeText,
} from "./services/geminiService";
import {
  exportToExcel,
  exportToPpt,
  exportToWord,
  exportToPdf,
  exportToHtml,
  exportToAnalysis,
  exportToImage,
  downloadZip,
  exportHistoryZip,
  StyleOptions,
  defaultStyle,
  exportHistoryPdf,
  exportHistoryHtml,
} from "./utils/exportUtils";
import { motion, AnimatePresence } from "motion/react";
import { saveAs } from "file-saver";
import Markdown from "react-markdown";
import { AdminPanel } from "./components/AdminPanel";
import { auth, db } from "./firebase";
import {
  onAuthStateChanged,
  signInWithPopup,
  GoogleAuthProvider,
  signOut,
  createUserWithEmailAndPassword,
  signInWithEmailAndPassword,
  updateProfile,
} from "firebase/auth";
import {
  doc,
  getDoc,
  setDoc,
  onSnapshot,
  collection,
  getDocs,
  addDoc,
} from "firebase/firestore";
import { processOcr } from "./utils/ocrUtils";

type DocType = "excel" | "ppt" | "word" | "pdf" | "html" | "analysis" | "image";
type TemplateType = "standard" | "professional" | "creative";
type SummaryLength = "short" | "medium" | "detailed";

interface HistoryItem {
  id: string;
  groupId: string;
  version: number;
  type: DocType;
  data: string;
  parsedData: any;
  timestamp: number;
  styleOptions?: StyleOptions;
  imageUrl?: string;
}

interface ErrorInfo {
  title: string;
  message: string;
  solutions: string[];
}

interface PreviewItem {
  type: DocType;
  data: string;
  parsedData: any;
  styleOptions?: StyleOptions;
  imageUrl?: string;
}

const EXAMPLE_TEXT = ``;

export default function App() {
  const [attachments, setAttachments] = useState<
    Record<number, { mimeType: string; data: string; name: string }[]>
  >({});
  const [inputs, setInputs] = useState<string[]>(() => {
    const savedDrafts = localStorage.getItem("edoc_drafts");
    if (savedDrafts) {
      try {
        const parsed = JSON.parse(savedDrafts);
        if (Array.isArray(parsed) && parsed.length > 0 && parsed[0] !== "") {
          return parsed;
        }
      } catch (e) {
        console.error("Failed to load drafts", e);
      }
    }
    return [""];
  });
  const [selectedInputs, setSelectedInputs] = useState<number[]>([0]);
  const [isRecording, setIsRecording] = useState<number | null>(null);

  const [autoSaveStatus, setAutoSaveStatus] = useState<
    "idle" | "saving" | "saved"
  >("idle");
  const [isDarkMode, setIsDarkMode] = useState(() => {
    const saved = localStorage.getItem("edoc_dark_mode");
    return saved ? JSON.parse(saved) : false;
  });

  interface SavedSession {
    id: string;
    name: string;
    timestamp: number;
    inputs: string[];
    selectedTypes: DocType[];
  }

  const [savedSessions, setSavedSessions] = useState<SavedSession[]>(() => {
    const saved = localStorage.getItem("edoc_saved_sessions");
    return saved ? JSON.parse(saved) : [];
  });
  const [showSessionsModal, setShowSessionsModal] = useState(false);

  const saveCurrentSession = () => {
    const sessionName = `Session ${new Date().toLocaleString()}`;

    const newSession: SavedSession = {
      id: Date.now().toString(),
      name: sessionName,
      timestamp: Date.now(),
      inputs: [...inputs],
      selectedTypes: [...selectedTypes],
    };

    const updatedSessions = [newSession, ...savedSessions];
    setSavedSessions(updatedSessions);
    localStorage.setItem(
      "edoc_saved_sessions",
      JSON.stringify(updatedSessions),
    );
  };

  const loadSession = (session: SavedSession) => {
    setInputs(session.inputs);
    setSelectedTypes(session.selectedTypes);
    setShowSessionsModal(false);
  };

  const deleteSession = (id: string) => {
    const updatedSessions = savedSessions.filter((s) => s.id !== id);
    setSavedSessions(updatedSessions);
    localStorage.setItem(
      "edoc_saved_sessions",
      JSON.stringify(updatedSessions),
    );
  };

  useEffect(() => {
    localStorage.setItem("edoc_dark_mode", JSON.stringify(isDarkMode));
    if (isDarkMode) {
      document.documentElement.classList.add("dark");
    } else {
      document.documentElement.classList.remove("dark");
    }
  }, [isDarkMode]);

  useEffect(() => {
    let idleTimer: NodeJS.Timeout;
    setAutoSaveStatus("saving");
    const saveTimer = setTimeout(() => {
      localStorage.setItem("edoc_drafts", JSON.stringify(inputs));
      setAutoSaveStatus("saved");
      idleTimer = setTimeout(() => setAutoSaveStatus("idle"), 2000);
    }, 1000);
    return () => {
      clearTimeout(saveTimer);
      clearTimeout(idleTimer);
    };
  }, [inputs]);

  const [isSettingsMenuOpen, setIsSettingsMenuOpen] = useState(false);
  const [summaries, setSummaries] = useState<Record<number, string>>({});
  const [useSummaries, setUseSummaries] = useState<Record<number, boolean>>({});
  const [isSummarizing, setIsSummarizing] = useState<Record<number, boolean>>(
    {},
  );
  const [summaryLengths, setSummaryLengths] = useState<
    Record<number, SummaryLength>
  >({});

  const [selectedTypes, setSelectedTypes] = useState<DocType[]>([]);

  const [pdfPageSize, setPdfPageSize] = useState<
    "A3" | "A4" | "Letter" | "Legal"
  >("A4");
  const [pdfOrientation, setPdfOrientation] = useState<
    "portrait" | "landscape"
  >("portrait");
  const [selectedModel, setSelectedModel] = useState<string>(
    "gemini-3-flash-preview",
  );

  const [imageStyle, setImageStyle] = useState<string>("photographic");
  const [imageAspectRatio, setImageAspectRatio] = useState<string>("1:1");

  const [isAdminPanelOpen, setIsAdminPanelOpen] = useState(false);
  const [isGenerating, setIsGenerating] = useState<boolean>(false);
  const [errorInfo, setErrorInfo] = useState<ErrorInfo | null>(null);
  const [activeGroupId, setActiveGroupId] = useState<string | null>(null);
  const [previewItems, setPreviewItems] = useState<PreviewItem[] | null>(null);

  const [searchQuery, setSearchQuery] = useState("");
  const [history, setHistory] = useState<HistoryItem[]>([]);

  // Auth & Billing State
  const [currentUser, setCurrentUser] = useState<any>(null);
  const [authLoading, setAuthLoading] = useState(true);
  const [isExtractingOcr, setIsExtractingOcr] = useState(false);
  const [loginModal, setLoginModal] = useState<{
    isOpen: boolean;
    isSignUp: boolean;
  }>({ isOpen: false, isSignUp: false });
  const [emailInput, setEmailInput] = useState("");
  const [pwdInput, setPwdInput] = useState("");
  const [showPassword, setShowPassword] = useState(false);
  const [policyModal, setPolicyModal] = useState<string | null>(null);
  const [paymentSuccess, setPaymentSuccess] = useState(false);

  // Profile specific states
  const [isEditingProfile, setIsEditingProfile] = useState(false);
  const [profileName, setProfileName] = useState("");
  const [profileContact, setProfileContact] = useState("");
  const [isProfileModalOpen, setIsProfileModalOpen] = useState(false);

  useEffect(() => {
    let snapshotUnsubscribe: undefined | (() => void);

    const unsubscribe = onAuthStateChanged(auth, async (user) => {
      if (snapshotUnsubscribe) {
        snapshotUnsubscribe();
        snapshotUnsubscribe = undefined;
      }

      setCurrentUser(user);
      if (user) {
        // Fetch or create user record
        const userRef = doc(db, "users", user.uid);
        const userSnap = await getDoc(userRef);
        if (!userSnap.exists()) {
          const trialEnd = Date.now() + 30 * 24 * 60 * 60 * 1000; // 30 days from now
          await setDoc(userRef, {
            email: user.email,
            createdAt: Date.now(),
          });
          setProfileName(user.displayName || "");
        } else {
          // existing user login handling
          setProfileName(userSnap.data().name || user.displayName || "");
          setProfileContact(userSnap.data().contactNumber || "");
        }

        // We can still listen to user document if needed but credits are not needed.
      }
      setAuthLoading(false);
    });
    return () => {
      if (snapshotUnsubscribe) snapshotUnsubscribe();
      unsubscribe();
    };
  }, []);

  const handleLogin = async () => {
    setLoginModal({ isOpen: true, isSignUp: false });
  };

  const deductCredit = async () => {
    if (!currentUser) return false;
    return true;
  };

  const [showHistoryFilters, setShowHistoryFilters] = useState(false);
  const [historyFilterType, setHistoryFilterType] = useState<string>("all");
  const [historyFilterStartDate, setHistoryFilterStartDate] =
    useState<string>("");
  const [historyFilterEndDate, setHistoryFilterEndDate] = useState<string>("");
  const [historySortOrder, setHistorySortOrder] = useState<"newest" | "oldest">(
    "newest",
  );
  const [currentPage, setCurrentPage] = useState(1);
  const [activeAttachmentMenu, setActiveAttachmentMenu] = useState<
    number | null
  >(null);
  const ITEMS_PER_PAGE = 5;

  type HistoryState = {
    inputs: string[];
    selectedTypes: DocType[];
  };

  const [pastStates, setPastStates] = useState<HistoryState[]>([]);
  const [futureStates, setFutureStates] = useState<HistoryState[]>([]);
  const [isUndoRedoAction, setIsUndoRedoAction] = useState(false);

  const [feedbackModal, setFeedbackModal] = useState<{
    isOpen: boolean;
    type: "Feedback" | "Grievance" | null;
  }>({ isOpen: false, type: null });
  const [feedbackMessage, setFeedbackMessage] = useState("");
  const [feedbackEmail, setFeedbackEmail] = useState("");

  const [isCameraOpen, setIsCameraOpen] = useState(false);
  const [isPrinterScanOpen, setIsPrinterScanOpen] = useState(false);
  const [printerScanStatus, setPrinterScanStatus] = useState<
    "idle" | "connecting" | "scanning" | "done"
  >("idle");
  const [cameraTargetIndex, setCameraTargetIndex] = useState<number | null>(
    null,
  );
  const videoRef = React.useRef<HTMLVideoElement>(null);
  const canvasRef = React.useRef<HTMLCanvasElement>(null);

  const openCamera = async (index: number) => {
    setCameraTargetIndex(index);
    setIsCameraOpen(true);
    setActiveAttachmentMenu(null);
    try {
      const stream = await navigator.mediaDevices.getUserMedia({
        video: { facingMode: "environment" },
      });
      if (videoRef.current) {
        videoRef.current.srcObject = stream;
      }
    } catch (err) {
      console.error("Error accessing camera:", err);
      setErrorInfo({
        title: "Camera Error",
        message: "Could not access the camera.",
        solutions: ["Ensure you have granted camera permissions."],
      });
      setIsCameraOpen(false);
    }
  };

  const closeCamera = (keepTarget = false) => {
    if (videoRef.current && videoRef.current.srcObject) {
      const stream = videoRef.current.srcObject as MediaStream;
      stream.getTracks().forEach((track) => track.stop());
    }
    setIsCameraOpen(false);
    if (!keepTarget) {
      setCameraTargetIndex(null);
    }
  };

  const capturePhoto = () => {
    if (videoRef.current && canvasRef.current && cameraTargetIndex !== null) {
      const context = canvasRef.current.getContext("2d");
      if (context) {
        canvasRef.current.width = videoRef.current.videoWidth;
        canvasRef.current.height = videoRef.current.videoHeight;
        context.drawImage(
          videoRef.current,
          0,
          0,
          canvasRef.current.width,
          canvasRef.current.height,
        );
        const dataUrl = canvasRef.current.toDataURL("image/jpeg");

        fetch(dataUrl)
          .then((res) => res.blob())
          .then((blob) => {
            const file = new File([blob], "camera_capture.jpg", {
              type: "image/jpeg",
            });
            const dataTransfer = new DataTransfer();
            dataTransfer.items.add(file);
            handleAttachment(cameraTargetIndex, dataTransfer.files, "camera");
            closeCamera();
          });
      }
    }
  };

  const mockPrinterScan = () => {
    const canvas = document.createElement("canvas");
    canvas.width = 800;
    canvas.height = 1100;
    const ctx = canvas.getContext("2d");
    if (ctx) {
      ctx.fillStyle = "#ffffff";
      ctx.fillRect(0, 0, canvas.width, canvas.height);

      ctx.fillStyle = "#333333";
      ctx.font = "bold 36px sans-serif";
      ctx.fillText("Scanned Document", 60, 100);

      ctx.font = "20px sans-serif";
      ctx.fillStyle = "#666666";
      ctx.fillText("Scanned on: " + new Date().toLocaleString(), 60, 140);

      ctx.fillStyle = "#94a3b8";
      for (let i = 0; i < 25; i++) {
        ctx.fillRect(60, 200 + i * 30, Math.random() * 500 + 150, 14);
      }

      ctx.strokeStyle = "#e2e8f0";
      ctx.lineWidth = 20;
      ctx.strokeRect(10, 10, canvas.width - 20, canvas.height - 20);

      canvas.toBlob(
        (blob) => {
          if (blob) {
            const file = new File(
              [blob],
              `Scanned_Document_${Date.now()}.jpg`,
              { type: "image/jpeg" },
            );
            const dt = new DataTransfer();
            dt.items.add(file);
            const targetIdx =
              cameraTargetIndex !== null
                ? cameraTargetIndex
                : Math.max(0, inputs.length - 1);
            handleAttachment(targetIdx, dt.files, "printer");
            setCameraTargetIndex(null);
          }
        },
        "image/jpeg",
        0.8,
      );
    }
  };

  const getCurrentState = (): HistoryState => ({
    inputs,
    selectedTypes,
  });

  useEffect(() => {
    if (isUndoRedoAction) {
      setIsUndoRedoAction(false);
      return;
    }
    const timer = setTimeout(() => {
      const currentState = getCurrentState();
      setPastStates((prev) => {
        if (prev.length === 0) return [currentState];
        const lastState = prev[prev.length - 1];
        if (JSON.stringify(currentState) !== JSON.stringify(lastState)) {
          setFutureStates([]); // Clear future states only when a new state is added
          return [...prev, currentState].slice(-50);
        }
        return prev;
      });
    }, 1000);
    return () => clearTimeout(timer);
  }, [inputs, selectedTypes]);

  const handleUndo = () => {
    if (pastStates.length === 0) return;

    const currentState = getCurrentState();
    const lastSavedState = pastStates[pastStates.length - 1];

    let previousState;
    let newPastStates;

    if (JSON.stringify(currentState) !== JSON.stringify(lastSavedState)) {
      previousState = lastSavedState;
      newPastStates = pastStates;
    } else {
      if (pastStates.length <= 1) return;
      previousState = pastStates[pastStates.length - 2];
      newPastStates = pastStates.slice(0, -1);
    }

    setIsUndoRedoAction(true);
    setFutureStates((prev) => [currentState, ...prev]);
    setPastStates(newPastStates);

    setInputs(previousState.inputs);
    setSelectedTypes(previousState.selectedTypes);
  };

  const handleRedo = () => {
    if (futureStates.length === 0) return;
    setIsUndoRedoAction(true);
    const nextState = futureStates[0];
    setPastStates((prev) => [...prev, nextState]);
    setFutureStates((prev) => prev.slice(1));

    setInputs(nextState.inputs);
    setSelectedTypes(nextState.selectedTypes);
  };

  useEffect(() => {
    import("./utils/storage").then(({ loadHistoryFromDB, saveHistoryToDB }) => {
      loadHistoryFromDB()
        .then((savedHistory) => {
          if (savedHistory && savedHistory.length > 0) {
            setHistory(savedHistory);
          } else {
            const oldHistory = localStorage.getItem("edoc_history");
            if (oldHistory) {
              try {
                const parsed = JSON.parse(oldHistory);
                setHistory(parsed);
                saveHistoryToDB(parsed);
              } catch (e) {}
            }
          }
        })
        .catch(console.error);
    });
  }, []);

  const saveHistory = (newHistory: HistoryItem[]) => {
    setHistory(newHistory);
    import("./utils/storage").then(({ saveHistoryToDB }) => {
      saveHistoryToDB(newHistory).catch(console.error);
    });
  };

  const toggleType = (type: DocType) => {
    setSelectedTypes((prev) =>
      prev.includes(type) ? prev.filter((t) => t !== type) : [...prev, type],
    );
  };

  const updateInput = (index: number, value: string) => {
    const newInputs = [...inputs];
    newInputs[index] = value;
    setInputs(newInputs);

    if (useSummaries[index]) {
      setUseSummaries((prev) => ({ ...prev, [index]: false }));
    }
  };

  const startListening = (index: number) => {
    if (
      !("webkitSpeechRecognition" in window) &&
      !("SpeechRecognition" in window)
    ) {
      setErrorInfo({
        title: "Not Supported",
        message: "Voice input is not supported in this browser.",
        solutions: ["Try using Chrome or Edge."],
      });
      return;
    }
    const SpeechRecognition =
      (window as any).SpeechRecognition ||
      (window as any).webkitSpeechRecognition;
    const recognition = new SpeechRecognition();
    recognition.continuous = false;
    recognition.interimResults = false;
    
    recognition.onstart = () => setIsRecording(index);
    recognition.onend = () => setIsRecording(null);

    recognition.onresult = (event: any) => {
      const transcript = event.results[0][0].transcript;
      updateInput(
        index,
        inputs[index] + (inputs[index] ? " " : "") + transcript,
      );
    };
    recognition.onerror = (event: any) => {
      console.error("Speech recognition error", event.error);
      setIsRecording(null);
    };
    recognition.start();
  };

  const handleAttachment = async (
    index: number,
    files: FileList | null,
    type: string,
  ) => {
    if (!files || files.length === 0) return;
    const file = files[0];
    setActiveAttachmentMenu(null);

    try {
      if (file.type.startsWith("image/") || file.type === "application/pdf") {
        setIsExtractingOcr(true); // Show loader for OCR
        const reader = new FileReader();
        reader.onloadend = async () => {
          const base64String = (reader.result as string).split(",")[1];
          setAttachments((prev) => ({
            ...prev,
            [index]: [
              ...(prev[index] || []),
              { mimeType: file.type, data: base64String, name: file.name },
            ],
          }));

          // Process OCR automatically
          try {
            const ocrText = await processOcr(file);
            if (ocrText) {
              updateInput(
                index,
                (
                  inputs[index] +
                  "\n\n" +
                  `[Extracted OCR from ${file.name}]:\n${ocrText}`
                ).trim(),
              );
            }
          } catch (ocrErr) {
            console.error("OCR extraction failed", ocrErr);
          } finally {
            setIsExtractingOcr(false);
          }
        };
        reader.readAsDataURL(file);
      } else if (
        file.type === "text/plain" ||
        file.type === "text/csv" ||
        file.name.endsWith(".md")
      ) {
        const text = await file.text();
        // Base64 encode the text so it can be passed as an attachment
        const base64String = btoa(unescape(encodeURIComponent(text)));
        setAttachments((prev) => ({
          ...prev,
          [index]: [
            ...(prev[index] || []),
            {
              mimeType: file.type || "text/plain",
              data: base64String,
              name: file.name,
            },
          ],
        }));
        updateInput(
          index,
          inputs[index] +
            (inputs[index] ? "\n\n" : "") +
            `[File: ${file.name}]`,
        );
      } else {
        // Fallback for unsupported files
        updateInput(
          index,
          inputs[index] +
            (inputs[index] ? "\n\n" : "") +
            `[Attached ${type}: ${file.name}]`,
        );
      }
    } catch (e) {
      console.error("Failed to read attachment", e);
    }
  };

  const removeAttachment = (inputIndex: number, attachmentIndex: number) => {
    setAttachments((prev) => {
      const newAttachments = { ...prev };
      if (newAttachments[inputIndex]) {
        newAttachments[inputIndex] = newAttachments[inputIndex].filter(
          (_, i) => i !== attachmentIndex,
        );
      }
      return newAttachments;
    });
  };

  const addInput = () => {
    const newIndex = inputs.length;
    setInputs([...inputs, ""]);
    setSelectedInputs((prev) => [...prev, newIndex]);
  };

  const removeInput = (index: number) => {
    if (inputs.length > 1) {
      setInputs(inputs.filter((_, i) => i !== index));
      const newSummaries = { ...summaries };
      delete newSummaries[index];
      setSummaries(newSummaries);
      const newUseSummaries = { ...useSummaries };
      delete newUseSummaries[index];
      setUseSummaries(newUseSummaries);
      const newSummaryLengths = { ...summaryLengths };
      delete newSummaryLengths[index];
      setSummaryLengths(newSummaryLengths);
      const newAttachments = { ...attachments };
      delete newAttachments[index];
      setAttachments(newAttachments);

      setSelectedInputs((prev) => {
        return prev
          .filter((i) => i !== index)
          .map((i) => (i > index ? i - 1 : i));
      });
    }
  };

  const handleSummarize = async (index: number) => {
    if (inputs[index].trim().length < 50) {
      setErrorInfo({
        title: "Text Too Short",
        message: "The text is too short to summarize.",
        solutions: ["Enter more text."],
      });
      return;
    }
    setIsSummarizing((prev) => ({ ...prev, [index]: true }));
    try {
      const length = summaryLengths[index] || "medium";
      const summary = await summarizeText(inputs[index], length);
      setSummaries((prev) => ({ ...prev, [index]: summary }));
      setUseSummaries((prev) => ({ ...prev, [index]: true }));
    } catch (e) {
      setErrorInfo({
        title: "Summarization Failed",
        message: "Could not summarize the text.",
        solutions: ["Try again later."],
      });
    } finally {
      setIsSummarizing((prev) => ({ ...prev, [index]: false }));
    }
  };

  const getHelperText = () => {
    if (selectedTypes.length === 0) return "Select formats above first";
    if (selectedTypes.includes("excel"))
      return "Paste tabular data (CSV, JSON, or plain text)";
    if (selectedTypes.includes("ppt"))
      return "Paste presentation outline or key points";
    return "Paste your document content here";
  };

  const handleClearAll = () => {
    setInputs([""]);
    setAttachments({});
    setSelectedTypes([]);
    setSummaries({});
    setUseSummaries({});
    setErrorInfo(null);
    setPreviewItems(null);
    setActiveGroupId(null);
    localStorage.removeItem("edoc_drafts");
  };

  const handleGenerate = async () => {
    if (!currentUser) {
      alert("Please login to generate documents.");
      handleLogin();
      return;
    }

    // Validate inputs BEFORE deducting credits
    const validInputsCount = inputs.filter((i) => i.trim().length >= 10).length;
    if (validInputsCount === 0 && inputs.some((i) => i.trim().length > 0)) {
      alert(
        "Your prompt is very short. Please provide a more detailed prompt (at least 10-15 characters) so the AI can generate a well-structured document.",
      );
      return;
    }

    // Deduct a credit
    const canProceed = await deductCredit();
    if (!canProceed) return;

    const finalInputs = inputs
      .map((input, index) => ({
        input:
          useSummaries[index] && summaries[index] ? summaries[index] : input,
        index,
      }))
      .filter((item) => selectedInputs.includes(item.index));
    const validInputs = finalInputs.filter(
      (item) => item.input.trim().length >= 15,
    );

    if (validInputs.length === 0) {
      setErrorInfo({
        title: "Input Too Short or None Selected",
        message: "You need to select at least one input with more data.",
        solutions: ["Select an input.", "Enter at least 15 characters."],
      });
      return;
    }
    if (selectedTypes.length === 0) {
      setErrorInfo({
        title: "No Format Selected",
        message: "You must select at least one document format.",
        solutions: ["Click on Excel, PowerPoint, Word, PDF, or HTML above."],
      });
      return;
    }

    setIsGenerating(true);
    setErrorInfo(null);

    const generatedPreviews: PreviewItem[] = [];

    try {
      const generationPromises: Promise<void>[] = [];

      for (const { input, index } of validInputs) {
        let modifiedInput = input;

        // Passport photo helper logic to auto-configure PDF size and instruct explicitly
        const isPassportRequest =
          /passport/i.test(input) && attachments[index]?.length > 0;
        let modifiedPdfPageSize = pdfPageSize;
        let passportCols = 6;
        let passportRows = 8;

        if (isPassportRequest) {
          const gridMatch = input.match(/(\d+)\s*x\s*(\d+)/i);
          if (gridMatch) {
            const val1 = parseInt(gridMatch[1]);
            const val2 = parseInt(gridMatch[2]);
            passportCols = Math.min(val1, val2);
            passportRows = Math.max(val1, val2);
          }

          if (/a3/i.test(input)) modifiedPdfPageSize = "A3";
          if (/a4/i.test(input)) modifiedPdfPageSize = "A4";
          if (/legal/i.test(input)) modifiedPdfPageSize = "Legal";
          if (/letter/i.test(input)) modifiedPdfPageSize = "Letter";

          modifiedInput = `I have uploaded an image. Please generate ONLY standard passport photos. The required dimensions are width: 3.5cm and height: 4.5cm. Create a grid of ${passportCols} columns and ${passportRows} rows (${passportCols * passportRows} photos total). Do not include any HTML, markdown, titles, overview, paragraphs, descriptions, or words. The response must ONLY be the JSON object with the requested imageGrid.`;
        }

        for (const type of selectedTypes) {
          const promise = (async () => {
            let parsedData = null;
            let success = false;

            if (type === "excel") {
              parsedData = await generateExcelData(
                modifiedInput,
                attachments[index],
                selectedModel,
              );
              if (
                parsedData &&
                parsedData.data &&
                (Array.isArray(parsedData.data)
                  ? parsedData.data.length > 0
                  : Object.keys(parsedData.data).length > 0)
              )
                success = true;
            } else if (type === "ppt") {
              parsedData = await generatePptData(
                modifiedInput,
                attachments[index],
                selectedModel,
              );
              if (parsedData && parsedData.length > 0) {
                success = true;
                for (let slide of parsedData) {
                  if (slide.imagePrompt) {
                    try {
                      const generatedBase64 = await generateImage(
                        slide.imagePrompt,
                        "16:9",
                      );
                      if (generatedBase64) {
                        slide.generatedImageUrl = generatedBase64;
                      }
                    } catch (e) {
                      console.error("Failed to generate image for slide", e);
                    }
                  }
                }
              }
            } else if (type === "word") {
              parsedData = await generateWordData(
                modifiedInput,
                attachments[index],
                selectedModel,
              );
              if (parsedData && parsedData.length > 0) success = true;
            } else if (type === "pdf") {
              parsedData = await generatePdfData(
                modifiedInput,
                attachments[index],
                selectedModel,
              );
              if (parsedData && parsedData.length > 0) success = true;
            } else if (type === "html") {
              parsedData = await generateHtmlData(
                modifiedInput,
                attachments[index],
                selectedModel,
              );
              if (parsedData && parsedData.length > 0) success = true;
            } else if (type === "analysis") {
              parsedData = await generateAnalysisData(
                modifiedInput,
                attachments[index],
                selectedModel,
              );
              if (parsedData && parsedData.length > 0) success = true;
            } else if (type === "image") {
              parsedData = await generateImage(
                modifiedInput,
                imageAspectRatio,
                imageStyle,
              );
              if (parsedData) success = true;
            }

            if (success) {
              if (
                isPassportRequest &&
                (type === "word" || type === "pdf" || type === "ppt")
              ) {
                if (Array.isArray(parsedData)) {
                  // Filter out sections that don't have an image grid if any do
                  const hasGrid = parsedData.some(
                    (item: any) => item.imageGrid,
                  );
                  if (hasGrid) {
                    parsedData = parsedData.filter(
                      (item: any) => item.imageGrid,
                    );
                  } else {
                    // Force the object if the AI hallucinated without it
                    parsedData = [
                      {
                        title: "",
                        paragraphs: [],
                        content: [],
                        imageGrid: {
                          columns: passportCols,
                          rows: passportRows,
                          widthCm: 3.5,
                          heightCm: 4.5,
                        },
                      },
                    ];
                  }

                  // Double check all returned items have empty text
                  for (let i = 0; i < parsedData.length; i++) {
                    parsedData[i].title = "";
                    if (parsedData[i].paragraphs) parsedData[i].paragraphs = [];
                    if (parsedData[i].content) parsedData[i].content = [];
                    if (!parsedData[i].imageGrid) {
                      parsedData[i].imageGrid = {
                        columns: passportCols,
                        rows: passportRows,
                        widthCm: 3.5,
                        heightCm: 4.5,
                      };
                    }
                  }
                } else {
                  // if not an array for some reason
                  parsedData = [
                    {
                      title: "",
                      paragraphs: [],
                      content: [],
                      imageGrid: {
                        columns: passportCols,
                        rows: passportRows,
                        widthCm: 3.5,
                        heightCm: 4.5,
                      },
                    },
                  ];
                }
              }

              const imageAttachment = attachments[index]?.find((a) =>
                a.mimeType.startsWith("image/"),
              );
              generatedPreviews.push({
                type,
                data: modifiedInput,
                parsedData,
                imageUrl: imageAttachment ? imageAttachment.data : undefined,
                styleOptions:
                  type === "pdf"
                    ? {
                        ...defaultStyle,
                        pageSize: isPassportRequest
                          ? modifiedPdfPageSize
                          : pdfPageSize,
                        orientation: pdfOrientation,
                      }
                    : undefined,
              });
            }
          })();
          generationPromises.push(promise);
        }
      }

      await Promise.all(generationPromises);

      if (generatedPreviews.length > 0) {
        setPreviewItems(generatedPreviews);

        // Add to history immediately
        const newHistoryItems: HistoryItem[] = [];
        const groupId =
          activeGroupId ||
          Date.now().toString() + Math.random().toString(36).substring(2, 7);
        const groupItems = history.filter((h) => h.groupId === groupId);
        const nextVersion =
          groupItems.length > 0
            ? Math.max(...groupItems.map((h) => h.version)) + 1
            : 1;
        const timestamp = Date.now();

        for (const item of generatedPreviews) {
          newHistoryItems.push({
            id: crypto.randomUUID(),
            groupId,
            version: nextVersion,
            type: item.type,
            data: item.data,
            parsedData: item.parsedData,
            timestamp,
            styleOptions: item.styleOptions,
            imageUrl: item.imageUrl,
          });

          // Track global history for Admin Panel
          addDoc(collection(db, "global_history"), {
            type: item.type,
            input: item.data,
            timestamp,
            browser: navigator.userAgent,
          }).catch((e) => console.error(e));
        }
        saveHistory([...newHistoryItems, ...history]);
        setActiveGroupId(groupId);
      } else {
        setErrorInfo({
          title: "Generation Failed",
          message: "The AI could not generate the documents.",
          solutions: ["Simplify your input."],
        });
      }
    } catch (err: any) {
      console.error(err);
      setErrorInfo({
        title: "Unexpected Error",
        message: err.message || "An unexpected error occurred.",
        solutions: [
          "Check your internet connection.",
          "Ensure your input is not too large.",
          "Try again in a few moments.",
        ],
      });
    } finally {
      setIsGenerating(false);
      setSelectedTypes([]);
    }
  };

  const handleDownloadFromPreview = async () => {
    if (!previewItems) return;

    if (previewItems.length > 1) {
      // Add a timestamp to each item so downloadZip can use it
      const timestamp = Date.now();
      const itemsWithTimestamp = previewItems.map((item) => ({
        ...item,
        timestamp,
        id: crypto.randomUUID(),
        version: 1,
        groupId: "preview",
        styleOptions: item.styleOptions,
      }));
      await downloadZip(itemsWithTimestamp);
    } else {
      const timestamp = Date.now();
      for (const item of previewItems) {
        if (item.type === "excel")
          await exportToExcel(
            item.parsedData,
            `Edoc_Excel_${timestamp}.xlsx`,
          );
        else if (item.type === "ppt")
          await exportToPpt(
            item.parsedData,
            `Edoc_PPT_${timestamp}.pptx`,
            item.imageUrl,
          );
        else if (item.type === "word")
          await exportToWord(
            item.parsedData,
            `Edoc_Word_${timestamp}.docx`,
            item.imageUrl,
          );
        else if (item.type === "pdf")
          await exportToPdf(
            item.parsedData,
            `Edoc_PDF_${timestamp}.pdf`,
            {
              ...defaultStyle,
              pageSize: pdfPageSize,
              orientation: pdfOrientation,
            },
            item.imageUrl,
          );
        else if (item.type === "html")
          await exportToHtml(
            item.parsedData,
            `Edoc_HTML_${timestamp}.html`,
          );
        else if (item.type === "analysis")
          await exportToAnalysis(
            item.parsedData,
            `Edoc_Analysis_${timestamp}.md`,
          );
        else if (item.type === "image")
          await exportToImage(
            item.parsedData,
            `Edoc_Image_${timestamp}.jpg`,
          );
      }
    }

    setPreviewItems(null);
  };

  const restoreHistoryItem = (item: HistoryItem) => {
    const versionItems = history.filter(
      (h) => h.groupId === item.groupId && h.version === item.version,
    );
    const uniqueInputs = Array.from(new Set(versionItems.map((h) => h.data)));
    setInputs(uniqueInputs.length > 0 ? uniqueInputs : [item.data]);

    const uniqueTypes = Array.from(new Set(versionItems.map((h) => h.type)));
    setSelectedTypes(
      uniqueTypes.length > 0 ? (uniqueTypes as DocType[]) : [item.type],
    );

    setActiveGroupId(item.groupId);
    setSummaries({});
    setUseSummaries({});
    setPreviewItems(null);
    setIsSettingsMenuOpen(false);
    window.scrollTo({ top: 0, behavior: "smooth" });
  };

  const filteredHistory = history.filter((h) => {
    const matchesType =
      historyFilterType === "all" || h.type === historyFilterType;

    let matchesDate = true;
    if (historyFilterStartDate) {
      matchesDate =
        matchesDate &&
        h.timestamp >= new Date(historyFilterStartDate).getTime();
    }
    if (historyFilterEndDate) {
      const end = new Date(historyFilterEndDate);
      end.setHours(23, 59, 59, 999);
      matchesDate = matchesDate && h.timestamp <= end.getTime();
    }

    let matchesSearch = true;
    if (searchQuery.trim()) {
      const q = searchQuery.toLowerCase();
      matchesSearch =
        (h.data &&
          typeof h.data === "string" &&
          h.data.toLowerCase().includes(q)) ||
        (h.type && h.type.toLowerCase().includes(q));
    }

    return matchesType && matchesDate && matchesSearch;
  });

  const groupedHistory = (
    Object.values(
      filteredHistory.reduce(
        (acc, item) => {
          if (!acc[item.groupId]) acc[item.groupId] = [];
          acc[item.groupId].push(item);
          return acc;
        },
        {} as Record<string, HistoryItem[]>,
      ),
    ) as HistoryItem[][]
  )
    .map((group) => group.sort((a, b) => b.version - a.version))
    .sort((a, b) =>
      historySortOrder === "newest"
        ? b[0].timestamp - a[0].timestamp
        : a[0].timestamp - b[0].timestamp,
    );

  const totalPages = Math.max(
    1,
    Math.ceil(groupedHistory.length / ITEMS_PER_PAGE),
  );
  const paginatedGroups = groupedHistory.slice(
    (currentPage - 1) * ITEMS_PER_PAGE,
    currentPage * ITEMS_PER_PAGE,
  );

  const deleteHistoryItem = (id: string) => {
    const newHistory = history.filter((h) => h.id !== id);
    saveHistory(newHistory);
  };

  const HistoryItemRow: React.FC<{ item: HistoryItem; isLatest: boolean }> = ({
    item,
    isLatest,
  }) => {
    const [showConfirm, setShowConfirm] = useState(false);
    return (
      <div
        className={`w-full text-left p-4 transition-all group flex items-start gap-3 relative ${isLatest ? "hover:bg-indigo-50/50" : "hover:bg-slate-100 border-t border-slate-100"}`}
        onMouseLeave={() => setShowConfirm(false)}
      >
        <button
          onClick={() => restoreHistoryItem(item)}
          className="flex-1 text-left pr-16"
        >
          <div className="flex justify-between items-start mb-2">
            <span className="font-medium text-slate-700 capitalize flex items-center gap-2">
              {item.type === "excel" && (
                <FileSpreadsheet className="w-4 h-4 text-emerald-500" />
              )}
              {item.type === "ppt" && (
                <Presentation className="w-4 h-4 text-orange-500" />
              )}
              {item.type === "word" && (
                <FileText className="w-4 h-4 text-blue-500" />
              )}
              {item.type === "pdf" && (
                <FileIcon className="w-4 h-4 text-red-500" />
              )}
              {item.type === "html" && (
                <FileCode className="w-4 h-4 text-slate-700" />
              )}
              {item.type === "analysis" && (
                <PieChart className="w-4 h-4 text-purple-600" />
              )}
              {item.type === "image" && (
                <ImageIcon className="w-4 h-4 text-pink-600" />
              )}
              {item.type}
              <span className="text-xs bg-slate-100 text-slate-500 px-2 py-0.5 rounded-full font-semibold">
                v{item.version}
              </span>
            </span>
            <span className="text-xs text-slate-400">
              {new Date(item.timestamp).toLocaleDateString()}{" "}
              {new Date(item.timestamp).toLocaleTimeString([], {
                hour: "2-digit",
                minute: "2-digit",
              })}
            </span>
          </div>
          <p className="text-sm text-slate-500 line-clamp-2 mb-2">
            {item.data}
          </p>

          <div className="mt-3 text-xs font-medium text-indigo-600 opacity-0 group-hover:opacity-100 transition-opacity flex items-center gap-1">
            <RotateCcw className="w-3 h-3" /> Restore v{item.version}
          </div>
        </button>

        <div className="absolute top-4 right-2 flex items-center gap-1 opacity-100 md:opacity-0 md:group-hover:opacity-100 transition-all">
          {showConfirm ? (
            <div className="flex items-center gap-1 bg-white dark:bg-slate-800 shadow-sm rounded-lg p-1 border border-red-100 dark:border-red-900/30">
              <button
                onClick={(e) => {
                  e.stopPropagation();
                  setShowConfirm(false);
                }}
                className="px-2 py-1 text-[10px] uppercase font-bold text-slate-500 hover:text-slate-700 hover:bg-slate-100 rounded transition-colors"
              >
                Cancel
              </button>
              <button
                onClick={(e) => {
                  e.stopPropagation();
                  deleteHistoryItem(item.id);
                }}
                className="px-2 py-1 text-[10px] uppercase font-bold text-white bg-red-500 hover:bg-red-600 rounded transition-colors shadow-sm"
              >
                Confirm
              </button>
            </div>
          ) : (
            <>
              <button
                onClick={(e) => {
                  e.stopPropagation();
                  downloadZip([item]);
                }}
                className="p-1.5 text-slate-400 hover:text-indigo-600 hover:bg-indigo-50 rounded-lg transition-all"
                title="Download item"
              >
                <Download className="w-4 h-4" />
              </button>
              <button
                onClick={(e) => {
                  e.stopPropagation();
                  setShowConfirm(true);
                }}
                className="p-1.5 text-slate-400 hover:text-red-600 hover:bg-red-50 rounded-lg transition-all"
                title="Delete item"
              >
                <Trash2 className="w-4 h-4" />
              </button>
            </>
          )}
        </div>
      </div>
    );
  };

  return (
    <div className="min-h-screen bg-slate-100 dark:bg-slate-950 flex justify-center font-sans text-slate-900 dark:text-slate-100 selection:bg-indigo-100 selection:text-indigo-900 dark:selection:bg-indigo-900 dark:selection:text-indigo-100">
      <div className="w-full max-w-md bg-white dark:bg-slate-900 min-h-screen shadow-2xl relative flex flex-col overflow-x-hidden pb-20 transition-colors duration-300">
        {/* Camera Modal */}
        <AnimatePresence>
          {isCameraOpen && (
            <motion.div
              initial={{ opacity: 0 }}
              animate={{ opacity: 1 }}
              exit={{ opacity: 0 }}
              className="fixed inset-0 z-[60] flex items-center justify-center bg-black/90 p-4"
            >
              <div className="relative w-full max-w-md bg-black rounded-2xl overflow-hidden flex flex-col items-center">
                <video
                  ref={videoRef}
                  autoPlay
                  playsInline
                  className="w-full h-auto max-h-[80vh] object-cover"
                />
                <canvas ref={canvasRef} className="hidden" />

                <div className="absolute top-4 left-4 right-4 flex justify-between items-center z-10">
                  <button
                    onClick={() => {
                      closeCamera(true);
                      setIsPrinterScanOpen(true);
                    }}
                    className="bg-indigo-600 hover:bg-indigo-700 text-white px-3 py-1.5 rounded-lg text-sm font-medium shadow-md transition-colors flex items-center gap-2"
                  >
                    <Printer className="w-4 h-4" /> Network Printer
                  </button>
                </div>

                <div className="absolute bottom-0 inset-x-0 p-6 flex justify-between items-center bg-gradient-to-t from-black/80 to-transparent">
                  <button
                    onClick={() => closeCamera()}
                    className="p-3 bg-white/20 hover:bg-white/30 rounded-full text-white backdrop-blur-md transition-colors"
                  >
                    <X className="w-6 h-6" />
                  </button>
                  <button
                    onClick={capturePhoto}
                    className="w-16 h-16 bg-white rounded-full border-4 border-slate-300 hover:bg-slate-200 transition-colors shadow-lg flex items-center justify-center"
                  >
                    <div className="w-12 h-12 bg-white rounded-full border border-slate-200"></div>
                  </button>
                  <div className="w-12"></div> {/* Spacer for centering */}
                </div>
              </div>
            </motion.div>
          )}
        </AnimatePresence>

        {/* Printer Scan Modal */}
        <AnimatePresence>
          {isPrinterScanOpen && (
            <motion.div
              initial={{ opacity: 0 }}
              animate={{ opacity: 1 }}
              exit={{ opacity: 0 }}
              className="fixed inset-0 z-[60] flex items-center justify-center bg-slate-900/50 backdrop-blur-sm p-4"
            >
              <div className="relative w-full max-w-md bg-white dark:bg-slate-900 rounded-2xl shadow-xl overflow-hidden flex flex-col p-6 text-center border border-slate-200 dark:border-slate-800">
                <div className="flex justify-between items-center mb-6">
                  <h3 className="text-lg font-bold flex items-center gap-2 dark:text-slate-100">
                    <Printer className="w-5 h-5 text-indigo-500" /> Network /
                    Local Printer
                  </h3>
                  <button
                    onClick={() => {
                      setIsPrinterScanOpen(false);
                      setPrinterScanStatus("idle");
                    }}
                    className="p-2 hover:bg-slate-100 dark:hover:bg-slate-800 rounded-full transition-colors"
                  >
                    <X className="w-5 h-5 text-slate-500" />
                  </button>
                </div>

                <div className="flex-1 py-8 flex items-center justify-center flex-col">
                  {printerScanStatus === "idle" && (
                    <>
                      <Printer className="w-16 h-16 text-slate-300 dark:text-slate-600 mb-4" />
                      <p className="text-slate-600 dark:text-slate-400 text-sm mb-6">
                        Connect to your local Wi-Fi printer (HP, Brother, Ricoh)
                        to scan documents directly.
                      </p>
                      <button
                        onClick={() => {
                          setPrinterScanStatus("connecting");
                          setTimeout(
                            () => setPrinterScanStatus("scanning"),
                            2000,
                          );
                          setTimeout(() => {
                            setPrinterScanStatus("done");
                            mockPrinterScan();
                            setIsPrinterScanOpen(false);
                            setPrinterScanStatus("idle");
                          }, 5000);
                        }}
                        className="w-full bg-indigo-600 text-white font-medium py-3 rounded-xl hover:bg-indigo-700 transition-colors"
                      >
                        Find Local Printers & Scan
                      </button>
                    </>
                  )}
                  {printerScanStatus === "connecting" && (
                    <>
                      <Loader2 className="w-16 h-16 text-indigo-500 animate-spin mb-4" />
                      <p className="text-slate-600 dark:text-slate-400 text-sm font-medium">
                        Searching network for printers (IPP/eSCL)...
                      </p>
                    </>
                  )}
                  {printerScanStatus === "scanning" && (
                    <>
                      <ScanLine className="w-16 h-16 text-indigo-500 animate-pulse mb-4" />
                      <p className="text-slate-600 dark:text-slate-400 text-sm font-medium">
                        Scanning document from flatbed...
                      </p>
                    </>
                  )}
                </div>
              </div>
            </motion.div>
          )}
        </AnimatePresence>

        {/* Error Modal */}
        <AnimatePresence>
          {errorInfo && (
            <motion.div
              initial={{ opacity: 0 }}
              animate={{ opacity: 1 }}
              exit={{ opacity: 0 }}
              className="fixed inset-0 z-50 flex items-center justify-center bg-slate-900/50 backdrop-blur-sm p-4"
            >
              <motion.div
                initial={{ scale: 0.95, opacity: 0 }}
                animate={{ scale: 1, opacity: 1 }}
                exit={{ scale: 0.95, opacity: 0 }}
                className="bg-white rounded-2xl shadow-xl max-w-md w-full p-6"
              >
                <div className="flex items-center gap-3 text-red-600 mb-4">
                  <AlertCircle className="w-8 h-8" />
                  <h3 className="text-xl font-bold">{errorInfo.title}</h3>
                </div>
                <p className="text-slate-600 mb-6">{errorInfo.message}</p>
                <div className="bg-slate-50 p-4 rounded-xl mb-6">
                  <h4 className="font-semibold text-sm text-slate-700 mb-2">
                    Suggested Solutions:
                  </h4>
                  <ul className="list-disc pl-5 text-sm text-slate-600 space-y-1">
                    {errorInfo.solutions.map((sol, i) => (
                      <li key={i}>{sol}</li>
                    ))}
                  </ul>
                </div>
                <div className="flex justify-end">
                  <button
                    onClick={() => setErrorInfo(null)}
                    className="px-6 py-2 bg-slate-900 text-white font-medium rounded-xl hover:bg-slate-800 transition-colors"
                  >
                    Dismiss
                  </button>
                </div>
              </motion.div>
            </motion.div>
          )}
        </AnimatePresence>

        {/* Export Modal */}
        <AnimatePresence>
          {showSessionsModal && (
            <motion.div
              initial={{ opacity: 0 }}
              animate={{ opacity: 1 }}
              exit={{ opacity: 0 }}
              className="fixed inset-0 z-50 flex items-center justify-center bg-slate-900/50 backdrop-blur-sm p-4"
            >
              <motion.div
                initial={{ scale: 0.95, opacity: 0, y: 20 }}
                animate={{ scale: 1, opacity: 1, y: 0 }}
                exit={{ scale: 0.95, opacity: 0, y: 20 }}
                className="bg-white dark:bg-slate-800 rounded-2xl shadow-2xl w-full max-w-lg flex flex-col overflow-hidden max-h-[80vh]"
              >
                <div className="p-6 border-b border-slate-100 dark:border-slate-700 flex justify-between items-center bg-slate-50 dark:bg-slate-800/50">
                  <h2 className="text-xl font-bold flex items-center gap-2 dark:text-white">
                    <Bookmark className="w-5 h-5 text-indigo-600" /> Saved
                    Sessions
                  </h2>
                  <button
                    onClick={() => setShowSessionsModal(false)}
                    className="p-2 hover:bg-slate-200 dark:hover:bg-slate-700 rounded-full transition-colors"
                  >
                    <X className="w-5 h-5 text-slate-500 dark:text-slate-400" />
                  </button>
                </div>
                <div className="p-6 overflow-y-auto flex-1">
                  {savedSessions.length === 0 ? (
                    <div className="text-center py-8 text-slate-500 dark:text-slate-400">
                      <Bookmark className="w-12 h-12 mx-auto mb-3 opacity-20" />
                      <p>No saved sessions yet.</p>
                      <p className="text-sm mt-1">
                        Save your current setup to quickly load it later.
                      </p>
                    </div>
                  ) : (
                    <div className="space-y-3">
                      {savedSessions.map((session) => (
                        <div
                          key={session.id}
                          className="p-4 border border-slate-200 dark:border-slate-700 rounded-xl hover:border-indigo-300 dark:hover:border-indigo-500 transition-colors bg-white dark:bg-slate-800 group"
                        >
                          <div className="flex justify-between items-start mb-2">
                            <div>
                              <h3 className="font-semibold text-slate-900 dark:text-white">
                                {session.name}
                              </h3>
                              <p className="text-xs text-slate-500 dark:text-slate-400">
                                {new Date(session.timestamp).toLocaleString()}
                              </p>
                            </div>
                            <div className="flex gap-2">
                              <button
                                onClick={() => loadSession(session)}
                                className="px-3 py-1.5 bg-indigo-50 text-indigo-600 dark:bg-indigo-500/10 dark:text-indigo-400 rounded-lg hover:bg-indigo-100 dark:hover:bg-indigo-500/20 transition-colors text-sm font-medium"
                              >
                                Load
                              </button>
                              <button
                                onClick={() => deleteSession(session.id)}
                                className="p-1.5 text-slate-400 hover:text-red-600 hover:bg-red-50 dark:hover:bg-red-500/10 rounded-lg transition-colors"
                              >
                                <Trash2 className="w-4 h-4" />
                              </button>
                            </div>
                          </div>
                          <div className="flex flex-wrap gap-1 mt-2">
                            {session.selectedTypes.map((type) => (
                              <span
                                key={type}
                                className="text-[10px] bg-slate-100 dark:bg-slate-700 text-slate-600 dark:text-slate-300 px-2 py-0.5 rounded-md uppercase"
                              >
                                {type}
                              </span>
                            ))}
                            <span className="text-[10px] bg-slate-100 dark:bg-slate-700 text-slate-600 dark:text-slate-300 px-2 py-0.5 rounded-md">
                              {session.inputs.length} inputs
                            </span>
                          </div>
                        </div>
                      ))}
                    </div>
                  )}
                </div>
              </motion.div>
            </motion.div>
          )}
        </AnimatePresence>

        {/* Preview Modal */}
        <AnimatePresence>
          {previewItems && (
            <motion.div
              initial={{ opacity: 0 }}
              animate={{ opacity: 1 }}
              exit={{ opacity: 0 }}
              className="fixed inset-0 z-50 flex items-center justify-center bg-slate-900/50 backdrop-blur-sm p-4"
            >
              <motion.div
                initial={{ scale: 0.95, opacity: 0, y: 20 }}
                animate={{ scale: 1, opacity: 1, y: 0 }}
                exit={{ scale: 0.95, opacity: 0, y: 20 }}
                className="bg-white rounded-2xl shadow-2xl w-full max-w-md max-h-[90vh] flex flex-col overflow-hidden"
              >
                <div className="p-6 border-b border-slate-100 flex justify-between items-center bg-slate-50">
                  <h2 className="text-2xl font-bold flex items-center gap-2">
                    <Eye className="w-6 h-6 text-indigo-600" /> Document Preview
                  </h2>
                  <button
                    onClick={() => setPreviewItems(null)}
                    className="p-2 hover:bg-slate-200 rounded-full transition-colors"
                  >
                    <X className="w-5 h-5 text-slate-500" />
                  </button>
                </div>
                <div className="p-6 overflow-y-auto flex-1 bg-slate-100 space-y-8 custom-scrollbar">
                  {previewItems.map((item, idx) => (
                    <div
                      key={idx}
                      className="bg-white rounded-xl shadow-sm border border-slate-200 overflow-hidden relative"
                    >
                      <div className="bg-slate-50 px-4 py-3 border-b border-slate-200 font-semibold text-slate-700 flex items-center justify-between capitalize">
                        <div className="flex items-center gap-2">
                          {item.type === "excel" && (
                            <FileSpreadsheet className="w-5 h-5 text-emerald-500" />
                          )}
                          {item.type === "ppt" && (
                            <Presentation className="w-5 h-5 text-orange-500" />
                          )}
                          {item.type === "word" && (
                            <FileText className="w-5 h-5 text-blue-500" />
                          )}
                          {item.type === "pdf" && (
                            <FileIcon className="w-5 h-5 text-red-500" />
                          )}
                          {item.type === "html" && (
                            <FileCode className="w-5 h-5 text-slate-700" />
                          )}
                          {item.type === "analysis" && (
                            <PieChart className="w-5 h-5 text-purple-600" />
                          )}
                          {item.type === "image" && (
                            <ImageIcon className="w-5 h-5 text-pink-600" />
                          )}
                          {item.type} Preview
                        </div>
                        <button
                          onClick={() => {
                            let contentToCopy = "";
                            if (
                              item.type === "html" ||
                              item.type === "analysis" ||
                              item.type === "word"
                            ) {
                              contentToCopy =
                                typeof item.parsedData === "string"
                                  ? item.parsedData
                                  : JSON.stringify(item.parsedData, null, 2);
                            } else if (item.type === "excel") {
                              const rows = Array.isArray(item.parsedData)
                                ? item.parsedData
                                : item.parsedData?.data || [];
                              contentToCopy = JSON.stringify(rows, null, 2);
                            } else {
                              contentToCopy = JSON.stringify(
                                item.parsedData,
                                null,
                                2,
                              );
                            }
                            navigator.clipboard.writeText(contentToCopy);
                            alert("Content copied to clipboard!");
                          }}
                          className="flex items-center gap-1 px-2 py-1 text-xs font-medium text-slate-600 bg-slate-200 hover:bg-slate-300 rounded transition-colors"
                          title="Copy Content"
                        >
                          <Copy className="w-3 h-3" /> Copy
                        </button>
                      </div>
                      <div className="p-6">
                        {item.type === "excel" && (
                          <div className="space-y-6">
                            <div className="overflow-x-auto">
                              <table className="w-full text-sm text-left border-collapse">
                                <thead className="text-xs uppercase bg-slate-50 text-slate-700">
                                  <tr>
                                    {Object.keys(
                                      (Array.isArray(item.parsedData)
                                        ? item.parsedData
                                        : item.parsedData?.data || [])[0] || {},
                                    ).map((k) => (
                                      <th
                                        key={k}
                                        className="px-6 py-3 border border-slate-200"
                                      >
                                        {k}
                                      </th>
                                    ))}
                                  </tr>
                                </thead>
                                <tbody className="bg-white text-slate-900">
                                  {(Array.isArray(item.parsedData)
                                    ? item.parsedData
                                    : item.parsedData?.data || []
                                  )
                                    .slice(0, 5)
                                    .map((row: any, i: number) => (
                                      <tr
                                        key={i}
                                        className="border-b border-slate-200"
                                      >
                                        {Object.values(row || {}).map(
                                          (v: any, j: number) => (
                                            <td
                                              key={j}
                                              className="px-6 py-4 border border-slate-200"
                                            >
                                              {typeof v === "object"
                                                ? v?.formula ||
                                                  JSON.stringify(v)
                                                : v}
                                            </td>
                                          ),
                                        )}
                                      </tr>
                                    ))}
                                </tbody>
                              </table>
                              {(Array.isArray(item.parsedData)
                                ? item.parsedData
                                : item.parsedData?.data || []
                              ).length > 5 && (
                                <div className="text-center text-xs text-slate-400 mt-4">
                                  Showing 5 of{" "}
                                  {
                                    (Array.isArray(item.parsedData)
                                      ? item.parsedData
                                      : item.parsedData?.data || []
                                    ).length
                                  }{" "}
                                  rows...
                                </div>
                              )}
                            </div>
                            {!Array.isArray(item.parsedData) &&
                              item.parsedData.analysis && (
                                <div className="bg-indigo-50 rounded-xl p-6 border border-indigo-100">
                                  <h4 className="font-semibold text-indigo-900 mb-3 flex items-center gap-2">
                                    <Sparkles className="w-5 h-5 text-indigo-600" />
                                    Data Analysis & Insights
                                  </h4>
                                  <div className="prose prose-sm prose-indigo max-w-none text-indigo-800">
                                    <Markdown>
                                      {item.parsedData.analysis}
                                    </Markdown>
                                  </div>
                                </div>
                              )}
                          </div>
                        )}
                        {(item.type === "word" || item.type === "pdf") && (
                          <div className="flex flex-col md:flex-row gap-6">
                            {!(item.parsedData || []).every(
                              (sec: any) =>
                                !sec.title && !(sec.paragraphs?.length > 0),
                            ) && (
                              <div className="w-full md:w-1/3 border-r border-slate-200 pr-4">
                                <h3 className="font-semibold text-slate-700 mb-4 text-sm uppercase tracking-wider">
                                  Document Outline
                                </h3>
                                <ul className="space-y-2 text-sm">
                                  {(item.parsedData || []).map(
                                    (sec: any, i: number) => (
                                      <li
                                        key={i}
                                        className="text-slate-600 hover:text-indigo-600 cursor-pointer truncate"
                                      >
                                        • {sec.title || `Section ${i + 1}`}
                                      </li>
                                    ),
                                  )}
                                </ul>
                              </div>
                            )}
                            <div className="w-full space-y-6 text-slate-800">
                              {(item.parsedData || [])
                                .slice(0, 3)
                                .map((sec: any, i: number) => (
                                  <div key={i}>
                                    {sec.title && (
                                      <h1 className="font-bold mb-4 text-xl">
                                        {sec.title}
                                      </h1>
                                    )}
                                    <div className="space-y-4">
                                      {(sec.paragraphs || []).map(
                                        (p: string, j: number) => (
                                          <p key={j}>{p}</p>
                                        ),
                                      )}
                                    </div>
                                    {sec.imageGrid && item.imageUrl && (
                                      <div className="mt-6 border border-slate-200 p-4 rounded-xl bg-slate-50 overflow-x-auto">
                                        <p className="text-sm font-semibold text-slate-700 mb-3">
                                          Generated Image Grid:{" "}
                                          {sec.imageGrid.columns}x
                                          {sec.imageGrid.rows}
                                        </p>
                                        <div
                                          className="grid gap-2"
                                          style={{
                                            gridTemplateColumns: `repeat(${sec.imageGrid.columns}, minmax(0, 1fr))`,
                                          }}
                                        >
                                          {Array.from({
                                            length: Math.min(
                                              sec.imageGrid.columns *
                                                sec.imageGrid.rows,
                                              24,
                                            ),
                                          }).map((_, idx) => (
                                            <img
                                              key={idx}
                                              src={item.imageUrl}
                                              alt="grid item"
                                              style={{
                                                aspectRatio: `${sec.imageGrid.widthCm}/${sec.imageGrid.heightCm}`,
                                              }}
                                              className="w-full h-auto object-cover rounded shadow-sm border border-slate-300"
                                            />
                                          ))}
                                        </div>
                                        {sec.imageGrid.columns *
                                          sec.imageGrid.rows >
                                          24 && (
                                          <p className="text-xs text-center text-slate-500 mt-3">
                                            Showing 24 of{" "}
                                            {sec.imageGrid.columns *
                                              sec.imageGrid.rows}{" "}
                                            images
                                          </p>
                                        )}
                                      </div>
                                    )}
                                  </div>
                                ))}
                              {item.parsedData.length > 3 && (
                                <div className="text-center text-xs text-slate-400 mt-4">
                                  Showing 3 of {item.parsedData.length}{" "}
                                  sections...
                                </div>
                              )}
                            </div>
                          </div>
                        )}
                        {item.type === "ppt" && (
                          <div className="grid grid-cols-1 md:grid-cols-2 gap-4">
                            {(item.parsedData || [])
                              .slice(0, 4)
                              .map((slide: any, i: number) => (
                                <div
                                  key={i}
                                  className="border border-slate-200 rounded-lg p-4 aspect-video flex flex-col bg-slate-50 overflow-hidden relative"
                                >
                                  {slide.title && (
                                    <h3 className="font-bold mb-2 text-lg text-slate-800">
                                      {slide.title}
                                    </h3>
                                  )}
                                  <div className="flex-1 flex gap-4 overflow-hidden">
                                    {slide.content &&
                                      slide.content.length > 0 && (
                                        <ul
                                          className="list-disc pl-5 text-slate-600 space-y-1 flex-1 overflow-hidden"
                                          style={{ minWidth: "50%" }}
                                        >
                                          {(slide.content || []).map(
                                            (c: string, j: number) => (
                                              <li key={j}>{c}</li>
                                            ),
                                          )}
                                        </ul>
                                      )}
                                    {slide.generatedImageUrl && (
                                      <div
                                        className="flex-1 flex rounded overflow-hidden border border-slate-200 bg-black/5"
                                        style={{ minWidth: "40%" }}
                                      >
                                        <img
                                          src={slide.generatedImageUrl}
                                          alt="slide visual"
                                          className="w-full h-full object-contain"
                                        />
                                      </div>
                                    )}
                                  </div>
                                  {slide.imageGrid && item.imageUrl && (
                                    <div className="mt-2 flex-1 flex flex-col justify-center border border-slate-200 p-2 rounded bg-white overflow-hidden">
                                      <div
                                        className="grid gap-1"
                                        style={{
                                          gridTemplateColumns: `repeat(${slide.imageGrid.columns}, minmax(0, 1fr))`,
                                        }}
                                      >
                                        {Array.from({
                                          length: Math.min(
                                            slide.imageGrid.columns *
                                              slide.imageGrid.rows,
                                            12,
                                          ),
                                        }).map((_, idx) => (
                                          <img
                                            key={idx}
                                            src={item.imageUrl}
                                            alt="grid item"
                                            style={{
                                              aspectRatio: `${slide.imageGrid.widthCm}/${slide.imageGrid.heightCm}`,
                                            }}
                                            className="w-full h-auto object-cover rounded-sm shadow-sm border border-slate-300"
                                          />
                                        ))}
                                      </div>
                                    </div>
                                  )}
                                </div>
                              ))}
                          </div>
                        )}
                        {item.type === "html" && (
                          <div className="border border-slate-200 rounded-lg p-4 bg-slate-50 max-h-64 overflow-y-auto">
                            <div
                              dangerouslySetInnerHTML={{
                                __html: item.parsedData,
                              }}
                            />
                          </div>
                        )}
                        {item.type === "analysis" && (
                          <div className="border border-slate-200 rounded-lg p-4 bg-slate-50 max-h-64 overflow-y-auto">
                            <div className="prose prose-sm prose-slate max-w-none">
                              <Markdown>{item.parsedData}</Markdown>
                            </div>
                          </div>
                        )}
                        {item.type === "image" && item.parsedData && (
                          <div className="border border-slate-200 rounded-lg p-4 bg-slate-50 flex items-center justify-center">
                            <img
                              src={item.parsedData}
                              alt="Generated visual"
                              className="w-full h-auto max-h-[60vh] object-contain rounded-md shadow-sm"
                            />
                          </div>
                        )}
                      </div>
                    </div>
                  ))}
                </div>
                <div className="p-6 border-t border-slate-100 dark:border-slate-800 bg-white dark:bg-slate-900 flex flex-col gap-4">
                  <div className="flex justify-center gap-2 pb-4 border-b border-slate-100 dark:border-slate-800">
                    <button
                      onClick={() => {
                        const content = previewItems
                          .map((item) =>
                            JSON.stringify(item.parsedData, null, 2),
                          )
                          .join("\n\n");
                        navigator.clipboard.writeText(content);
                        alert("Content copied to clipboard!");
                      }}
                      className="flex items-center gap-1 px-4 py-2 text-sm font-medium text-slate-600 dark:text-slate-300 hover:bg-slate-100 dark:hover:bg-slate-800 rounded-lg transition-colors"
                    >
                      <Copy className="w-4 h-4" /> Copy
                    </button>
                    <button
                      onClick={() => {
                        if (navigator.share) {
                          navigator
                            .share({
                              title: "Edoc Generated Document",
                              text: "Check out this document generated by Edoc AI.",
                            })
                            .catch(console.error);
                        } else {
                          alert(
                            "Sharing is not supported on this device/browser.",
                          );
                        }
                      }}
                      className="flex items-center gap-1 px-4 py-2 text-sm font-medium text-slate-600 dark:text-slate-300 hover:bg-slate-100 dark:hover:bg-slate-800 rounded-lg transition-colors"
                    >
                      <Share2 className="w-4 h-4" /> Share
                    </button>
                    <button
                      onClick={() => {
                        const printWindow = window.open("", "_blank");
                        if (printWindow) {
                          printWindow.document.write(
                            "<html><head><title>Print Document</title><style>body{font-family:sans-serif;padding:20px;color:#333;line-height:1.6}table{width:100%;border-collapse:collapse;margin-top:20px}th,td{border:1px solid #ccc;padding:10px;text-align:left}h1{color:#1a365d;border-bottom:2px solid #e2e8f0;padding-bottom:10px}h2{color:#2d3748;margin-top:30px}.image-grid{display:grid;gap:10px;margin-top:20px}.grid-img{width:100%;height:auto;object-fit:cover}</style></head><body>",
                          );

                          previewItems.forEach((item) => {
                            printWindow.document.write(
                              `<h1>${item.type.toUpperCase()} Document</h1>`,
                            );

                            if (item.type === "excel") {
                              const data = Array.isArray(item.parsedData)
                                ? item.parsedData
                                : item.parsedData?.data || [];
                              if (data.length > 0) {
                                printWindow.document.write(
                                  "<table><thead><tr>",
                                );
                                Object.keys(data[0] || {}).forEach((k) =>
                                  printWindow.document.write(`<th>${k}</th>`),
                                );
                                printWindow.document.write(
                                  "</tr></thead><tbody>",
                                );
                                data.forEach((row: any) => {
                                  printWindow.document.write("<tr>");
                                  Object.values(row || {}).forEach((v: any) => {
                                    printWindow.document.write(
                                      `<td>${typeof v === "object" ? v?.formula || JSON.stringify(v) : v}</td>`,
                                    );
                                  });
                                  printWindow.document.write("</tr>");
                                });
                                printWindow.document.write("</tbody></table>");
                              }
                              if (
                                !Array.isArray(item.parsedData) &&
                                item.parsedData.analysis
                              ) {
                                printWindow.document.write(
                                  `<h2>Analysis</h2><p>${item.parsedData.analysis.replace(/\n/g, "<br>")}</p>`,
                                );
                              }
                            } else if (
                              item.type === "word" ||
                              item.type === "pdf"
                            ) {
                              (item.parsedData || []).forEach((sec: any) => {
                                if (sec.title)
                                  printWindow.document.write(
                                    `<h2>${sec.title}</h2>`,
                                  );
                                if (sec.paragraphs) {
                                  sec.paragraphs.forEach((p: string) =>
                                    printWindow.document.write(`<p>${p}</p>`),
                                  );
                                }
                                if (
                                  sec.table &&
                                  sec.table.headers &&
                                  sec.table.rows
                                ) {
                                  printWindow.document.write(
                                    "<table><thead><tr>",
                                  );
                                  sec.table.headers.forEach((h: string) =>
                                    printWindow.document.write(`<th>${h}</th>`),
                                  );
                                  printWindow.document.write(
                                    "</tr></thead><tbody>",
                                  );
                                  sec.table.rows.forEach((row: string[]) => {
                                    printWindow.document.write("<tr>");
                                    row.forEach((cell: string) =>
                                      printWindow.document.write(
                                        `<td>${cell}</td>`,
                                      ),
                                    );
                                    printWindow.document.write("</tr>");
                                  });
                                  printWindow.document.write(
                                    "</tbody></table>",
                                  );
                                }
                                if (sec.imageGrid && item.imageUrl) {
                                  printWindow.document.write(
                                    `<div class="image-grid" style="grid-template-columns: repeat(${sec.imageGrid.columns}, minmax(0, 1fr))">`,
                                  );
                                  for (
                                    let i = 0;
                                    i <
                                    sec.imageGrid.columns * sec.imageGrid.rows;
                                    i++
                                  ) {
                                    printWindow.document.write(
                                      `<img src="${item.imageUrl}" style="aspect-ratio: ${sec.imageGrid.widthCm}/${sec.imageGrid.heightCm}" class="grid-img"/>`,
                                    );
                                  }
                                  printWindow.document.write(`</div>`);
                                }
                              });
                            } else if (item.type === "ppt") {
                              (item.parsedData || []).forEach((slide: any) => {
                                printWindow.document.write(
                                  `<div style="border:1px solid #ccc;padding:20px;margin-bottom:20px;border-radius:8px;break-inside:avoid;">`,
                                );
                                if (slide.title)
                                  printWindow.document.write(
                                    `<h2>${slide.title}</h2>`,
                                  );
                                if (slide.content) {
                                  printWindow.document.write("<ul>");
                                  slide.content.forEach((c: string) =>
                                    printWindow.document.write(`<li>${c}</li>`),
                                  );
                                  printWindow.document.write("</ul>");
                                }
                                if (slide.generatedImageUrl) {
                                  printWindow.document.write(
                                    `<img src="${slide.generatedImageUrl}" style="max-height:300px;margin-top:20px;" />`,
                                  );
                                }
                                printWindow.document.write(`</div>`);
                              });
                            } else if (item.type === "html") {
                              printWindow.document.write(
                                `<div>${item.parsedData}</div>`,
                              );
                            } else if (item.type === "analysis") {
                              printWindow.document.write(
                                `<div style="white-space: pre-wrap;">${item.parsedData}</div>`,
                              );
                            } else if (
                              item.type === "image" &&
                              item.parsedData
                            ) {
                              printWindow.document.write(
                                `<img src="${item.parsedData}" style="max-width:100%;height:auto;"/>`,
                              );
                            }
                          });

                          printWindow.document.write("</body></html>");
                          printWindow.document.close();

                          // Wait for images to load before printing
                          setTimeout(() => {
                            printWindow.print();
                          }, 500);
                        }
                      }}
                      className="flex items-center gap-1 px-4 py-2 text-sm font-medium text-slate-600 dark:text-slate-300 hover:bg-slate-100 dark:hover:bg-slate-800 rounded-lg transition-colors"
                    >
                      <Printer className="w-4 h-4" /> Print
                    </button>
                  </div>
                  <div className="flex justify-end gap-3">
                    <button
                      onClick={() => setPreviewItems(null)}
                      className="px-6 py-3 text-slate-600 dark:text-slate-300 font-medium hover:bg-slate-100 dark:hover:bg-slate-800 rounded-xl transition-colors"
                    >
                      Cancel
                    </button>
                    <button
                      onClick={handleDownloadFromPreview}
                      className="px-8 py-3 bg-indigo-600 text-white font-semibold rounded-xl hover:bg-indigo-700 transition-colors flex items-center gap-2 shadow-sm"
                    >
                      <Download className="w-5 h-5" /> Download All Documents
                    </button>
                  </div>
                </div>
              </motion.div>
            </motion.div>
          )}
        </AnimatePresence>

        {/* Settings Sidebar Modal */}
        <AnimatePresence>
          {isSettingsMenuOpen && (
            <>
              <motion.div
                initial={{ opacity: 0 }}
                animate={{ opacity: 1 }}
                exit={{ opacity: 0 }}
                onClick={() => setIsSettingsMenuOpen(false)}
                className="fixed inset-0 bg-slate-900/50 backdrop-blur-sm z-40"
              />
              <motion.div
                initial={{ x: "100%" }}
                animate={{ x: 0 }}
                exit={{ x: "100%" }}
                transition={{ type: "spring", bounce: 0, duration: 0.3 }}
                className="fixed inset-y-0 right-0 w-full max-w-md bg-white dark:bg-slate-900 shadow-2xl z-50 flex flex-col"
              >
                <div className="p-4 border-b border-slate-200 dark:border-slate-800 flex items-center justify-between bg-slate-50 dark:bg-slate-800/50">
                  <h2 className="font-semibold text-lg flex items-center gap-2 dark:text-slate-100">
                    <Settings className="w-5 h-5 text-indigo-600 dark:text-indigo-400" />{" "}
                    Settings
                  </h2>
                  <button
                    onClick={() => setIsSettingsMenuOpen(false)}
                    className="p-2 hover:bg-slate-200 dark:hover:bg-slate-700 rounded-full transition-colors"
                  >
                    <X className="w-5 h-5 text-slate-500 dark:text-slate-400" />
                  </button>
                </div>

                <div className="flex-1 overflow-y-auto p-6 space-y-8 custom-scrollbar">
                  {/* Profile Section */}
                  {currentUser ? (
                    <div className="pb-6 border-b border-slate-200 dark:border-slate-800">
                      <div className="flex items-center justify-between mb-4">
                        <h3 className="text-sm font-semibold text-slate-500 dark:text-slate-400 uppercase tracking-wider flex items-center gap-2">
                          <User className="w-4 h-4" /> Account
                        </h3>
                        <button
                          onClick={() => {
                            setIsProfileModalOpen(true);
                          }}
                          className="text-xs text-indigo-600 hover:text-indigo-700 font-medium"
                        >
                          View Profile
                        </button>
                      </div>
                      <div
                        className="flex items-center gap-3 mb-4 p-3 bg-slate-50 dark:bg-slate-800/50 rounded-xl cursor-pointer hover:bg-slate-100 dark:hover:bg-slate-800 transition-colors"
                        onClick={() => {
                          setIsProfileModalOpen(true);
                        }}
                      >
                        <div className="w-10 h-10 rounded-full bg-indigo-100 dark:bg-indigo-900/50 flex items-center justify-center overflow-hidden border border-indigo-200 dark:border-indigo-800">
                          {currentUser.photoURL ? (
                            <img src={currentUser.photoURL} alt="User" />
                          ) : (
                            <User className="w-5 h-5 text-indigo-500 dark:text-indigo-400" />
                          )}
                        </div>
                        <div className="flex flex-col flex-1 overflow-hidden">
                          <span className="text-sm font-semibold truncate dark:text-slate-200 text-slate-800">
                            {profileName ||
                              currentUser.displayName ||
                              currentUser.email?.split("@")[0] ||
                              "User"}
                          </span>
                          <span className="text-xs text-slate-500 dark:text-slate-400 truncate">
                            {currentUser.email}
                          </span>
                        </div>
                      </div>
                      <button
                        onClick={() => {
                          signOut(auth);
                          setIsSettingsMenuOpen(false);
                        }}
                        className="w-full flex items-center gap-3 px-3 py-2.5 text-sm font-medium text-red-600 dark:text-red-400 hover:bg-red-50 dark:hover:bg-red-900/20 rounded-lg transition-colors border border-transparent shadow-sm"
                      >
                        <LogOut className="w-4 h-4" /> Sign Out
                      </button>
                    </div>
                  ) : (
                    <div className="pb-6 border-b border-slate-200 dark:border-slate-800">
                      <button
                        onClick={() => {
                          handleLogin();
                          setIsSettingsMenuOpen(false);
                        }}
                        className="w-full py-2.5 bg-indigo-600 text-white font-medium rounded-lg hover:bg-indigo-700 transition-colors"
                      >
                        Sign In for Cloud Sync
                      </button>
                    </div>
                  )}

                  {/* Workspace & Display */}
                  <div>
                    <h3 className="text-sm font-semibold text-slate-500 dark:text-slate-400 uppercase tracking-wider mb-4">
                      Workspace
                    </h3>
                    <div className="space-y-2">
                      <button
                        onClick={saveCurrentSession}
                        className="w-full flex items-center gap-3 text-sm font-medium text-slate-700 dark:text-slate-300 hover:text-indigo-600 dark:hover:text-indigo-400 transition-colors p-2.5 rounded-lg hover:bg-slate-50 dark:hover:bg-slate-800/50 group"
                      >
                        <Save className="w-4 h-4 text-slate-400 group-hover:text-indigo-500" />{" "}
                        Save Current Session
                      </button>
                      <button
                        onClick={() => {
                          setShowSessionsModal(true);
                        }}
                        className="w-full flex items-center gap-3 text-sm font-medium text-slate-700 dark:text-slate-300 hover:text-indigo-600 dark:hover:text-indigo-400 transition-colors p-2.5 rounded-lg hover:bg-slate-50 dark:hover:bg-slate-800/50 group"
                      >
                        <Bookmark className="w-4 h-4 text-slate-400 group-hover:text-indigo-500" />{" "}
                        Load Saved Sessions
                      </button>
                      <button
                        onClick={() => setIsDarkMode(!isDarkMode)}
                        className="w-full flex items-center gap-3 text-sm font-medium text-slate-700 dark:text-slate-300 hover:text-indigo-600 dark:hover:text-indigo-400 transition-colors p-2.5 rounded-lg hover:bg-slate-50 dark:hover:bg-slate-800/50 group"
                      >
                        {isDarkMode ? (
                          <Sun className="w-4 h-4 text-amber-500" />
                        ) : (
                          <Moon className="w-4 h-4 text-slate-400 group-hover:text-indigo-500" />
                        )}{" "}
                        {isDarkMode ? "Light Mode" : "Dark Mode"}
                      </button>
                    </div>
                  </div>

                  {/* History */}
                  <div className="pt-6 border-t border-slate-200 dark:border-slate-800">
                    <div className="flex items-end justify-between mb-4 gap-4">
                      <h3 className="text-lg font-semibold flex items-center gap-2 shrink-0">
                        <Clock className="w-5 h-5 text-slate-500" />
                        History
                      </h3>
                      <div className="flex-1 relative max-w-[200px]">
                        <Search className="w-4 h-4 absolute left-3 top-1/2 -translate-y-1/2 text-slate-400" />
                        <input
                          type="text"
                          placeholder="Search..."
                          value={searchQuery}
                          onChange={(e) => setSearchQuery(e.target.value)}
                          className="w-full pl-9 pr-4 py-1.5 bg-slate-100 dark:bg-slate-800 border-transparent focus:border-indigo-500 focus:bg-white dark:focus:bg-slate-900 border rounded-full text-sm outline-none transition-all dark:text-slate-200"
                        />
                        {searchQuery && (
                          <button
                            onClick={() => setSearchQuery("")}
                            className="absolute right-3 top-1/2 -translate-y-1/2 text-slate-400 hover:text-slate-600"
                          >
                            <X className="w-3.5 h-3.5" />
                          </button>
                        )}
                      </div>
                    </div>

                    {paginatedGroups.length === 0 ? (
                      <div className="text-center py-10 px-4 border-2 border-dashed border-slate-100 rounded-xl">
                        <p className="text-slate-500 text-sm">
                          No history yet. Generate a document to see it here.
                        </p>
                      </div>
                    ) : (
                      <div className="space-y-3 min-h-[300px]">
                        {paginatedGroups.map((group) => {
                          const latest = group[0];
                          const hasVersions = group.length > 1;
                          return (
                            <div
                              key={latest.groupId}
                              className={`border rounded-xl overflow-hidden transition-colors ${activeGroupId === latest.groupId ? "border-indigo-300 ring-1 ring-indigo-300" : "border-slate-200"}`}
                            >
                              <HistoryItemRow item={latest} isLatest={true} />

                              {hasVersions && (
                                <div className="bg-slate-50 border-t border-slate-100">
                                  <button
                                    onClick={() =>
                                      setActiveGroupId(
                                        activeGroupId === latest.groupId
                                          ? null
                                          : latest.groupId,
                                      )
                                    }
                                    className="w-full px-4 py-2 text-xs font-medium text-slate-500 hover:text-indigo-600 flex items-center justify-center gap-1 transition-colors"
                                  >
                                    {activeGroupId === latest.groupId ? (
                                      <>
                                        <ChevronUp className="w-3 h-3" /> Hide{" "}
                                        {group.length - 1} earlier versions
                                      </>
                                    ) : (
                                      <>
                                        <ChevronDown className="w-3 h-3" /> Show{" "}
                                        {group.length - 1} earlier versions
                                      </>
                                    )}
                                  </button>

                                  <AnimatePresence>
                                    {activeGroupId === latest.groupId && (
                                      <motion.div
                                        initial={{ height: 0, opacity: 0 }}
                                        animate={{ height: "auto", opacity: 1 }}
                                        exit={{ height: 0, opacity: 0 }}
                                        className="overflow-hidden"
                                      >
                                        {group.slice(1).map((item) => (
                                          <HistoryItemRow
                                            key={item.id}
                                            item={item}
                                            isLatest={false}
                                          />
                                        ))}
                                      </motion.div>
                                    )}
                                  </AnimatePresence>
                                </div>
                              )}
                            </div>
                          );
                        })}
                      </div>
                    )}

                    {totalPages > 1 && (
                      <div className="flex items-center justify-between mt-4 pt-4 border-t border-slate-100 dark:border-slate-800">
                        <button
                          onClick={() =>
                            setCurrentPage((p) => Math.max(1, p - 1))
                          }
                          disabled={currentPage === 1}
                          className="p-1 rounded-lg hover:bg-slate-100 dark:hover:bg-slate-800 disabled:opacity-50"
                        >
                          <ChevronLeft className="w-5 h-5 text-slate-600 dark:text-slate-400" />
                        </button>
                        <span className="text-xs font-medium text-slate-500 dark:text-slate-400">
                          Page {currentPage} of {totalPages}
                        </span>
                        <button
                          onClick={() =>
                            setCurrentPage((p) => Math.min(totalPages, p + 1))
                          }
                          disabled={currentPage === totalPages}
                          className="p-1 rounded-lg hover:bg-slate-100 dark:hover:bg-slate-800 disabled:opacity-50"
                        >
                          <ChevronRight className="w-5 h-5 text-slate-600 dark:text-slate-400" />
                        </button>
                      </div>
                    )}
                  </div>

                  {/* Admin and External Links */}
                  <div className="pt-6 border-t border-slate-200 dark:border-slate-800">
                    <h3 className="text-sm font-semibold text-slate-500 dark:text-slate-400 uppercase tracking-wider mb-4">
                      About & Support
                    </h3>
                    <div className="grid grid-cols-2 gap-3 mb-4">
                      <a
                        href="https://policies.google.com/terms/generative-ai"
                        target="_blank"
                        rel="noopener noreferrer"
                        className="flex flex-col items-center justify-center p-3 rounded-xl bg-gradient-to-br from-indigo-50 to-purple-50 dark:from-indigo-900/20 dark:to-purple-900/20 border border-indigo-100 dark:border-indigo-800/50 hover:shadow-sm hover:scale-[1.02] transition-all group"
                      >
                        <div className="bg-white dark:bg-slate-800 p-2 rounded-full mb-2 shadow-sm group-hover:shadow text-indigo-500">
                          <FileText className="w-5 h-5" />
                        </div>
                        <span className="text-[10px] font-bold text-slate-700 dark:text-slate-300 text-center uppercase tracking-wide">
                          Gemini Terms
                        </span>
                      </a>

                      <a
                        href="https://policies.google.com/terms/generative-ai/use-policy"
                        target="_blank"
                        rel="noopener noreferrer"
                        className="flex flex-col items-center justify-center p-3 rounded-xl bg-gradient-to-br from-emerald-50 to-teal-50 dark:from-emerald-900/20 dark:to-teal-900/20 border border-emerald-100 dark:border-emerald-800/50 hover:shadow-sm hover:scale-[1.02] transition-all group"
                      >
                        <div className="bg-white dark:bg-slate-800 p-2 rounded-full mb-2 shadow-sm group-hover:shadow text-emerald-500">
                          <FileText className="w-5 h-5" />
                        </div>
                        <span className="text-[10px] font-bold text-slate-700 dark:text-slate-300 text-center uppercase tracking-wide">
                          AI Use Policy
                        </span>
                      </a>

                      <a
                        href="https://policies.google.com/privacy"
                        target="_blank"
                        rel="noopener noreferrer"
                        className="flex flex-col items-center justify-center p-3 rounded-xl bg-gradient-to-br from-sky-50 to-blue-50 dark:from-sky-900/20 dark:to-blue-900/20 border border-sky-100 dark:border-sky-800/50 hover:shadow-sm hover:scale-[1.02] transition-all col-span-2 group"
                      >
                        <div className="bg-white dark:bg-slate-800 p-2 rounded-full mb-2 shadow-sm group-hover:shadow text-sky-500">
                          <FileIcon className="w-5 h-5" />
                        </div>
                        <span className="text-[10px] font-bold text-slate-700 dark:text-slate-300 text-center uppercase tracking-wide">
                          Privacy Policy
                        </span>
                      </a>
                    </div>

                    <div className="space-y-2">
                      <button
                        onClick={() => {
                          setFeedbackModal({ isOpen: true, type: "Feedback" });
                        }}
                        className="w-full flex items-center justify-between text-sm font-medium text-slate-700 dark:text-slate-300 hover:text-indigo-600 dark:hover:text-indigo-400 transition-colors p-3 rounded-xl bg-slate-50 dark:bg-slate-800/50 border border-slate-200 dark:border-slate-700 hover:border-indigo-200 dark:hover:border-indigo-800"
                      >
                        <span className="flex items-center gap-3">
                          <MessageSquare className="w-4 h-4 text-indigo-500" />{" "}
                          Share Feedback
                        </span>
                        <ChevronRight className="w-4 h-4 text-slate-400" />
                      </button>
                      <button
                        onClick={() => {
                          setFeedbackModal({ isOpen: true, type: "Grievance" });
                        }}
                        className="w-full flex items-center justify-between text-sm font-medium text-red-600 dark:text-red-400 hover:text-red-700 dark:hover:text-red-300 transition-colors p-3 rounded-xl bg-slate-50 dark:bg-slate-800/50 border border-slate-200 dark:border-slate-700 hover:border-red-200 dark:hover:border-red-900/50"
                      >
                        <span className="flex items-center gap-3">
                          <AlertCircle className="w-4 h-4 text-red-500" />{" "}
                          Report Grievance
                        </span>
                        <ChevronRight className="w-4 h-4 text-slate-400" />
                      </button>
                      {currentUser?.email === "migamdoley80@gmail.com" && (
                        <button
                          onClick={() => {
                            setIsAdminPanelOpen(true);
                          }}
                          className="w-full mt-4 flex items-center justify-center text-xs font-semibold text-white bg-slate-900 dark:bg-slate-700 hover:bg-slate-800 dark:hover:bg-slate-600 transition-colors p-3 rounded-xl shadow-md"
                        >
                          <span className="flex items-center gap-2">
                            <Loader2
                              className="w-3.5 h-3.5 hidden" /* placeholder */
                            />{" "}
                            Access Admin Panel
                          </span>
                        </button>
                      )}
                    </div>
                  </div>
                </div>
              </motion.div>
            </>
          )}
        </AnimatePresence>

        {/* Login Modal */}
        <AnimatePresence>
          {loginModal.isOpen && (
            <>
              <motion.div
                initial={{ opacity: 0 }}
                animate={{ opacity: 1 }}
                exit={{ opacity: 0 }}
                className="fixed inset-0 bg-slate-900/50 backdrop-blur-sm z-50 flex items-center justify-center p-4"
              >
                <motion.div
                  initial={{ scale: 0.95, opacity: 0, y: 20 }}
                  animate={{ scale: 1, opacity: 1, y: 0 }}
                  exit={{ scale: 0.95, opacity: 0, y: 20 }}
                  className="bg-white dark:bg-slate-900 rounded-2xl shadow-xl w-full max-w-sm border border-slate-200 dark:border-slate-800 overflow-hidden"
                >
                  <div className="p-6 border-b border-slate-100 dark:border-slate-800 flex justify-between items-center text-center">
                    <h2 className="text-xl font-bold flex items-center gap-2 dark:text-slate-100 mx-auto">
                      {loginModal.isSignUp
                        ? "Create an Account"
                        : "Welcome Back"}
                    </h2>
                    <button
                      onClick={() =>
                        setLoginModal({ isOpen: false, isSignUp: false })
                      }
                      className="p-2 hover:bg-slate-200 dark:hover:bg-slate-800 rounded-full transition-colors absolute right-4"
                    >
                      <X className="w-5 h-5 text-slate-500" />
                    </button>
                  </div>

                  <div className="p-6 flex flex-col gap-4">
                    <button
                      onClick={async () => {
                        try {
                          const res = await signInWithPopup(
                            auth,
                            new GoogleAuthProvider(),
                          );
                          setLoginModal({ isOpen: false, isSignUp: false });
                          if (res.user.email === "migamdoley80@gmail.com") {
                            setIsAdminPanelOpen(true);
                          }
                        } catch (e: any) {
                          console.error(e);
                          if (
                            e.code === "auth/popup-blocked" ||
                            e.code === "auth/cancelled-popup-request"
                          ) {
                            alert(
                              "Popup blocked. Please try again, or open the app in a new tab to sign in.",
                            );
                          } else {
                            alert(e.message);
                          }
                        }
                      }}
                      className="w-full py-2.5 px-4 bg-white dark:bg-slate-800 border border-slate-300 dark:border-slate-700 hover:bg-slate-50 dark:hover:bg-slate-700 text-slate-700 dark:text-slate-200 font-medium rounded-xl transition-colors flex items-center justify-center gap-3"
                    >
                      <svg className="w-5 h-5" viewBox="0 0 24 24">
                        <path
                          fill="currentColor"
                          d="M22.56 12.25c0-.78-.07-1.53-.2-2.25H12v4.26h5.92c-.26 1.37-1.04 2.53-2.21 3.31v2.77h3.57c2.08-1.92 3.28-4.74 3.28-8.09z"
                        />
                        <path
                          fill="#34A853"
                          d="M12 23c2.97 0 5.46-.98 7.28-2.66l-3.57-2.77c-.98.66-2.23 1.06-3.71 1.06-2.86 0-5.29-1.93-6.16-4.53H2.18v2.84C3.99 20.53 7.7 23 12 23z"
                        />
                        <path
                          fill="#FBBC05"
                          d="M5.84 14.09c-.22-.66-.35-1.36-.35-2.09s.13-1.43.35-2.09V7.07H2.18C1.43 8.55 1 10.22 1 12s.43 3.45 1.18 4.93l2.85-2.22.81-.62z"
                        />
                        <path
                          fill="#EA4335"
                          d="M12 5.38c1.62 0 3.06.56 4.21 1.64l3.15-3.15C17.45 2.09 14.97 1 12 1 7.7 1 3.99 3.47 2.18 7.07l3.66 2.84c.87-2.6 3.3-4.53 6.16-4.53z"
                        />
                        <path fill="none" d="M1 1h22v22H1z" />
                      </svg>
                      Continue with Google
                    </button>

                    <div className="flex items-center gap-3 text-sm text-slate-500">
                      <div className="flex-1 h-px bg-slate-200 dark:bg-slate-700"></div>
                      <span>or</span>
                      <div className="flex-1 h-px bg-slate-200 dark:bg-slate-700"></div>
                    </div>

                    <input
                      type="email"
                      placeholder="Email Address (only @gmail.com)"
                      value={emailInput}
                      onChange={(e) => setEmailInput(e.target.value)}
                      className="w-full px-4 py-2 border border-slate-300 dark:border-slate-700 rounded-xl outline-none focus:ring-2 focus:ring-indigo-500 bg-white dark:bg-slate-800 text-slate-900 dark:text-slate-100"
                    />
                    <div className="relative w-full">
                      <input
                        type={showPassword ? "text" : "password"}
                        placeholder="Password"
                        value={pwdInput}
                        onChange={(e) => setPwdInput(e.target.value)}
                        className="w-full px-4 py-2 border border-slate-300 dark:border-slate-700 rounded-xl outline-none focus:ring-2 focus:ring-indigo-500 bg-white dark:bg-slate-800 text-slate-900 dark:text-slate-100 pr-10"
                      />
                      <button
                        onClick={() => setShowPassword(!showPassword)}
                        className="absolute right-3 top-1/2 -translate-y-1/2 text-slate-500 hover:text-slate-700 dark:text-slate-400 dark:hover:text-slate-200"
                      >
                        {showPassword ? (
                          <EyeOff className="w-4 h-4" />
                        ) : (
                          <Eye className="w-4 h-4" />
                        )}
                      </button>
                    </div>
                    <button
                      onClick={async () => {
                        if (!emailInput || !pwdInput)
                          return alert("Email and password required");
                        if (
                          loginModal.isSignUp &&
                          !emailInput.toLowerCase().endsWith("@gmail.com")
                        ) {
                          return alert(
                            "Only @gmail.com addresses are allowed to sign up.",
                          );
                        }
                        try {
                          let userEmail = "";
                          if (loginModal.isSignUp) {
                            const res = await createUserWithEmailAndPassword(
                              auth,
                              emailInput,
                              pwdInput,
                            );
                            userEmail = res.user.email || "";
                            // For new users without displayName, we could set one or just use email prefix
                          } else {
                            const res = await signInWithEmailAndPassword(
                              auth,
                              emailInput,
                              pwdInput,
                            );
                            userEmail = res.user.email || "";
                          }
                          setLoginModal({ isOpen: false, isSignUp: false });
                          setEmailInput("");
                          setPwdInput("");
                          if (userEmail === "migamdoley80@gmail.com") {
                            setIsAdminPanelOpen(true);
                          }
                        } catch (e: any) {
                          if (e.code === "auth/operation-not-allowed") {
                            alert(
                              "Email/Password accounts are not enabled on this server. Please sign in with Google.",
                            );
                          } else {
                            alert(e.message);
                          }
                        }
                      }}
                      className="w-full py-2.5 px-4 bg-indigo-600 hover:bg-indigo-700 text-white font-medium rounded-xl transition-colors"
                    >
                      {loginModal.isSignUp ? "Sign Up" : "Sign In"}
                    </button>

                    <div className="text-center mt-2 text-sm text-slate-600 dark:text-slate-400">
                      {loginModal.isSignUp
                        ? "Already have an account? "
                        : "Don't have an account? "}
                      <button
                        onClick={() =>
                          setLoginModal((prev) => ({
                            ...prev,
                            isSignUp: !prev.isSignUp,
                          }))
                        }
                        className="text-indigo-600 dark:text-indigo-400 font-medium hover:underline"
                      >
                        {loginModal.isSignUp ? "Sign In" : "Sign Up"}
                      </button>
                    </div>
                  </div>
                </motion.div>
              </motion.div>
            </>
          )}
        </AnimatePresence>

        {/* Profile Modal */}
        <AnimatePresence>
          {isProfileModalOpen && currentUser && (
            <motion.div
              initial={{ opacity: 0 }}
              animate={{ opacity: 1 }}
              exit={{ opacity: 0 }}
              className="fixed inset-0 z-50 flex items-center justify-center bg-slate-900/50 backdrop-blur-sm p-4"
            >
              <motion.div
                initial={{ scale: 0.95, opacity: 0, y: 20 }}
                animate={{ scale: 1, opacity: 1, y: 0 }}
                exit={{ scale: 0.95, opacity: 0, y: 20 }}
                className="bg-white dark:bg-slate-900 rounded-2xl shadow-xl w-full max-w-md border border-slate-200 dark:border-slate-800 overflow-hidden flex flex-col max-h-[90vh]"
              >
                <div className="p-4 border-b border-slate-100 dark:border-slate-800 flex justify-between items-center bg-slate-50 dark:bg-slate-800/50">
                  <h2 className="font-semibold text-lg flex items-center gap-2 dark:text-slate-100">
                    <User className="w-5 h-5 text-indigo-600 dark:text-indigo-400" />{" "}
                    User Profile
                  </h2>
                  <button
                    onClick={() => {
                      setIsProfileModalOpen(false);
                      setIsEditingProfile(false);
                      setIsSettingsMenuOpen(true);
                    }}
                    className="p-2 hover:bg-slate-200 dark:hover:bg-slate-700 rounded-full transition-colors"
                  >
                    <X className="w-5 h-5 text-slate-500 dark:text-slate-400" />
                  </button>
                </div>

                <div className="p-6 overflow-y-auto space-y-6">
                  <div className="flex flex-col items-center gap-3">
                    <div className="w-20 h-20 rounded-full bg-indigo-100 dark:bg-indigo-900/50 flex items-center justify-center overflow-hidden border-2 border-indigo-200 dark:border-indigo-800">
                      {currentUser.photoURL ? (
                        <img
                          src={currentUser.photoURL}
                          alt="User"
                          className="w-full h-full object-cover"
                        />
                      ) : (
                        <User className="w-8 h-8 text-indigo-500 dark:text-indigo-400" />
                      )}
                    </div>
                    <div className="text-center">
                      <h3 className="text-xl font-bold dark:text-slate-100">
                        {profileName ||
                          currentUser.displayName ||
                          currentUser.email?.split("@")[0] ||
                          "User"}
                      </h3>
                      <p className="text-sm text-slate-500 dark:text-slate-400">
                        {currentUser.email}
                      </p>
                      {profileContact && (
                        <p className="text-sm text-slate-500 dark:text-slate-400 mt-1">
                          {profileContact}
                        </p>
                      )}
                    </div>
                  </div>

                  <div className="border-t border-slate-200 dark:border-slate-800 pt-6 mt-6">
                    <div className="flex items-center justify-between mb-4">
                      <h4 className="font-semibold dark:text-slate-200">
                        Account Details
                      </h4>
                      {!isEditingProfile && (
                        <button
                          onClick={() => setIsEditingProfile(true)}
                          className="text-sm text-indigo-600 hover:text-indigo-700 font-medium"
                        >
                          Edit
                        </button>
                      )}
                    </div>

                    {isEditingProfile && (
                      <div className="bg-slate-50 dark:bg-slate-800/50 p-4 rounded-xl space-y-4 border border-slate-200 dark:border-slate-700">
                        <div>
                          <label className="text-xs font-medium text-slate-500 dark:text-slate-400 mb-1 block">
                            Full Name
                          </label>
                          <input
                            type="text"
                            value={profileName}
                            onChange={(e) => setProfileName(e.target.value)}
                            placeholder="Full Name"
                            className="w-full px-3 py-2 text-sm bg-white dark:bg-slate-900 border border-slate-200 dark:border-slate-700 rounded-lg focus:ring-2 focus:ring-indigo-500 outline-none text-slate-800 dark:text-slate-100"
                          />
                        </div>
                        <div>
                          <label className="text-xs font-medium text-slate-500 dark:text-slate-400 mb-1 block">
                            Contact Number
                          </label>
                          <input
                            type="text"
                            value={profileContact}
                            onChange={(e) => setProfileContact(e.target.value)}
                            placeholder="+1 234 567 8900"
                            className="w-full px-3 py-2 text-sm bg-white dark:bg-slate-900 border border-slate-200 dark:border-slate-700 rounded-lg focus:ring-2 focus:ring-indigo-500 outline-none text-slate-800 dark:text-slate-100"
                          />
                        </div>
                        <div className="flex gap-2 pt-2">
                          <button
                            onClick={async () => {
                              try {
                                if (profileName)
                                  await updateProfile(currentUser, {
                                    displayName: profileName,
                                  });
                                await setDoc(
                                  doc(db, "users", currentUser.uid),
                                  {
                                    name: profileName,
                                    contactNumber: profileContact,
                                  },
                                  { merge: true },
                                );
                                setIsEditingProfile(false);
                              } catch (err) {
                                console.error(err);
                                alert("Failed to update profile.");
                              }
                            }}
                            className="flex-1 bg-indigo-600 text-white text-sm font-medium py-2 rounded-lg hover:bg-indigo-700 transition-colors"
                          >
                            Save Changes
                          </button>
                          <button
                            onClick={() => setIsEditingProfile(false)}
                            className="px-4 py-2 bg-slate-200 dark:bg-slate-700 text-slate-700 dark:text-slate-200 text-sm font-medium rounded-lg hover:bg-slate-300 dark:hover:bg-slate-600 transition-colors"
                          >
                            Cancel
                          </button>
                        </div>
                      </div>
                    )}
                  </div>
                </div>
              </motion.div>
            </motion.div>
          )}
        </AnimatePresence>

        {/* Feedback Modal */}
        <AnimatePresence>
          {feedbackModal.isOpen && (
            <>
              <motion.div
                initial={{ opacity: 0 }}
                animate={{ opacity: 1 }}
                exit={{ opacity: 0 }}
                onClick={() => {
                  setFeedbackModal({ isOpen: false, type: null });
                  setIsSettingsMenuOpen(true);
                }}
                className="fixed inset-0 bg-slate-900/50 backdrop-blur-sm z-50 flex items-center justify-center p-4"
              >
                <motion.div
                  initial={{ scale: 0.95, opacity: 0, y: 20 }}
                  animate={{ scale: 1, opacity: 1, y: 0 }}
                  exit={{ scale: 0.95, opacity: 0, y: 20 }}
                  onClick={(e) => e.stopPropagation()}
                  className="bg-white dark:bg-slate-900 rounded-2xl shadow-xl w-full max-w-md overflow-hidden relative border border-slate-200 dark:border-slate-800"
                >
                  <div className="p-6">
                    <h2 className="text-xl font-bold mb-2 flex items-center gap-2 dark:text-slate-100">
                      <MessageSquare className="w-5 h-5 text-indigo-600" />
                      Submit {feedbackModal.type}
                    </h2>
                    <p className="text-slate-500 text-sm mb-6">
                      {feedbackModal.type === "Feedback"
                        ? "Got a suggestion? We'd love to hear it!"
                        : "Experiencing an issue? Let us know so we can fix it."}
                    </p>

                    <div className="space-y-4">
                      <div>
                        <label className="block text-sm font-medium text-slate-700 dark:text-slate-300 mb-1">
                          Email{" "}
                          <span className="text-xs text-slate-400 font-normal">
                            (optional)
                          </span>
                        </label>
                        <input
                          type="email"
                          value={feedbackEmail}
                          onChange={(e) => setFeedbackEmail(e.target.value)}
                          placeholder="your@email.com"
                          className="w-full px-4 py-2 border border-slate-200 dark:border-slate-700 rounded-lg bg-slate-50 dark:bg-slate-800 text-slate-900 dark:text-slate-100 focus:outline-none focus:ring-2 focus:ring-indigo-500"
                        />
                      </div>
                      <div>
                        <label className="block text-sm font-medium text-slate-700 dark:text-slate-300 mb-1">
                          Message
                        </label>
                        <textarea
                          value={feedbackMessage}
                          onChange={(e) => setFeedbackMessage(e.target.value)}
                          placeholder={`Describe your ${feedbackModal.type?.toLowerCase()}...`}
                          className="w-full px-4 py-3 border border-slate-200 dark:border-slate-700 rounded-lg bg-slate-50 dark:bg-slate-800 text-slate-900 dark:text-slate-100 focus:outline-none focus:ring-2 focus:ring-indigo-500 min-h-[120px] resize-y"
                        />
                      </div>
                    </div>
                  </div>

                  <div className="p-4 bg-slate-50 dark:bg-slate-800/50 border-t border-slate-100 dark:border-slate-800 flex justify-end gap-3 rounded-b-2xl">
                    <button
                      onClick={() => {
                        setFeedbackModal({ isOpen: false, type: null });
                        setIsSettingsMenuOpen(true);
                      }}
                      className="px-4 py-2 text-slate-600 font-medium hover:bg-slate-200 dark:text-slate-400 dark:hover:bg-slate-700 rounded-xl transition-colors"
                    >
                      Cancel
                    </button>
                    <button
                      disabled={!feedbackMessage.trim()}
                      onClick={async () => {
                        try {
                          await addDoc(collection(db, "feedback"), {
                            type: feedbackModal.type,
                            email: feedbackEmail,
                            message: feedbackMessage,
                            timestamp: Date.now(),
                          });
                          setFeedbackModal({ isOpen: false, type: null });
                          setFeedbackMessage("");
                          setFeedbackEmail("");
                          alert("Thank you for your submission!");
                        } catch (err) {
                          console.error(err);
                          alert(
                            "Failed to send feedback. Please try again later.",
                          );
                        }
                      }}
                      className="px-6 py-2 bg-indigo-600 text-white font-medium rounded-xl hover:bg-indigo-700 transition-colors disabled:opacity-50 flex items-center gap-2"
                    >
                      <Send className="w-4 h-4" /> Send
                    </button>
                  </div>
                  {feedbackModal.type === "Grievance" && (
                    <div className="bg-slate-100 dark:bg-slate-800/80 p-4 border-t border-slate-200 dark:border-slate-700 text-xs text-slate-600 dark:text-slate-400">
                      <p className="font-semibold text-slate-700 dark:text-slate-300 mb-1">
                        Nodal/Grievance Officer:
                      </p>
                      <p>Name: edoc</p>
                      <p>
                        Email:{" "}
                        <a
                          href="mailto:creatoredoc@gmail.com"
                          className="text-indigo-600 dark:text-indigo-400 hover:underline"
                        >
                          creatoredoc@gmail.com
                        </a>
                      </p>
                    </div>
                  )}
                </motion.div>
              </motion.div>
            </>
          )}
        </AnimatePresence>

        <header className="bg-white/80 dark:bg-slate-900/80 backdrop-blur-md border-b border-slate-200 dark:border-slate-800 sticky top-0 z-40 transition-colors duration-300">
          <div className="w-full px-4 h-16 flex items-center justify-between">
            <div className="flex items-center gap-2">
              <div className="bg-gradient-to-br from-indigo-600 to-purple-600 p-2 rounded-lg shadow-md">
                <Sparkles className="w-5 h-5 text-white" />
              </div>
              <h1 className="text-xl font-bold bg-clip-text text-transparent bg-gradient-to-r from-indigo-600 to-purple-600 dark:from-indigo-400 dark:to-purple-400 tracking-tight hidden sm:block">
                Edoc
              </h1>
            </div>

            <div className="flex items-center gap-2">
              {!authLoading && currentUser ? (
                <div className="flex items-center gap-2 border-r border-slate-200 dark:border-slate-700 pr-2 mr-2"></div>
              ) : !authLoading && !currentUser ? (
                <div className="pr-2 mr-2 border-r border-slate-200 dark:border-slate-700">
                  <button
                    onClick={handleLogin}
                    className="px-4 py-1.5 bg-slate-900 dark:bg-indigo-600 text-white text-sm font-medium rounded-lg hover:bg-slate-800 dark:hover:bg-indigo-500 transition-colors"
                  >
                    Sign In
                  </button>
                </div>
              ) : null}
              <button
                onClick={() => {
                  let targetIndex = inputs.length - 1;
                  if (
                    inputs[targetIndex].trim().length > 0 ||
                    Object.keys(attachments[targetIndex] || {}).length > 0
                  ) {
                    addInput();
                    targetIndex = inputs.length;
                  }
                  setCameraTargetIndex(targetIndex);
                  setIsCameraOpen(true);
                }}
                className="p-2 bg-indigo-600 hover:bg-indigo-700 text-white rounded-xl transition-all flex items-center gap-2 shadow-md hover:shadow-lg"
                title="Global Scan"
              >
                <ScanLine className="w-5 h-5" />
                <span className="text-sm font-medium pr-1">Scan</span>
              </button>
              <button
                onClick={() => setIsSettingsMenuOpen(!isSettingsMenuOpen)}
                className="p-2 -mr-2 hover:bg-slate-100 dark:hover:bg-slate-800 rounded-lg relative flex items-center gap-2"
                title="Menu & Settings"
              >
                <Menu className="w-5 h-5 text-slate-600 dark:text-slate-300" />
                {history.length > 0 && (
                  <span className="absolute top-1.5 right-1.5 w-2 h-2 bg-indigo-500 rounded-full border-2 border-white dark:border-slate-900"></span>
                )}
              </button>
            </div>
          </div>
        </header>

        <main className="flex-1 w-full px-4 py-6 overflow-y-auto pb-32">
          <div className="space-y-6">
            {/* Top Row: Format Selection */}
            <div>
              <div className="grid grid-cols-7 gap-1 sm:gap-2 w-full">
                {[
                  {
                    id: "excel",
                    icon: FileSpreadsheet,
                    label: "Excel",
                    activeBorder:
                      "border-emerald-500 ring-emerald-500 bg-gradient-to-br from-emerald-50 to-emerald-100/50",
                    hoverBorder: "hover:border-emerald-300",
                    activeIconBg:
                      "bg-emerald-500 text-white shadow-lg shadow-emerald-200",
                    inactiveIconBg:
                      "bg-emerald-100 text-emerald-600 group-hover:bg-emerald-500 group-hover:text-white",
                    checkColor: "text-emerald-600",
                  },
                  {
                    id: "ppt",
                    icon: Presentation,
                    label: "PowerPoint",
                    activeBorder:
                      "border-orange-500 ring-orange-500 bg-gradient-to-br from-orange-50 to-orange-100/50",
                    hoverBorder: "hover:border-orange-300",
                    activeIconBg:
                      "bg-orange-500 text-white shadow-lg shadow-orange-200",
                    inactiveIconBg:
                      "bg-orange-100 text-orange-600 group-hover:bg-orange-500 group-hover:text-white",
                    checkColor: "text-orange-600",
                  },
                  {
                    id: "word",
                    icon: FileText,
                    label: "Word",
                    activeBorder:
                      "border-blue-500 ring-blue-500 bg-gradient-to-br from-blue-50 to-blue-100/50",
                    hoverBorder: "hover:border-blue-300",
                    activeIconBg:
                      "bg-blue-500 text-white shadow-lg shadow-blue-200",
                    inactiveIconBg:
                      "bg-blue-100 text-blue-600 group-hover:bg-blue-500 group-hover:text-white",
                    checkColor: "text-blue-600",
                  },
                  {
                    id: "pdf",
                    icon: FileIcon,
                    label: "PDF",
                    activeBorder:
                      "border-red-500 ring-red-500 bg-gradient-to-br from-red-50 to-red-100/50",
                    hoverBorder: "hover:border-red-300",
                    activeIconBg:
                      "bg-red-500 text-white shadow-lg shadow-red-200",
                    inactiveIconBg:
                      "bg-red-100 text-red-600 group-hover:bg-red-500 group-hover:text-white",
                    checkColor: "text-red-600",
                  },
                  {
                    id: "html",
                    icon: FileCode,
                    label: "HTML",
                    activeBorder:
                      "border-slate-700 ring-slate-700 bg-gradient-to-br from-slate-50 to-slate-100/50",
                    hoverBorder: "hover:border-slate-400",
                    activeIconBg:
                      "bg-slate-700 text-white shadow-lg shadow-slate-200",
                    inactiveIconBg:
                      "bg-slate-100 text-slate-600 group-hover:bg-slate-700 group-hover:text-white",
                    checkColor: "text-slate-700",
                  },
                  {
                    id: "analysis",
                    icon: PieChart,
                    label: "Data Analyst",
                    activeBorder:
                      "border-purple-500 ring-purple-500 bg-gradient-to-br from-purple-50 to-purple-100/50",
                    hoverBorder: "hover:border-purple-300",
                    activeIconBg:
                      "bg-purple-500 text-white shadow-lg shadow-purple-200",
                    inactiveIconBg:
                      "bg-purple-100 text-purple-600 group-hover:bg-purple-500 group-hover:text-white",
                    checkColor: "text-purple-600",
                  },
                  {
                    id: "image",
                    icon: ImageIcon,
                    label: "Image",
                    activeBorder:
                      "border-pink-500 ring-pink-500 bg-gradient-to-br from-pink-50 to-pink-100/50",
                    hoverBorder: "hover:border-pink-300",
                    activeIconBg:
                      "bg-pink-500 text-white shadow-lg shadow-pink-200",
                    inactiveIconBg:
                      "bg-pink-100 text-pink-600 group-hover:bg-pink-500 group-hover:text-white",
                    checkColor: "text-pink-600",
                  },
                ].map((format) => {
                  const isSelected = selectedTypes.includes(
                    format.id as DocType,
                  );
                  const Icon = format.icon;
                  return (
                    <button
                      key={format.id}
                      onClick={() => toggleType(format.id as DocType)}
                      className={`group relative flex flex-col items-center justify-start text-center gap-1 p-1 sm:p-2 rounded-md border-2 transition-all duration-300 transform hover:-translate-y-0.5 ${
                        isSelected
                          ? `${format.activeBorder} shadow-sm scale-105 z-10`
                          : `border-slate-200 dark:border-slate-700 bg-white dark:bg-slate-800 ${format.hoverBorder} shadow-sm hover:shadow-md`
                      }`}
                    >
                      <div
                        className={`p-1.5 sm:p-2 rounded-md transition-all duration-300 ${isSelected ? format.activeIconBg : format.inactiveIconBg}`}
                      >
                        <Icon className="w-4 h-4 sm:w-5 sm:h-5" />
                      </div>
                      <div className="w-full flex items-center justify-center h-full">
                        <div
                          className={`font-semibold text-[9px] sm:text-[10px] leading-tight py-0.5 px-0.5 rounded-sm transition-colors w-full break-words ${isSelected ? format.activeIconBg + " " + format.checkColor : "bg-slate-100 dark:bg-slate-700 text-slate-900 dark:text-slate-100"}`}
                        >
                          {format.label}
                        </div>
                      </div>
                    </button>
                  );
                })}
              </div>
            </div>

            <div className="space-y-6">
              <AnimatePresence>
                {selectedTypes.includes("pdf") && (
                  <motion.div
                    initial={{ height: 0, opacity: 0 }}
                    animate={{ height: "auto", opacity: 1 }}
                    exit={{ height: 0, opacity: 0 }}
                    className="overflow-hidden"
                  >
                    <div className="bg-white dark:bg-slate-800 p-4 rounded-xl border border-red-100 dark:border-red-900/30 flex flex-wrap gap-4 items-center">
                      <div className="flex items-center gap-2 text-red-600 dark:text-red-400 font-medium text-sm">
                        <FileIcon className="w-5 h-5" /> PDF Options
                      </div>

                      <div className="flex items-center gap-2 ml-auto">
                        <label className="text-xs font-semibold text-slate-500 uppercase tracking-wider">
                          Page Size
                        </label>
                        <select
                          value={pdfPageSize}
                          onChange={(e) =>
                            setPdfPageSize(e.target.value as any)
                          }
                          className="bg-slate-50 dark:bg-slate-900 border border-slate-200 dark:border-slate-700 text-slate-700 dark:text-slate-300 rounded-lg text-sm px-3 py-1.5 focus:outline-none focus:ring-2 focus:ring-red-500"
                        >
                          <option value="A3">A3</option>
                          <option value="A4">A4</option>
                          <option value="Letter">Letter</option>
                          <option value="Legal">Legal</option>
                        </select>
                      </div>

                      <div className="flex items-center gap-2">
                        <label className="text-xs font-semibold text-slate-500 uppercase tracking-wider">
                          Orientation
                        </label>
                        <select
                          value={pdfOrientation}
                          onChange={(e) =>
                            setPdfOrientation(e.target.value as any)
                          }
                          className="bg-slate-50 dark:bg-slate-900 border border-slate-200 dark:border-slate-700 text-slate-700 dark:text-slate-300 rounded-lg text-sm px-3 py-1.5 focus:outline-none focus:ring-2 focus:ring-red-500"
                        >
                          <option value="portrait">Portrait</option>
                          <option value="landscape">Landscape</option>
                        </select>
                      </div>
                    </div>
                  </motion.div>
                )}

                {selectedTypes.includes("image") && (
                  <motion.div
                    initial={{ height: 0, opacity: 0 }}
                    animate={{ height: "auto", opacity: 1 }}
                    exit={{ height: 0, opacity: 0 }}
                    className="overflow-hidden"
                  >
                    <div className="bg-white dark:bg-slate-800 p-4 rounded-xl border border-pink-100 dark:border-pink-900/30 flex flex-wrap gap-4 items-center mt-4">
                      <div className="flex items-center gap-2 text-pink-600 dark:text-pink-400 font-medium text-sm">
                        <ImageIcon className="w-5 h-5" /> Image Options
                      </div>

                      <div className="flex items-center gap-2 ml-auto">
                        <label className="text-xs font-semibold text-slate-500 uppercase tracking-wider">
                          Style
                        </label>
                        <select
                          value={imageStyle}
                          onChange={(e) => setImageStyle(e.target.value)}
                          className="bg-slate-50 dark:bg-slate-900 border border-slate-200 dark:border-slate-700 text-slate-700 dark:text-slate-300 rounded-lg text-sm px-3 py-1.5 focus:outline-none focus:ring-2 focus:ring-pink-500"
                        >
                          <option value="photographic">Photographic</option>
                          <option value="cinematic">Cinematic</option>
                          <option value="illustration">Illustration</option>
                          <option value="sketch">Sketch</option>
                          <option value="pixel art">Pixel Art</option>
                          <option value="3d render">3D Render</option>
                          <option value="watercolor">Watercolor</option>
                          <option value="cyberpunk">Cyberpunk</option>
                        </select>
                      </div>

                      <div className="flex items-center gap-2">
                        <label className="text-xs font-semibold text-slate-500 uppercase tracking-wider">
                          Ratio
                        </label>
                        <select
                          value={imageAspectRatio}
                          onChange={(e) => setImageAspectRatio(e.target.value)}
                          className="bg-slate-50 dark:bg-slate-900 border border-slate-200 dark:border-slate-700 text-slate-700 dark:text-slate-300 rounded-lg text-sm px-3 py-1.5 focus:outline-none focus:ring-2 focus:ring-pink-500"
                        >
                          <option value="1:1">1:1 (Square)</option>
                          <option value="16:9">16:9 (Landscape)</option>
                          <option value="4:3">4:3 (Landscape)</option>
                          <option value="3:4">3:4 (Portrait)</option>
                          <option value="9:16">9:16 (Portrait)</option>
                        </select>
                      </div>
                    </div>
                  </motion.div>
                )}
              </AnimatePresence>

              {/* Left Column: Input Area */}
              <div className="space-y-6">
                {/* Advanced Options moved to Settings Sidebar */}

                <div>
                  <div className="flex items-center justify-end mb-4">
                    <span className="text-sm text-indigo-600 font-medium flex items-center gap-1 bg-indigo-50 px-3 py-1 rounded-full">
                      <Sparkles className="w-4 h-4" />
                      {getHelperText()}
                    </span>
                  </div>

                  <div className="space-y-6">
                    {inputs.map((input, index) => (
                      <div
                        key={index}
                        className="relative bg-white dark:bg-slate-800 rounded-2xl border border-slate-200 dark:border-slate-700 shadow-sm overflow-hidden focus-within:ring-2 focus-within:ring-indigo-500 focus-within:border-indigo-500 transition-all duration-200"
                      >
                        <div className="bg-slate-50 dark:bg-slate-800/50 px-4 py-2 border-b border-slate-200 dark:border-slate-700 flex justify-between items-center">
                          <div className="flex items-center gap-2">
                            <input
                              type="checkbox"
                              checked={selectedInputs.includes(index)}
                              onChange={(e) => {
                                if (e.target.checked) {
                                  setSelectedInputs((prev) => [...prev, index]);
                                } else {
                                  setSelectedInputs((prev) =>
                                    prev.filter((i) => i !== index),
                                  );
                                }
                              }}
                              className="w-4 h-4 text-indigo-600 rounded border-slate-300 dark:border-slate-600 focus:ring-indigo-500 dark:bg-slate-700"
                            />
                            <span className="text-xs font-semibold text-slate-500 dark:text-slate-400 uppercase tracking-wider">
                              Input {index + 1}
                            </span>
                          </div>
                          <div className="flex gap-2 items-center">
                            <select
                              value={summaryLengths[index] || "medium"}
                              onChange={(e) =>
                                setSummaryLengths((prev) => ({
                                  ...prev,
                                  [index]: e.target.value as SummaryLength,
                                }))
                              }
                              className="text-xs p-1 rounded border border-slate-200 dark:border-slate-600 bg-white dark:bg-slate-700 text-slate-600 dark:text-slate-300 focus:ring-indigo-500 focus:border-indigo-500"
                            >
                              <option value="short">Short</option>
                              <option value="medium">Medium</option>
                              <option value="detailed">Detailed</option>
                            </select>
                            <button
                              onClick={() => handleSummarize(index)}
                              disabled={
                                isSummarizing[index] || input.length < 50
                              }
                              className="text-xs font-medium px-3 py-1 bg-indigo-100 dark:bg-indigo-900/50 text-indigo-700 dark:text-indigo-300 rounded-md hover:bg-indigo-200 dark:hover:bg-indigo-900 disabled:opacity-50 transition-colors flex items-center gap-1"
                            >
                              {isSummarizing[index] ? (
                                <Loader2 className="w-3 h-3 animate-spin" />
                              ) : (
                                <Sparkles className="w-3 h-3" />
                              )}
                              Summarize
                            </button>
                            {inputs.length > 1 && (
                              <button
                                onClick={() => removeInput(index)}
                                className="text-xs font-medium px-2 py-1 bg-red-50 dark:bg-red-900/30 text-red-600 dark:text-red-400 rounded-md hover:bg-red-100 dark:hover:bg-red-900/50 transition-colors"
                              >
                                <Trash2 className="w-3 h-3" />
                              </button>
                            )}
                          </div>
                        </div>

                        {summaries[index] && (
                          <div className="p-4 bg-indigo-50/50 dark:bg-indigo-900/20 border-b border-indigo-100 dark:border-indigo-800/50">
                            <div className="flex items-center justify-between mb-2">
                              <span className="text-xs font-semibold text-indigo-700 dark:text-indigo-400 uppercase tracking-wider">
                                AI Summary Generated
                              </span>
                              <label className="flex items-center gap-2 text-sm font-medium text-indigo-900 dark:text-indigo-200 cursor-pointer">
                                <input
                                  type="checkbox"
                                  checked={useSummaries[index] || false}
                                  onChange={(e) =>
                                    setUseSummaries((prev) => ({
                                      ...prev,
                                      [index]: e.target.checked,
                                    }))
                                  }
                                  className="w-4 h-4 text-indigo-600 rounded border-indigo-300 dark:border-indigo-600 focus:ring-indigo-500 dark:bg-slate-700"
                                />
                                Use Summary for Generation
                              </label>
                            </div>
                            <p className="text-sm text-indigo-900/80 dark:text-indigo-200/80 leading-relaxed">
                              {summaries[index]}
                            </p>
                          </div>
                        )}

                        {attachments[index] &&
                          attachments[index].length > 0 && (
                            <div className="px-6 pt-4 flex flex-wrap gap-3">
                              {attachments[index].map((att, attIdx) => (
                                <div key={attIdx} className="relative group">
                                  <div className="w-16 h-16 rounded-lg overflow-hidden border border-slate-200 bg-slate-50 flex items-center justify-center">
                                    {att.mimeType.startsWith("image/") ? (
                                      <img
                                        src={`data:${att.mimeType};base64,${att.data}`}
                                        alt={att.name}
                                        className="w-full h-full object-cover"
                                      />
                                    ) : (
                                      <FileIcon className="w-6 h-6 text-slate-400" />
                                    )}
                                  </div>
                                  <button
                                    onClick={() =>
                                      removeAttachment(index, attIdx)
                                    }
                                    className="absolute -top-2 -right-2 bg-white text-slate-400 hover:text-red-500 rounded-full p-1 shadow-sm border border-slate-200 opacity-0 group-hover:opacity-100 transition-opacity"
                                  >
                                    <X className="w-3 h-3" />
                                  </button>
                                </div>
                              ))}
                            </div>
                          )}

                        <textarea
                          value={input}
                          onChange={(e) => updateInput(index, e.target.value)}
                          placeholder="Paste your long-form data here..."
                          className="w-full h-[200px] p-6 border-none focus:ring-0 resize-none text-base leading-relaxed bg-transparent text-slate-700 dark:text-slate-200 placeholder:text-slate-400 dark:placeholder:text-slate-500"
                        />

                        <div className="flex items-center justify-between px-4 pb-4 pt-2 bg-white dark:bg-slate-900 rounded-b-2xl">
                          <div className="relative flex items-center gap-1">
                            <button
                              onClick={() =>
                                setActiveAttachmentMenu(
                                  activeAttachmentMenu === index ? null : index,
                                )
                              }
                              className={`p-2 rounded-full transition-colors ${activeAttachmentMenu === index ? "text-indigo-600 bg-indigo-50" : "text-slate-400 hover:text-indigo-600 hover:bg-indigo-50"}`}
                              title="Add"
                            >
                              <Plus
                                className={`w-5 h-5 transition-transform ${activeAttachmentMenu === index ? "rotate-45" : ""}`}
                              />
                            </button>
                            <button
                              onClick={() => startListening(index)}
                              className={`p-2 rounded-full transition-colors ${
                                isRecording === index
                                  ? "text-red-500 bg-red-50 animate-pulse"
                                  : "text-slate-400 hover:text-indigo-600 hover:bg-indigo-50"
                              }`}
                              title={isRecording === index ? "Listening..." : "Voice Input"}
                            >
                              <Mic className="w-5 h-5" />
                            </button>

                            <AnimatePresence>
                              {activeAttachmentMenu === index && (
                                <motion.div
                                  initial={{ opacity: 0, y: 10, scale: 0.95 }}
                                  animate={{ opacity: 1, y: 0, scale: 1 }}
                                  exit={{ opacity: 0, y: 10, scale: 0.95 }}
                                  className="absolute bottom-full left-0 mb-2 bg-white border border-slate-200 shadow-xl rounded-xl p-2 flex flex-col gap-1 z-10 w-48"
                                >
                                  <button
                                    onClick={() => openCamera(index)}
                                    className="flex items-center gap-3 px-3 py-2 text-sm text-slate-600 hover:text-indigo-600 hover:bg-indigo-50 rounded-lg transition-colors text-left w-full"
                                  >
                                    <Camera className="w-4 h-4" /> Camera
                                  </button>
                                  <label className="flex items-center gap-3 px-3 py-2 text-sm text-slate-600 hover:text-indigo-600 hover:bg-indigo-50 rounded-lg cursor-pointer transition-colors">
                                    <ImageIcon className="w-4 h-4" /> Photos
                                    <input
                                      type="file"
                                      accept="image/*"
                                      className="hidden"
                                      onChange={(e) =>
                                        handleAttachment(
                                          index,
                                          e.target.files,
                                          "photos",
                                        )
                                      }
                                    />
                                  </label>
                                  <label className="flex items-center gap-3 px-3 py-2 text-sm text-slate-600 hover:text-indigo-600 hover:bg-indigo-50 rounded-lg cursor-pointer transition-colors">
                                    <FileIcon className="w-4 h-4" /> Files
                                    <input
                                      type="file"
                                      accept=".pdf,.doc,.docx,.txt,.csv,.xlsx"
                                      className="hidden"
                                      onChange={(e) =>
                                        handleAttachment(
                                          index,
                                          e.target.files,
                                          "files",
                                        )
                                      }
                                    />
                                  </label>
                                  <div className="h-px bg-slate-100 my-1"></div>
                                  <button
                                    onClick={() => {
                                      updateInput(
                                        index,
                                        input +
                                          (input ? "\n\n" : "") +
                                          "[Deep Research: ]",
                                      );
                                      setActiveAttachmentMenu(null);
                                    }}
                                    className="flex items-center gap-3 px-3 py-2 text-sm text-slate-600 hover:text-indigo-600 hover:bg-indigo-50 rounded-lg transition-colors text-left"
                                  >
                                    <SearchCode className="w-4 h-4" /> Deep
                                    Research
                                  </button>
                                  <button
                                    onClick={() => {
                                      updateInput(
                                        index,
                                        input +
                                          (input ? "\n\n" : "") +
                                          "[Web Search: ]",
                                      );
                                      setActiveAttachmentMenu(null);
                                    }}
                                    className="flex items-center gap-3 px-3 py-2 text-sm text-slate-600 hover:text-indigo-600 hover:bg-indigo-50 rounded-lg transition-colors text-left"
                                  >
                                    <Globe className="w-4 h-4" /> Web Search
                                  </button>
                                </motion.div>
                              )}
                            </AnimatePresence>
                          </div>
                          <div className="flex items-center gap-2 pointer-events-none">
                            {autoSaveStatus === "saving" && (
                              <span className="text-xs text-slate-500 font-medium bg-white/90 backdrop-blur-sm px-2.5 py-1 rounded-md border border-slate-200 shadow-sm flex items-center gap-1">
                                <Loader2 className="w-3 h-3 animate-spin" />{" "}
                                Saving...
                              </span>
                            )}
                            {autoSaveStatus === "saved" && (
                              <span className="text-xs text-emerald-600 font-medium bg-emerald-50/90 backdrop-blur-sm px-2.5 py-1 rounded-md border border-emerald-200 shadow-sm flex items-center gap-1">
                                <CheckCircle2 className="w-3 h-3" /> Saved
                              </span>
                            )}
                            {input.length > 0 && input.length < 15 && (
                              <span className="text-xs text-amber-600 font-medium bg-amber-50/90 backdrop-blur-sm px-2.5 py-1 rounded-md border border-amber-200 shadow-sm">
                                Too short
                              </span>
                            )}
                            {input.length > 0 && (
                              <div className="text-xs text-slate-500 font-medium bg-white/90 backdrop-blur-sm px-2.5 py-1 rounded-md border border-slate-200 shadow-sm">
                                {input.length} characters
                              </div>
                            )}
                          </div>
                        </div>
                      </div>
                    ))}

                    <button
                      onClick={addInput}
                      className="flex items-center gap-2 text-indigo-600 font-medium hover:text-indigo-700 px-4 py-2 rounded-lg hover:bg-indigo-50 transition-colors"
                    >
                      <MessageSquare className="w-4 h-4" /> New Prompt
                    </button>
                  </div>
                </div>

                {/* Generate Button */}
                <div className="flex justify-between items-center pt-2">
                  <div className="flex items-center gap-2">
                    <button
                      onClick={handleUndo}
                      disabled={
                        pastStates.length === 0 ||
                        (pastStates.length === 1 &&
                          JSON.stringify(getCurrentState()) ===
                            JSON.stringify(pastStates[0])) ||
                        isGenerating
                      }
                      className="flex items-center gap-2 text-slate-500 hover:text-indigo-600 px-3 py-2 rounded-lg hover:bg-indigo-50 transition-colors font-medium disabled:opacity-50 disabled:cursor-not-allowed"
                      title="Undo"
                    >
                      <Undo2 className="w-4 h-4" />
                    </button>
                    <button
                      onClick={handleRedo}
                      disabled={futureStates.length === 0 || isGenerating}
                      className="flex items-center gap-2 text-slate-500 hover:text-indigo-600 px-3 py-2 rounded-lg hover:bg-indigo-50 transition-colors font-medium disabled:opacity-50 disabled:cursor-not-allowed"
                      title="Redo"
                    >
                      <Redo2 className="w-4 h-4" />
                    </button>
                    <button
                      onClick={handleClearAll}
                      disabled={isGenerating}
                      className="flex items-center gap-2 text-slate-500 hover:text-red-600 px-4 py-2 rounded-lg hover:bg-red-50 transition-colors font-medium disabled:opacity-50 disabled:cursor-not-allowed"
                    >
                      <Trash2 className="w-4 h-4" /> Clear All
                    </button>
                    <button
                      onClick={() => {
                        setInputs([EXAMPLE_TEXT]);
                        setAttachments({});
                        setSelectedTypes([]);
                      }}
                      disabled={isGenerating}
                      className="flex items-center gap-2 text-slate-500 hover:text-indigo-600 px-4 py-2 rounded-lg hover:bg-indigo-50 transition-colors font-medium disabled:opacity-50 disabled:cursor-not-allowed hidden sm:flex"
                    >
                      <FileText className="w-4 h-4" /> Load Example
                    </button>
                  </div>
                </div>
              </div>

              <div className="sticky bottom-4 z-30 mt-8">
                <button
                  onClick={handleGenerate}
                  disabled={
                    isGenerating ||
                    (inputs.every((i) => i.trim().length < 15) &&
                      Object.keys(attachments).length === 0) ||
                    selectedTypes.length === 0
                  }
                  className="w-full flex items-center justify-center gap-3 bg-indigo-600 text-white px-8 py-4 rounded-2xl font-bold text-lg hover:bg-indigo-700 transition-all active:scale-[0.98] disabled:opacity-50 disabled:cursor-not-allowed shadow-xl shadow-indigo-200 mb-12"
                >
                  {isGenerating ? (
                    <>
                      <Loader2 className="w-6 h-6 animate-spin" /> Processing...
                    </>
                  ) : (
                    <>
                      <Sparkles className="w-6 h-6" /> Prompt
                    </>
                  )}
                </button>
              </div>
            </div>
          </div>
        </main>

        <footer className="w-full border-t border-slate-200 dark:border-slate-800 bg-white/50 dark:bg-slate-900/50 backdrop-blur-sm mt-auto py-6">
          <div className="max-w-7xl mx-auto px-4 sm:px-6 lg:px-8 flex flex-col md:flex-row items-center justify-between gap-4">
            <div className="flex items-center gap-2 text-slate-500 dark:text-slate-400 text-sm">
              <Sparkles className="w-4 h-4 text-indigo-500" />
              <span>
                &copy; {new Date().getFullYear()} Edoc. All rights
                reserved.
              </span>
            </div>
            <div className="flex flex-wrap items-center justify-center gap-x-6 gap-y-2 text-sm text-slate-500 dark:text-slate-400">
              <button
                onClick={() => setPolicyModal("terms")}
                className="hover:text-indigo-600 dark:hover:text-indigo-400 transition-colors"
              >
                Terms & Conditions
              </button>
              <button
                onClick={() => setPolicyModal("privacy")}
                className="hover:text-indigo-600 dark:hover:text-indigo-400 transition-colors"
              >
                Privacy Policy
              </button>
              <button
                onClick={() => setPolicyModal("refund")}
                className="hover:text-indigo-600 dark:hover:text-indigo-400 transition-colors"
              >
                Refund Policy
              </button>
              <button
                onClick={() => setPolicyModal("contact")}
                className="hover:text-indigo-600 dark:hover:text-indigo-400 transition-colors"
              >
                Contact Us
              </button>
            </div>
          </div>
        </footer>

        {/* Policy Modal (Required for Razorpay) */}
        <AnimatePresence>
          {policyModal && (
            <motion.div
              initial={{ opacity: 0 }}
              animate={{ opacity: 1 }}
              exit={{ opacity: 0 }}
              onClick={() => setPolicyModal(null)}
              className="fixed inset-0 bg-slate-900/50 backdrop-blur-sm z-50 flex items-center justify-center p-4"
            >
              <motion.div
                initial={{ scale: 0.95, opacity: 0, y: 20 }}
                animate={{ scale: 1, opacity: 1, y: 0 }}
                exit={{ scale: 0.95, opacity: 0, y: 20 }}
                onClick={(e) => e.stopPropagation()}
                className="bg-white dark:bg-slate-900 rounded-2xl shadow-xl w-full max-w-2xl max-h-[80vh] flex flex-col border border-slate-200 dark:border-slate-800 overflow-hidden"
              >
                <div className="p-6 border-b border-slate-100 dark:border-slate-800 flex justify-between items-center bg-slate-50 dark:bg-slate-800/50">
                  <h2 className="text-xl font-bold dark:text-slate-100 capitalize">
                    {policyModal === "terms" && "Terms & Conditions"}
                    {policyModal === "privacy" && "Privacy Policy"}
                    {policyModal === "refund" && "Refund & Cancellation Policy"}
                    {policyModal === "contact" && "Contact Us"}
                  </h2>
                  <button
                    onClick={() => setPolicyModal(null)}
                    className="p-2 hover:bg-slate-200 dark:hover:bg-slate-700 rounded-full transition-colors"
                  >
                    <X className="w-5 h-5 text-slate-500" />
                  </button>
                </div>
                <div className="p-6 overflow-y-auto custom-scrollbar text-sm text-slate-600 dark:text-slate-300 space-y-4">
                  {policyModal === "terms" && (
                    <>
                      <p>
                        Welcome to Edoc. By using our website and services,
                        you agree to comply with the following terms and
                        conditions.
                      </p>
                      <h3 className="font-bold text-slate-800 dark:text-slate-200 mt-4">
                        1. Acceptance of Terms
                      </h3>
                      <p>
                        By accessing our app, you bind yourself to these terms.
                        If you disagree, do not use the service.
                      </p>
                      <h3 className="font-bold text-slate-800 dark:text-slate-200 mt-4">
                        2. Usage Rights
                      </h3>
                      <p>
                        Our platform allows you to generate documents for free.
                        However, we reserve the right to limit excessive usage
                        to prevent abuse.
                      </p>
                      <h3 className="font-bold text-slate-800 dark:text-slate-200 mt-4">
                        3. User Conduct
                      </h3>
                      <p>
                        You agree not to use our system for generating illegal,
                        harmful, or abusive content.
                      </p>
                    </>
                  )}
                  {policyModal === "privacy" && (
                    <>
                      <p>
                        At Edoc, your privacy is our priority. We are
                        committed to protecting your personal data.
                      </p>
                      <h3 className="font-bold text-slate-800 dark:text-slate-200 mt-4">
                        1. Information We Collect
                      </h3>
                      <p>
                        We collect your Google email address, authentication
                        tokens, and the document prompts you provide.
                      </p>
                      <h3 className="font-bold text-slate-800 dark:text-slate-200 mt-4">
                        2. How We Use Information
                      </h3>
                      <p>
                        Data is strictly used to generate your documents and
                        manage your account.
                      </p>
                      <h3 className="font-bold text-slate-800 dark:text-slate-200 mt-4">
                        3. Data Security
                      </h3>
                      <p>
                        We use SSL encryption and secure database environments
                        (Firebase) to protect your information.
                      </p>
                    </>
                  )}
                  {policyModal === "refund" && (
                    <>
                      <p>
                        Edoc is currently a free service. As such, there
                        are no charges or subscriptions to refund.
                      </p>
                    </>
                  )}
                  {policyModal === "contact" && (
                    <>
                      <p>
                        We're here to help you with your document workflows.
                      </p>
                      <div className="bg-slate-50 dark:bg-slate-800 p-4 rounded-xl mt-4">
                        <p>
                          <strong>Email Support:</strong>{" "}
                          migommigang@091gmail.com
                        </p>
                        <p className="mt-2">
                          <strong>Operating Address:</strong>
                        </p>
                        <p>
                          Edoc Software Solutions
                          <br />
                          123 Innovation Drive
                          <br />
                          Tech Park, 400001
                        </p>
                        <p className="mt-4">
                          <strong>Nodal Officer / Grievance Officer:</strong>
                        </p>
                        <p>Name: Migom</p>
                        <p>Email: migommigang@091gmail.com</p>
                      </div>
                    </>
                  )}
                </div>
              </motion.div>
            </motion.div>
          )}
        </AnimatePresence>

        {/* Full Screen Loading Overlay */}
        <AnimatePresence>
          {isGenerating && (
            <motion.div
              initial={{ opacity: 0 }}
              animate={{ opacity: 1 }}
              exit={{ opacity: 0 }}
              className="fixed inset-0 bg-slate-900/60 backdrop-blur-md z-[100] flex flex-col items-center justify-center p-4"
            >
              <motion.div
                initial={{ scale: 0.9, y: 20 }}
                animate={{ scale: 1, y: 0 }}
                exit={{ scale: 0.9, y: 20 }}
                className="bg-white dark:bg-slate-900 p-8 rounded-3xl shadow-2xl flex flex-col items-center max-w-sm w-full mx-auto border border-slate-200 dark:border-slate-800"
              >
                <div className="relative mb-6">
                  <div className="w-20 h-20 border-4 border-indigo-100 dark:border-indigo-900/50 rounded-full animate-pulse"></div>
                  <div className="absolute inset-0 border-4 border-indigo-600 dark:border-indigo-400 rounded-full border-t-transparent animate-spin"></div>
                  <Sparkles className="absolute inset-0 m-auto w-8 h-8 text-indigo-600 dark:text-indigo-400 animate-pulse" />
                </div>
                <h3 className="text-xl font-bold text-slate-800 dark:text-slate-100 mb-2">
                  Generating...
                </h3>
                <p className="text-sm text-slate-500 dark:text-slate-400 text-center">
                  AI is analyzing your input and crafting your{" "}
                  {selectedTypes.join(", ")}...
                </p>
              </motion.div>
            </motion.div>
          )}
        </AnimatePresence>

        {/* OCR Extraction Overlay */}
        <AnimatePresence>
          {isExtractingOcr && (
            <motion.div
              initial={{ opacity: 0 }}
              animate={{ opacity: 1 }}
              exit={{ opacity: 0 }}
              className="fixed inset-0 bg-slate-900/60 backdrop-blur-md z-[100] flex flex-col items-center justify-center p-4"
            >
              <motion.div
                initial={{ scale: 0.9, y: 20 }}
                animate={{ scale: 1, y: 0 }}
                exit={{ scale: 0.9, y: 20 }}
                className="bg-white dark:bg-slate-900 p-8 rounded-3xl shadow-2xl flex flex-col items-center max-w-sm w-full mx-auto border border-slate-200 dark:border-slate-800"
              >
                <div className="relative mb-6">
                  <div className="w-20 h-20 border-4 border-indigo-100 dark:border-indigo-900/50 rounded-full animate-pulse"></div>
                  <div className="absolute inset-0 border-4 border-indigo-600 dark:border-indigo-400 rounded-full border-t-transparent animate-spin"></div>
                  <Scan className="absolute inset-0 m-auto w-8 h-8 text-indigo-600 dark:text-indigo-400 animate-pulse" />
                </div>
                <h3 className="text-xl font-bold text-slate-800 dark:text-slate-100 mb-2">
                  Extracting Text...
                </h3>
                <p className="text-sm text-slate-500 dark:text-slate-400 text-center">
                  Processing document with OCR to extract text content...
                </p>
              </motion.div>
            </motion.div>
          )}
        </AnimatePresence>

        {/* Admin Panel Modal */}
        {isAdminPanelOpen && (
          <AdminPanel onClose={() => setIsAdminPanelOpen(false)} />
        )}
      </div>
    </div>
  );
}
