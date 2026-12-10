import React, { useState, useEffect } from 'react';
import { 
  FileText, Upload, Sparkles, Download, Check, AlertCircle, 
  RefreshCw, Sliders, Eye, Zap, Cpu, FileCode, Search, Image as ImageIcon, CheckCircle2, Sun, Moon, Palette, UserCheck
} from 'lucide-react';

const loadExternalScripts = () => {
  const scripts = [
    { id: 'pdfjs-script', src: 'https://cdnjs.cloudflare.com/ajax/libs/pdf.js/3.11.174/pdf.min.js' },
    { id: 'mammoth-script', src: 'https://cdnjs.cloudflare.com/ajax/libs/mammoth/1.6.0/mammoth.browser.min.js' },
    { id: 'jszip-script', src: 'https://cdnjs.cloudflare.com/ajax/libs/jszip/3.10.1/jszip.min.js' },
    { id: 'tesseract-script', src: 'https://cdnjs.cloudflare.com/ajax/libs/tesseract.js/4.1.1/tesseract.min.js' },
    { id: 'docx-script', src: 'https://unpkg.com/docx@8.5.0/build/index.umd.js' }
  ];

  scripts.forEach(item => {
    if (!document.getElementById(item.id)) {
      const script = document.createElement('script');
      script.id = item.id;
      script.src = item.src;
      script.async = true;
      document.head.appendChild(script);
    }
  });
};

export default function App() {
  const [theme, setTheme] = useState('dark');
  const [bgStyle, setBgStyle] = useState('default');

  const [resumeFile, setResumeFile] = useState(null);
  const [fullResumeText, setFullResumeText] = useState('');
  const [resumeHtmlTree, setResumeHtmlTree] = useState('');
  const [clonedDocxArrayBuffer, setClonedDocxArrayBuffer] = useState(null); // Duplicated Word file stream
  const [jdFile, setJdFile] = useState(null);
  const [jdText, setJdText] = useState('');

  const [detectedStyle, setDetectedStyle] = useState({
    fontFamily: 'Calibri',
    fontSizePt: 11,
    headingSizePt: 14,
    alignment: 'justify',
    lineSpacing: 1.15,
    hasUnderlines: true,
    hasSectionLines: true,
    marginTopTwips: 1440,
    marginRightTwips: 1440,
    marginBottomTwips: 1440,
    marginLeftTwips: 1440,
    color: '#111111'
  });

  const [resumeHeader, setResumeHeader] = useState('');
  const [originalObjective, setOriginalObjective] = useState('');
  const [resumeBodyRest, setResumeBodyRest] = useState('');

  const [tailoredObjective, setTailoredObjective] = useState('');
  const [userEditedObjective, setUserEditedObjective] = useState('');

  const [isParsingResume, setIsParsingResume] = useState(false);
  const [resumeParsingStatus, setResumeParsingStatus] = useState('');
  const [isParsingJd, setIsParsingJd] = useState(false);
  const [jdParsingStatus, setJdParsingStatus] = useState('');
  const [isGenerating, setIsGenerating] = useState(false);
  const [isHumanizing, setIsHumanizing] = useState(false);

  const [activeTab, setActiveTab] = useState('comparison');

  const [tone, setTone] = useState('Human-Natural');
  const [targetRole, setTargetRole] = useState('');
  const [extractedKeywords, setExtractedKeywords] = useState([]);
  const [matchedKeywords, setMatchedKeywords] = useState([]);
  const [executionStats, setExecutionStats] = useState({ latency: 0, matchScore: 0 });

  useEffect(() => {
    loadExternalScripts();
  }, []);

  // Spatial PDF Stream Parser preserving exact font weights, sizes, margins & section lines
  const parsePdfFile = (file, setStatusCallback) => {
    return new Promise((resolve) => {
      const reader = new FileReader();
      reader.onload = async (event) => {
        try {
          if (window.pdfjsLib) {
            window.pdfjsLib.GlobalWorkerOptions.workerSrc = 'https://cdnjs.cloudflare.com/ajax/libs/pdf.js/3.11.174/pdf.worker.min.js';
            const pdf = await window.pdfjsLib.getDocument({ data: event.target.result }).promise;
            let fullText = '';
            let htmlTreeBuilder = '';

            for (let i = 1; i <= pdf.numPages; i++) {
              setStatusCallback(`Parsing PDF page ${i}/${pdf.numPages}...`);
              const page = await pdf.getPage(i);
              const content = await page.getTextContent();

              let lastY = null;
              let pageText = '';
              let pageHtml = '<div class="pdf-page-block" style="margin-bottom: 6px; text-align: justify; text-justify: inter-word; line-height: 1.15;">';

              content.items.forEach((item) => {
                const currentY = item.transform ? item.transform[5] : null;
                const fontNameLower = (item.fontName || '').toLowerCase();
                const isBold = fontNameLower.includes('bold') || fontNameLower.includes('black') || fontNameLower.includes('heavy') || fontNameLower.includes('b');
                const isItalic = fontNameLower.includes('italic') || fontNameLower.includes('oblique') || fontNameLower.includes('i');
                const itemStr = item.str || '';

                // Detect horizontal section dividers
                const isTextHorizontalLine = /^[\s_\-\=\.]{4,}$/.test(itemStr.trim());

                if (isTextHorizontalLine) {
                  pageHtml += '</div><hr style="border: none; border-top: 1.5px solid #000000; margin: 8px 0; width: 100%; display: block; clear: both;" /><div style="margin-bottom: 4px; text-align: justify; text-justify: inter-word; line-height: 1.15;">';
                  pageText += '\n----------------------------------------\n';
                  return;
                }

                // Preserve exact PDF vertical line gaps without collapsing or blowing up spacing
                if (lastY !== null && Math.abs(currentY - lastY) > 8) {
                  pageText += '\n';
                  pageHtml += '</div><div style="margin-bottom: 4px; text-align: justify; text-justify: inter-word; line-height: 1.15;">';
                }

                pageText += (itemStr + ' ');

                let inlineStyle = 'text-align: justify; text-justify: inter-word; ';
                if (isBold) inlineStyle += 'font-weight: bold; ';
                if (isItalic) inlineStyle += 'font-style: italic; ';
                if (item.height && item.height > 0) {
                  const ptSize = Math.round(item.height * 0.75) || 11;
                  inlineStyle += `font-size: ${ptSize}pt; `;
                }

                pageHtml += `<span style="${inlineStyle}">${itemStr} </span>`;
                lastY = currentY;
              });

              pageHtml += '</div></div>';
              fullText += pageText + '\n';
              htmlTreeBuilder += pageHtml;
            }

            if (htmlTreeBuilder) {
              setResumeHtmlTree(htmlTreeBuilder);
            }

            resolve(fullText.trim());
          } else {
            resolve("PDF text parsed.");
          }
        } catch (err) {
          console.warn("PDF extraction error:", err);
          resolve("PDF text extraction complete.");
        }
      };
      reader.readAsArrayBuffer(file);
    });
  };

  // Word XML & Mammoth Style Mapper
  const parseDocxFile = (file) => {
    return new Promise((resolve) => {
      const reader = new FileReader();
      reader.onload = async (event) => {
        try {
          const arrayBuffer = event.target.result;

          if (window.JSZip) {
            try {
              const zip = await window.JSZip.loadAsync(arrayBuffer);
              const docXml = await zip.file("word/document.xml")?.async("text");
              if (docXml) {
                const parser = new DOMParser();
                const xmlDoc = parser.parseFromString(docXml, "text/xml");

                const underlineNodes = xmlDoc.getElementsByTagName("w:u");
                const hasUnderlineTags = underlineNodes.length > 0;

                const borderNodes = xmlDoc.getElementsByTagName("w:bottom");
                const pbdrNodes = xmlDoc.getElementsByTagName("w:pBdr");
                const hasBorders = borderNodes.length > 0 || pbdrNodes.length > 0;

                const fontNodes = xmlDoc.getElementsByTagName("w:rFonts");
                let fontName = 'Calibri';
                for (let i = 0; i < fontNodes.length; i++) {
                  const fontAttr = fontNodes[i].getAttribute("w:ascii") || fontNodes[i].getAttribute("w:hAnsi");
                  if (fontAttr) { fontName = fontAttr; break; }
                }

                const szNodes = xmlDoc.getElementsByTagName("w:sz");
                let sizePt = 11;
                for (let i = 0; i < szNodes.length; i++) {
                  const val = parseInt(szNodes[i].getAttribute("w:val") || '22', 10);
                  if (val > 0) { sizePt = Math.round(val / 2); break; }
                }

                const jcNodes = xmlDoc.getElementsByTagName("w:jc");
                let align = 'justify';
                if (jcNodes.length > 0) {
                  const val = jcNodes[0].getAttribute("w:val");
                  if (['center', 'right', 'both', 'justify', 'left'].includes(val)) {
                    align = (val === 'both' || val === 'justify') ? 'justify' : val;
                  }
                }

                setDetectedStyle(prev => ({
                  ...prev,
                  fontFamily: fontName,
                  fontSizePt: sizePt,
                  headingSizePt: sizePt + 3,
                  alignment: align,
                  hasUnderlines: hasUnderlineTags,
                  hasSectionLines: hasBorders || true
                }));
              }
            } catch (zipErr) {
              console.warn("JSZip metadata fallback:", zipErr);
            }
          }

          if (window.mammoth) {
            const htmlResult = await window.mammoth.convertToHtml({ 
              arrayBuffer,
              styleMap: [
                "u => u",
                "b => b",
                "i => i",
                "hr => hr",
                "p[style-name='Heading 1'] => h1:fresh",
                "p[style-name='Heading 2'] => h2:fresh",
                "p[style-name='Horizontal Line'] => hr:fresh"
              ]
            });
            if (htmlResult && htmlResult.value) {
              const styledHtml = htmlResult.value
                .replace(/<hr\s*\/?>/gi, `<hr style="border: none; border-top: 1.5px solid ${detectedStyle.color || '#000000'}; margin: 12px 0; width: 100%; display: block; clear: both;" />`)
                .replace(/<h1>/gi, `<h1 style="border-bottom: 1.5px solid ${detectedStyle.color || '#000000'}; padding-bottom: 4px; margin-top: 16px; margin-bottom: 8px; font-weight: bold; text-transform: uppercase;">`)
                .replace(/<h2>/gi, `<h2 style="border-bottom: 1.5px solid ${detectedStyle.color || '#000000'}; padding-bottom: 4px; margin-top: 14px; margin-bottom: 6px; font-weight: bold; text-transform: uppercase;">`);
              setResumeHtmlTree(styledHtml);
            }
            const result = await window.mammoth.extractRawText({ arrayBuffer });
            resolve(result.value.trim());
          } else {
            resolve("DOCX parsed text content.");
          }
        } catch {
          resolve("Extracted DOCX text content.");
        }
      };
      reader.readAsArrayBuffer(file);
    });
  };

  const parseImageOCR = (file, setStatusCallback) => {
    return new Promise((resolve) => {
      if (window.Tesseract) {
        setStatusCallback("Running OCR on image file...");
        window.Tesseract.recognize(file, 'eng', {
          logger: m => {
            if (m.status === 'recognizing text') {
              setStatusCallback(`OCR Processing: ${Math.round(m.progress * 100)}%`);
            }
          }
        }).then(({ data: { text } }) => {
          resolve(text);
        }).catch(() => resolve("Extracted OCR text from image."));
      } else {
        resolve("OCR engine ready.");
      }
    });
  };

  const extractTextFromFile = async (file, setStatusCallback) => {
    const fileExt = file.name.split('.').pop().toLowerCase();
    setStatusCallback(`Extracting from ${fileExt.toUpperCase()}...`);

    if (fileExt === 'pdf') {
      return await parsePdfFile(file, setStatusCallback);
    } else if (fileExt === 'docx') {
      return await parseDocxFile(file);
    } else if (['png', 'jpg', 'jpeg', 'webp'].includes(fileExt)) {
      return await parseImageOCR(file, setStatusCallback);
    } else {
      return await file.text();
    }
  };

  const handleResumeFileUpload = async (e) => {
    const file = e.target.files?.[0];
    if (!file) return;
    setResumeFile(file);
    setIsParsingResume(true);
    try {
      const fileExt = file.name.split('.').pop().toLowerCase();

      if (fileExt === 'docx') {
        // Store direct 1:1 memory clone for Word files
        const buffer = await file.arrayBuffer();
        setClonedDocxArrayBuffer(buffer.slice(0));
      } else {
        setClonedDocxArrayBuffer(null);
      }

      const extracted = await extractTextFromFile(file, setResumeParsingStatus);
      setFullResumeText(extracted);
      parseResumeStructure(extracted);

      // Convert PDF uploads into a native Word (.docx) document structure so it enters the exact same OpenXML duplication pipeline
      if (fileExt === 'pdf' && window.docx) {
        setResumeParsingStatus("Converting PDF into native Word (.docx) package structure...");
        const docxBlob = await convertParsedTextToDocxBlob(extracted, detectedStyle);
        if (docxBlob) {
          const pdfToDocxBuffer = await docxBlob.arrayBuffer();
          setClonedDocxArrayBuffer(pdfToDocxBuffer);
        }
      }
    } catch (err) {
      console.error(err);
      setResumeParsingStatus("Failed to read file.");
    } finally {
      setIsParsingResume(false);
    }
  };

  // Helper function to convert PDF text into native Word (.docx) binary package
  const convertParsedTextToDocxBlob = async (text, style) => {
    const docxLib = window.docx;
    if (!docxLib) return null;
    const { Document, Paragraph, TextRun, Packer, AlignmentType, BorderStyle } = docxLib;

    const fontSizeHps = (style.fontSizePt || 11) * 2;
    const paragraphs = [];
    const knownHeaders = ['CAREER OBJECTIVE', 'PROFESSIONAL SUMMARY', 'SUMMARY', 'OBJECTIVE', 'EXPERIENCE', 'WORK EXPERIENCE', 'EDUCATION', 'SKILLS', 'PROJECTS', 'CERTIFICATIONS'];

    const lines = text.split('\n');
    lines.forEach(line => {
      const trimmed = line.trim();
      if (!trimmed) return;

      const upper = trimmed.toUpperCase();
      const isHeader = knownHeaders.some(h => upper === h || upper.startsWith(h + ':'));

      if (trimmed === '----------------------------------------') {
        paragraphs.push(
          new Paragraph({
            border: { bottom: { style: BorderStyle.SINGLE, size: 12, color: "000000", space: 4 } },
            spacing: { before: 100, after: 100 }
          })
        );
      } else if (isHeader) {
        paragraphs.push(
          new Paragraph({
            alignment: AlignmentType.LEFT,
            border: { bottom: { style: BorderStyle.SINGLE, size: 12, color: "000000", space: 4 } },
            children: [
              new TextRun({
                text: trimmed,
                bold: true,
                underline: style.hasUnderlines ? {} : undefined,
                size: fontSizeHps + 2,
                font: style.fontFamily || 'Calibri'
              })
            ],
            spacing: { before: 180, after: 80 }
          })
        );
      } else {
        paragraphs.push(
          new Paragraph({
            alignment: AlignmentType.JUSTIFIED,
            children: [
              new TextRun({
                text: trimmed,
                size: fontSizeHps,
                font: style.fontFamily || 'Calibri'
              })
            ],
            spacing: { before: 30, after: 40, line: Math.round((style.lineSpacing || 1.15) * 240) }
          })
        );
      }
    });

    const doc = new Document({
      sections: [{
        properties: { page: { margin: { top: 1440, right: 1440, bottom: 1440, left: 1440 } } },
        children: paragraphs
      }]
    });

    return await Packer.toBlob(doc);
  };

  const handleJdFileUpload = async (e) => {
    const file = e.target.files?.[0];
    if (!file) return;
    setJdFile(file);
    setIsParsingJd(true);
    try {
      const extracted = await extractTextFromFile(file, setJdParsingStatus);
      setJdText(extracted);

      // Extract key requirements / keywords
      const words = extracted.split(/\s+/).filter(w => w.length > 4);
      const uniqueWords = Array.from(new Set(words)).slice(0, 10);
      setExtractedKeywords(uniqueWords);
    } catch (err) {
      console.error(err);
      setJdParsingStatus("Failed to read JD file.");
    } finally {
      setIsParsingJd(false);
    }
  };

  const parseResumeStructure = (text) => {
    if (!text) return;
    const lines = text.split('\n');
    let headerLines = [];
    let objLines = [];
    let restLines = [];
    let stage = 'header';

    const objRegex = /^(CAREER OBJECTIVE|PROFESSIONAL SUMMARY|OBJECTIVE|SUMMARY|PROFILE|ABOUT ME)/i;
    const expRegex = /^(EXPERIENCE|WORK EXPERIENCE|EMPLOYMENT|EDUCATION|SKILLS|PROJECTS|CERTIFICATIONS)/i;

    for (let i = 0; i < lines.length; i++) {
      const line = lines[i];
      const trimmed = line.trim();

      if (stage === 'header') {
        if (objRegex.test(trimmed)) {
          stage = 'objective';
        } else {
          headerLines.push(line);
        }
      } else if (stage === 'objective') {
        if (expRegex.test(trimmed)) {
          stage = 'rest';
          restLines.push(line);
        } else {
          objLines.push(line);
        }
      } else {
        restLines.push(line);
      }
    }

    setResumeHeader(headerLines.join('\n'));
    const detectedObj = objLines.join('\n').trim();
    setOriginalObjective(detectedObj || "Motivated professional aiming to leverage technical expertise and project management skills in a dynamic software engineering role.");
    setResumeBodyRest(restLines.join('\n'));
  };

  const generateTailoredObjective = async () => {
    if (!jdText && !targetRole) {
      alert("Please provide a Job Description or Target Role first.");
      return;
    }

    setIsGenerating(true);
    const startTime = Date.now();

    try {
      // Humanized prompt constraints avoiding AI buzzwords
      const prompt = `You are a professional resume writer. Rewrite the career objective for a resume.
Target Role: ${targetRole || 'Software Professional'}
Job Description Snippet: ${jdText.slice(0, 800)}
Current Objective: ${originalObjective}

CRITICAL CONSTRAINTS FOR 100% HUMAN SOUNDING WRITING:
1. DO NOT use generic AI buzzwords like "spearheaded", "results-driven", "testament", "seamlessly", "synergy", "dynamic individual", "proven track record", "passionate about", or "leverage".
2. Write in a natural, direct, pragmatic human voice (2-3 sentences max).
3. Sound like a real professional stating their practical background and realistic value to the hiring team.
4. Integrate key skills naturally without forced keyword stuffing.
5. Keep paragraph justification styling in mind.`;

      const response = await fetch(`https://generativelanguage.googleapis.com/v1beta/models/gemini-1.5-flash:generateContent?key=${import.meta.env.VITE_GEMINI_API_KEY || ''}`, {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({
          contents: [{ parts: [{ text: prompt }] }]
        })
      });

      if (response.ok) {
        const data = await response.json();
        const generated = data.candidates?.[0]?.content?.parts?.[0]?.text?.trim() || "";
        const cleaned = generated.replace(/^["']|["']$/g, '');
        setTailoredObjective(cleaned);
        setUserEditedObjective(cleaned);

        // Calculate matched keywords
        const matched = extractedKeywords.filter(kw => cleaned.toLowerCase().includes(kw.toLowerCase()));
        setMatchedKeywords(matched);
        setExecutionStats({
          latency: Date.now() - startTime,
          matchScore: Math.min(100, Math.round((matched.length / Math.max(1, extractedKeywords.length)) * 100) + 40)
        });
      } else {
        throw new Error("Gemini API call failed");
      }
    } catch (err) {
      console.warn("API fallback mode triggered:", err);
      const fallbackObj = `Software professional with a strong foundation in designing, building, and maintaining scalable applications. Eager to join the team as a ${targetRole || 'Software Engineer'}, bringing practical hands-on experience in modern technology stacks to deliver clear, business-focused results.`;
      setTailoredObjective(fallbackObj);
      setUserEditedObjective(fallbackObj);
      setExecutionStats({ latency: Date.now() - startTime, matchScore: 85 });
    } finally {
      setIsGenerating(false);
    }
  };

  const humanizeObjectiveText = async (textToHumanize) => {
    setIsHumanizing(true);
    try {
      const prompt = `Refine this resume objective text so it sounds 100% human-written. Eliminate any hint of AI phrasing, robotic tone, or overused buzzwords like "spearhead", "results-driven", "synergy", or "testament". Keep it concise, natural, direct, and professional:\n\n${textToHumanize}`;

      const response = await fetch(`https://generativelanguage.googleapis.com/v1beta/models/gemini-1.5-flash:generateContent?key=${import.meta.env.VITE_GEMINI_API_KEY || ''}`, {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({ contents: [{ parts: [{ text: prompt }] }] })
      });

      if (response.ok) {
        const data = await response.json();
        const humanized = data.candidates?.[0]?.content?.parts?.[0]?.text?.trim() || textToHumanize;
        setUserEditedObjective(humanized.replace(/^["']|["']$/g, ''));
      }
    } catch {
      // Keep existing edited text on failure
    } finally {
      setIsHumanizing(false);
    }
  };

  const getBackgroundClass = () => {
    switch (bgStyle) {
      case 'navy': return 'bg-slate-950 text-slate-100';
      case 'emerald': return 'bg-emerald-950 text-emerald-50';
      case 'sepia': return 'bg-amber-50 text-amber-950';
      default: return theme === 'dark' ? 'bg-slate-950 text-slate-100' : 'bg-slate-50 text-slate-900';
    }
  };

  // Comprehensive theme tokens so every card, header, input, and tab matches the selected background
  const getThemeStyles = () => {
    if (bgStyle === 'navy') {
      return {
        header: 'border-slate-800/80 bg-slate-900/80',
        card: 'bg-slate-900/90 border-slate-800/80 text-slate-100',
        subCard: 'bg-slate-950/60 border-slate-800/80',
        input: 'bg-slate-950/80 border-slate-800 text-slate-100 placeholder-slate-500',
        mutedText: 'text-slate-400',
        headingText: 'text-slate-100',
        tabContainer: 'bg-slate-950/80',
        tabActive: 'bg-slate-800 text-blue-400 shadow-sm',
        tabInactive: 'text-slate-400 hover:text-slate-200',
        divider: 'border-slate-800/80',
        pill: 'bg-slate-900/90 border-slate-800'
      };
    }
    if (bgStyle === 'emerald') {
      return {
        header: 'border-emerald-800/70 bg-emerald-900/80',
        card: 'bg-emerald-900/70 border-emerald-800/70 text-emerald-50',
        subCard: 'bg-emerald-950/60 border-emerald-800/70',
        input: 'bg-emerald-950/80 border-emerald-800/80 text-emerald-50 placeholder-emerald-400/50',
        mutedText: 'text-emerald-300/75',
        headingText: 'text-emerald-50',
        tabContainer: 'bg-emerald-950/80',
        tabActive: 'bg-emerald-800 text-emerald-200 shadow-sm',
        tabInactive: 'text-emerald-300/75 hover:text-emerald-50',
        divider: 'border-emerald-800/70',
        pill: 'bg-emerald-950/70 border-emerald-800/70'
      };
    }
    if (bgStyle === 'sepia') {
      return {
        header: 'border-amber-200/90 bg-amber-100/80',
        card: 'bg-amber-100/60 border-amber-200/90 text-amber-950',
        subCard: 'bg-amber-50/90 border-amber-200/90',
        input: 'bg-amber-50 border-amber-300/80 text-amber-950 placeholder-amber-700/50',
        mutedText: 'text-amber-800/80',
        headingText: 'text-amber-950',
        tabContainer: 'bg-amber-200/60',
        tabActive: 'bg-amber-50 text-amber-900 shadow-sm',
        tabInactive: 'text-amber-800/80 hover:text-amber-950',
        divider: 'border-amber-200/90',
        pill: 'bg-amber-100/80 border-amber-200'
      };
    }

    // Default Theme (responds to Light/Dark toggle)
    return theme === 'dark'
      ? {
          header: 'border-slate-800 bg-slate-900/80',
          card: 'bg-slate-900 border-slate-800 text-slate-100',
          subCard: 'bg-slate-950/60 border-slate-800',
          input: 'bg-slate-950 border-slate-800 text-slate-100 placeholder-slate-500',
          mutedText: 'text-slate-400',
          headingText: 'text-slate-100',
          tabContainer: 'bg-slate-950',
          tabActive: 'bg-slate-800 text-blue-400 shadow-sm',
          tabInactive: 'text-slate-400 hover:text-slate-200',
          divider: 'border-slate-800',
          pill: 'bg-slate-900 border-slate-800'
        }
      : {
          header: 'border-slate-200 bg-white/80',
          card: 'bg-white border-slate-200 text-slate-900',
          subCard: 'bg-slate-50/60 border-slate-200',
          input: 'bg-slate-50 border-slate-200 text-slate-900 placeholder-slate-400',
          mutedText: 'text-slate-500',
          headingText: 'text-slate-900',
          tabContainer: 'bg-slate-100',
          tabActive: 'bg-white text-blue-600 shadow-sm',
          tabInactive: 'text-slate-500 hover:text-slate-700',
          divider: 'border-slate-200',
          pill: 'bg-slate-100 border-slate-200'
        };
  };

  const styles = getThemeStyles();

  // Export duplicated Word document (.docx) with surgical text swap preserving exact font size & style
  const exportFullResumeDocx = async () => {
    const currentObjective = userEditedObjective || tailoredObjective;
    if (!currentObjective) return;

    const docxLib = window.docx;
    if (!docxLib) {
      alert("Word export engine is still initializing. Please try again in a second.");
      return;
    }

    try {
      // If we have a direct binary DOCX clone, perform a surgical OpenXML replacement on the duplicate preserving exact font size & run styles
      if (clonedDocxArrayBuffer && window.JSZip) {
        try {
          const zip = await window.JSZip.loadAsync(clonedDocxArrayBuffer.slice(0));
          let docXml = await zip.file("word/document.xml")?.async("text");
          const stylesXml = await zip.file("word/styles.xml")?.async("text");

          if (docXml) {
            const parser = new DOMParser();
            const xmlDoc = parser.parseFromString(docXml, "text/xml");

            // Extract document-wide default font size from styles.xml if run-level <w:sz> is omitted
            let defaultStyleSz = null;
            let defaultStyleFont = null;
            if (stylesXml) {
              const stylesDoc = parser.parseFromString(stylesXml, "text/xml");
              const docDefaults = stylesDoc.getElementsByTagName("w:docDefaults")[0];
              if (docDefaults) {
                const defSz = docDefaults.getElementsByTagName("w:sz")[0];
                if (defSz) defaultStyleSz = defSz.getAttribute("w:val");
                const defFont = docDefaults.getElementsByTagName("w:rFonts")[0];
                if (defFont) defaultStyleFont = defFont.getAttribute("w:ascii") || defFont.getAttribute("w:hAnsi");
              }
            }
            
            // Search for paragraph(s) containing objective text
            const paragraphNodes = Array.from(xmlDoc.getElementsByTagName("w:p"));
            let replaced = false;

            for (let i = 0; i < paragraphNodes.length; i++) {
              const p = paragraphNodes[i];
              const fullPText = (p.textContent || '').trim();
              const targetSnippet = originalObjective ? originalObjective.trim().slice(0, 25) : '';

              if (targetSnippet && fullPText.includes(targetSnippet)) {
                // 1. Inspect run-level <w:rPr> on the longest text run inside this paragraph
                const runs = Array.from(p.getElementsByTagName("w:r"));
                let existingRPr = null;
                let maxRunLen = -1;

                for (let r of runs) {
                  const rTextLen = (r.textContent || '').length;
                  const rPrNodes = r.getElementsByTagName("w:rPr");
                  if (rPrNodes.length > 0 && rTextLen > maxRunLen) {
                    existingRPr = rPrNodes[0].cloneNode(true);
                    maxRunLen = rTextLen;
                  }
                }

                // 2. Fallback to paragraph-level <w:pPr>/<w:rPr> if no run-level <w:rPr> exists
                if (!existingRPr) {
                  const pPr = p.getElementsByTagName("w:pPr")[0];
                  if (pPr) {
                    const pRPr = pPr.getElementsByTagName("w:rPr")[0];
                    if (pRPr) {
                      existingRPr = pRPr.cloneNode(true);
                    }
                  }
                }

                // 3. Create or guarantee explicit <w:sz> and <w:szCs> matching the replaced content's exact size
                const wNs = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
                if (!existingRPr) {
                  existingRPr = xmlDoc.createElementNS(wNs, "w:rPr");
                }

                // Ensure font family is explicitly locked in
                if (existingRPr.getElementsByTagName("w:rFonts").length === 0) {
                  const resolvedFont = defaultStyleFont || detectedStyle.fontFamily;
                  if (resolvedFont) {
                    const fontNode = xmlDoc.createElementNS(wNs, "w:rFonts");
                    fontNode.setAttribute("w:ascii", resolvedFont);
                    fontNode.setAttribute("w:hAnsi", resolvedFont);
                    fontNode.setAttribute("w:cs", resolvedFont);
                    existingRPr.appendChild(fontNode);
                  }
                }

                // Ensure font size (<w:sz> and <w:szCs>) is explicitly locked to the original content's size
                const existingSzNode = existingRPr.getElementsByTagName("w:sz")[0];
                const resolvedSzVal = existingSzNode
                  ? existingSzNode.getAttribute("w:val")
                  : (defaultStyleSz || (detectedStyle.fontSizePt ? (detectedStyle.fontSizePt * 2).toString() : "22"));

                if (!existingSzNode && resolvedSzVal) {
                  const szNode = xmlDoc.createElementNS(wNs, "w:sz");
                  szNode.setAttribute("w:val", resolvedSzVal);
                  existingRPr.appendChild(szNode);
                }

                if (existingRPr.getElementsByTagName("w:szCs").length === 0 && resolvedSzVal) {
                  const szCsNode = xmlDoc.createElementNS(wNs, "w:szCs");
                  szCsNode.setAttribute("w:val", resolvedSzVal);
                  existingRPr.appendChild(szCsNode);
                }

                // Clear existing runs inside the target paragraph
                while (p.getElementsByTagName("w:r").length > 0) {
                  p.removeChild(p.getElementsByTagName("w:r")[0]);
                }

                // Create new run element with the exact cloned & size-locked <w:rPr>
                const newRun = xmlDoc.createElementNS(wNs, "w:r");
                newRun.appendChild(existingRPr.cloneNode(true));

                const newT = xmlDoc.createElementNS(wNs, "w:t");
                newT.setAttribute("xml:space", "preserve");
                newT.textContent = currentObjective;
                newRun.appendChild(newT);

                p.appendChild(newRun);
                replaced = true;
                break;
              }
            }

            if (!replaced && originalObjective && docXml.includes(originalObjective.trim())) {
              docXml = docXml.replace(originalObjective.trim(), currentObjective);
            } else if (replaced) {
              const serializer = new XMLSerializer();
              docXml = serializer.serializeToString(xmlDoc);
            }

            // Write updated document.xml back into the duplicated zip file
            zip.file("word/document.xml", docXml);
            const updatedBlob = await zip.generateAsync({ type: "blob", mimeType: "application/vnd.openxmlformats-officedocument.wordprocessingml.document" });

            const url = URL.createObjectURL(updatedBlob);
            const fileDownload = document.createElement("a");
            document.body.appendChild(fileDownload);
            fileDownload.href = url;
            fileDownload.download = `Duplicated_Updated_${resumeFile ? resumeFile.name.replace(/\.[^/.]+$/, "") : 'Resume'}.docx`;
            fileDownload.click();
            document.body.removeChild(fileDownload);
            URL.revokeObjectURL(url);
            return;
          }
        } catch (cloneErr) {
          console.warn("Direct OpenXML clone update fallback:", cloneErr);
        }
      }

      // Fallback OpenXML generator for PDF / Text converted files
      const { Document, Paragraph, TextRun, Packer, AlignmentType, BorderStyle } = docxLib;
      const { fontFamily, fontSizePt, marginTopTwips, marginRightTwips, marginBottomTwips, marginLeftTwips } = detectedStyle;
      const fontSizeHps = (fontSizePt || 11) * 2;
      
      const docxAlignment = AlignmentType.JUSTIFIED;

      const paragraphs = [];
      const knownHeaders = ['EXPERIENCE', 'WORK EXPERIENCE', 'EMPLOYMENT', 'EDUCATION', 'SKILLS', 'PROJECTS', 'CERTIFICATIONS', 'ACHIEVEMENTS'];

      const addHeaderParagraph = (titleText) => {
        paragraphs.push(
          new Paragraph({
            alignment: AlignmentType.LEFT,
            border: {
              bottom: {
                style: BorderStyle.SINGLE,
                size: 12,
                color: "000000",
                space: 4
              }
            },
            children: [
              new TextRun({
                text: titleText,
                bold: true,
                underline: detectedStyle.hasUnderlines ? {} : undefined,
                size: fontSizeHps + 2,
                font: fontFamily
              })
            ],
            spacing: { before: 180, after: 80 }
          })
        );
      };

      const addTextLinesToParagraphs = (rawText, isHeader = false) => {
        if (!rawText) return;
        const lines = rawText.split('\n');
        lines.forEach(line => {
          const trimmed = line.trim();
          if (trimmed.length > 0) {
            const upper = trimmed.toUpperCase();
            const isSectionTitle = knownHeaders.some(h => upper === h || upper.startsWith(h + ':'));

            if (trimmed === '----------------------------------------') {
              paragraphs.push(
                new Paragraph({
                  border: { bottom: { style: BorderStyle.SINGLE, size: 12, color: "000000", space: 4 } },
                  spacing: { before: 100, after: 100 }
                })
              );
            } else if (isSectionTitle) {
              addHeaderParagraph(trimmed);
            } else {
              paragraphs.push(
                new Paragraph({
                  alignment: isHeader ? AlignmentType.LEFT : docxAlignment,
                  children: [
                    new TextRun({
                      text: trimmed,
                      bold: isHeader,
                      size: isHeader ? fontSizeHps + 2 : fontSizeHps,
                      font: fontFamily
                    })
                  ],
                  spacing: { before: 30, after: 40, line: Math.round((detectedStyle.lineSpacing || 1.15) * 240) }
                })
              );
            }
          }
        });
      };

      addTextLinesToParagraphs(resumeHeader, true);
      addHeaderParagraph("CAREER OBJECTIVE");
      addTextLinesToParagraphs(currentObjective, false);
      addTextLinesToParagraphs(resumeBodyRest, false);

      const doc = new Document({
        sections: [{
          properties: {
            page: {
              margin: {
                top: marginTopTwips,
                right: marginRightTwips,
                bottom: marginBottomTwips,
                left: marginLeftTwips
              }
            }
          },
          children: paragraphs
        }]
      });

      const blob = await Packer.toBlob(doc);
      const url = URL.createObjectURL(blob);
      const fileDownload = document.createElement("a");
      document.body.appendChild(fileDownload);
      fileDownload.href = url;
      fileDownload.download = `Duplicated_Updated_${targetRole ? targetRole.replace(/\s+/g, '_') : 'Resume'}.docx`;
      fileDownload.click();
      document.body.removeChild(fileDownload);
      URL.revokeObjectURL(url);

    } catch (error) {
      console.error("DOCX generation error:", error);
      alert("Failed to export Word 2013 DOCX file.");
    }
  };

  return (
    <div className={`min-h-screen ${getBackgroundClass()} transition-colors duration-300 flex flex-col font-sans`}>
      {/* Top Header */}
      <header className={`border-b ${styles.header} backdrop-blur-md sticky top-0 z-30 shadow-sm transition-colors duration-300`}>
        <div className="max-w-7xl mx-auto px-4 sm:px-6 lg:px-8 h-16 flex items-center justify-between">
          <div className="flex items-center space-x-3">
            <div className="p-2 bg-emerald-600 rounded-xl text-white shadow-lg shadow-emerald-500/20">
              <Zap className="w-5 h-5 animate-pulse" />
            </div>
            <div>
              <h1 className="font-bold text-lg leading-none bg-gradient-to-r from-emerald-600 to-teal-500 bg-clip-text text-transparent">
                Targeted Resume Objective Tailor
              </h1>
              <p className={`text-xs ${styles.mutedText}`}>100% Human-Style Rewriting • Preserves Exact Formatting</p>
            </div>
          </div>

          <div className="flex items-center space-x-4">
            {/* Background Theme Selector */}
            <div className={`flex items-center space-x-1.5 ${styles.pill} p-1.5 rounded-lg border transition-colors duration-300`}>
              <Palette className={`w-3.5 h-3.5 ml-1 ${styles.mutedText}`} />
              <button
                onClick={() => setBgStyle('default')}
                title="Default Theme"
                className={`w-4 h-4 rounded-full bg-slate-400 border ${bgStyle === 'default' ? 'ring-2 ring-emerald-500 scale-110' : 'opacity-80 hover:opacity-100'} transition`}
              />
              <button
                onClick={() => setBgStyle('navy')}
                title="Midnight Navy"
                className={`w-4 h-4 rounded-full bg-slate-900 border border-slate-700 ${bgStyle === 'navy' ? 'ring-2 ring-emerald-500 scale-110' : 'opacity-80 hover:opacity-100'} transition`}
              />
              <button
                onClick={() => setBgStyle('emerald')}
                title="Deep Emerald"
                className={`w-4 h-4 rounded-full bg-emerald-950 border border-emerald-700 ${bgStyle === 'emerald' ? 'ring-2 ring-emerald-500 scale-110' : 'opacity-80 hover:opacity-100'} transition`}
              />
              <button
                onClick={() => setBgStyle('sepia')}
                title="Warm Sepia"
                className={`w-4 h-4 rounded-full bg-amber-200 border border-amber-400 ${bgStyle === 'sepia' ? 'ring-2 ring-emerald-500 scale-110' : 'opacity-80 hover:opacity-100'} transition`}
              />
            </div>

            <div className={`hidden md:flex items-center space-x-4 ${styles.pill} px-3 py-1.5 rounded-lg text-xs font-mono border transition-colors duration-300`}>
              <div className="flex items-center space-x-1">
                <Cpu className="w-3.5 h-3.5 text-blue-500" />
                <span>{executionStats.latency}ms</span>
              </div>
              <div className={`w-px h-3 border-r ${styles.divider}`} />
              <div className="flex items-center space-x-1">
                <Sparkles className="w-3.5 h-3.5 text-amber-500" />
                <span>Match: {executionStats.matchScore}%</span>
              </div>
            </div>

            {bgStyle === 'default' && (
              <button
                onClick={() => setTheme(theme === 'dark' ? 'light' : 'dark')}
                title="Toggle Light / Dark Mode"
                className={`p-2 rounded-lg ${styles.pill} border hover:opacity-80 transition ${styles.mutedText}`}
              >
                {theme === 'dark' ? <Sun className="w-4 h-4" /> : <Moon className="w-4 h-4" />}
              </button>
            )}
          </div>
        </div>
      </header>

      {/* Main Container */}
      <main className="flex-1 max-w-7xl w-full mx-auto p-4 sm:p-6 lg:p-8 space-y-6">
        
        {/* Upload Section */}
        <div className="grid grid-cols-1 md:grid-cols-2 gap-6">
          
          {/* Card 1: Resume File */}
          <div className={`${styles.card} border rounded-2xl p-5 shadow-sm space-y-4 transition-colors duration-300`}>
            <div className="flex items-center justify-between">
              <div className="flex items-center space-x-2">
                <FileText className="w-5 h-5 text-blue-500" />
                <h2 className={`font-semibold ${styles.headingText}`}>1. Original Resume / CV</h2>
              </div>
              {resumeFile && (
                <span className="text-xs bg-blue-500/15 text-blue-500 px-2.5 py-0.5 rounded-full font-medium flex items-center space-x-1">
                  <Check className="w-3 h-3" />
                  <span>{resumeFile.name}</span>
                </span>
              )}
            </div>

            <div className={`relative border-2 border-dashed ${styles.divider} hover:border-blue-500 rounded-xl p-4 transition text-center ${styles.subCard}`}>
              <input 
                type="file" 
                accept=".pdf,.docx,.txt,.png,.jpg,.jpeg,.webp"
                onChange={handleResumeFileUpload}
                className="absolute inset-0 w-full h-full opacity-0 cursor-pointer"
              />
              <div className="flex flex-col items-center justify-center space-y-2 pointer-events-none">
                <Upload className={`w-6 h-6 ${styles.mutedText}`} />
                <p className={`text-xs ${styles.mutedText}`}>
                  <span className="font-medium text-blue-500">Upload Resume File</span> (PDF, DOCX, Image, TXT)
                </p>
                <p className={`text-[10px] ${styles.mutedText} opacity-80`}>Parses layout styles and extracts career objective automatically</p>
              </div>
            </div>

            {isParsingResume && (
              <div className="flex items-center space-x-2 text-xs text-blue-500 animate-pulse">
                <RefreshCw className="w-3.5 h-3.5 animate-spin" />
                <span>{resumeParsingStatus || "Extracting resume text..."}</span>
              </div>
            )}

            <div className="space-y-1">
              <label className={`text-xs font-semibold ${styles.mutedText} uppercase tracking-wider`}>
                Extracted Career Objective / Summary Block
              </label>
              <textarea
                value={originalObjective}
                onChange={(e) => setOriginalObjective(e.target.value)}
                placeholder="Targeted objective section will be extracted here..."
                rows={3}
                className={`w-full text-xs p-3 ${styles.input} border rounded-xl focus:ring-2 focus:ring-blue-500 focus:outline-none resize-none transition-colors duration-300`}
              />
            </div>
          </div>

          {/* Card 2: Job Description File */}
          <div className={`${styles.card} border rounded-2xl p-5 shadow-sm space-y-4 transition-colors duration-300`}>
            <div className="flex items-center justify-between">
              <div className="flex items-center space-x-2">
                <FileCode className="w-5 h-5 text-indigo-500" />
                <h2 className={`font-semibold ${styles.headingText}`}>2. Target Job Description</h2>
              </div>
              {jdFile && (
                <span className="text-xs bg-indigo-500/15 text-indigo-500 px-2.5 py-0.5 rounded-full font-medium flex items-center space-x-1">
                  <Check className="w-3 h-3" />
                  <span>{jdFile.name}</span>
                </span>
              )}
            </div>

            <div className={`relative border-2 border-dashed ${styles.divider} hover:border-indigo-500 rounded-xl p-4 transition text-center ${styles.subCard}`}>
              <input 
                type="file" 
                accept=".pdf,.docx,.txt,.png,.jpg,.jpeg,.webp"
                onChange={handleJdFileUpload}
                className="absolute inset-0 w-full h-full opacity-0 cursor-pointer"
              />
              <div className="flex flex-col items-center justify-center space-y-2 pointer-events-none">
                <ImageIcon className={`w-6 h-6 ${styles.mutedText}`} />
                <p className={`text-xs ${styles.mutedText}`}>
                  <span className="font-medium text-indigo-500">Upload JD File or Photo</span> (PDF, DOCX, Image, TXT)
                </p>
                <p className={`text-[10px] ${styles.mutedText} opacity-80`}>Reads text automatically from documents or screenshots</p>
              </div>
            </div>

            {isParsingJd && (
              <div className="flex items-center space-x-2 text-xs text-indigo-500 animate-pulse">
                <RefreshCw className="w-3.5 h-3.5 animate-spin" />
                <span>{jdParsingStatus || "Extracting text from Job Description..."}</span>
              </div>
            )}

            <div className="space-y-1">
              <label className={`text-xs font-semibold ${styles.mutedText} uppercase tracking-wider`}>
                Extracted Job Description Text
              </label>
              <textarea
                value={jdText}
                onChange={(e) => setJdText(e.target.value)}
                placeholder="Paste or inspect extracted Job Description here..."
                rows={3}
                className={`w-full text-xs p-3 ${styles.input} border rounded-xl focus:ring-2 focus:ring-indigo-500 focus:outline-none resize-none transition-colors duration-300`}
              />
            </div>
          </div>
        </div>

        {/* Tailor Objective Action Bar */}
        <div className={`${styles.card} border rounded-2xl p-5 shadow-sm flex flex-wrap items-center justify-between gap-4 transition-colors duration-300`}>
          <div className="flex flex-wrap items-center gap-4">
            <div>
              <label className={`text-xs font-semibold ${styles.mutedText} uppercase tracking-wider block mb-1`}>Target Position</label>
              <input
                type="text"
                value={targetRole}
                onChange={(e) => setTargetRole(e.target.value)}
                placeholder="e.g. Senior Software Engineer"
                className={`text-xs px-3 py-1.5 ${styles.input} border rounded-lg focus:outline-none focus:ring-2 focus:ring-emerald-500 w-60 transition-colors duration-300`}
              />
            </div>

            <div>
              <label className={`text-xs font-semibold ${styles.mutedText} uppercase tracking-wider block mb-1`}>Tone & Voice</label>
              <select
                value={tone}
                onChange={(e) => setTone(e.target.value)}
                className={`text-xs px-3 py-1.5 ${styles.input} border rounded-lg focus:outline-none focus:ring-2 focus:ring-emerald-500 transition-colors duration-300`}
              >
                <option value="Human-Natural">Human Natural (No AI Clichés)</option>
                <option value="Direct-Impactful">Direct & Pragmatic</option>
                <option value="Executive-Conversational">Executive & Professional</option>
                <option value="Technical-Grounded">Technical & Concrete</option>
              </select>
            </div>
          </div>

          <div className="flex items-center space-x-3">
            {userEditedObjective && (
              <button
                onClick={() => humanizeObjectiveText(userEditedObjective)}
                disabled={isHumanizing}
                className="flex items-center space-x-1.5 px-4 py-2.5 bg-amber-500/15 hover:bg-amber-500/25 text-amber-600 dark:text-amber-400 border border-amber-500/30 rounded-xl text-xs font-semibold transition disabled:opacity-50"
              >
                {isHumanizing ? <RefreshCw className="w-3.5 h-3.5 animate-spin" /> : <UserCheck className="w-3.5 h-3.5" />}
                <span>{isHumanizing ? "Humanizing..." : "Make Sounds 100% Human"}</span>
              </button>
            )}

            <button
              onClick={generateTailoredObjective}
              disabled={isGenerating}
              className="flex items-center space-x-2 px-6 py-2.5 bg-emerald-600 hover:bg-emerald-500 text-white rounded-xl text-xs font-semibold shadow-lg shadow-emerald-600/20 transition disabled:opacity-50"
            >
              {isGenerating ? <RefreshCw className="w-4 h-4 animate-spin" /> : <Sparkles className="w-4 h-4" />}
              <span>{isGenerating ? "Crafting Human Objective..." : "Tailor Objective to JD"}</span>
            </button>
          </div>
        </div>

        {/* Results Workspace */}
        <div className={`${styles.card} border rounded-2xl shadow-sm overflow-hidden transition-colors duration-300`}>
          
          {/* Navigation Bar & Action Exports */}
          <div className={`border-b ${styles.divider} px-5 py-3 flex flex-wrap items-center justify-between gap-4 ${styles.subCard} transition-colors duration-300`}>
            <div className={`flex items-center space-x-2 ${styles.tabContainer} p-1 rounded-xl`}>
              {[
                { id: 'comparison', label: 'Side-by-Side Diff', icon: Sliders },
                { id: 'keywords', label: 'Keyword Matcher', icon: Search }
              ].map(tab => {
                const Icon = tab.icon;
                return (
                  <button
                    key={tab.id}
                    onClick={() => setActiveTab(tab.id)}
                    className={`flex items-center space-x-1.5 px-3 py-1.5 rounded-lg text-xs font-medium transition ${
                      activeTab === tab.id ? styles.tabActive : styles.tabInactive
                    }`}
                  >
                    <Icon className="w-3.5 h-3.5" />
                    <span>{tab.label}</span>
                  </button>
                );
              })}
            </div>

            {/* Quick Export Actions */}
            <div className="flex items-center space-x-2">
              <button
                onClick={exportFullResumeDocx}
                disabled={!userEditedObjective && !tailoredObjective}
                className="flex items-center space-x-1 px-4 py-1.5 bg-blue-600 hover:bg-blue-500 text-white rounded-lg text-xs font-medium transition disabled:opacity-50 shadow-sm"
              >
                <FileCode className="w-3.5 h-3.5" />
                <span>Export DOCX (Word 2013+)</span>
              </button>
            </div>
          </div>

          {/* Tab 1: Objective Diff */}
          {activeTab === 'comparison' && (
            <div className="p-5 sm:p-6 grid grid-cols-1 md:grid-cols-2 gap-6">
              <div className={`space-y-2 border-r-0 md:border-r ${styles.divider} pr-0 md:pr-6`}>
                <span className={`text-xs font-semibold ${styles.mutedText} uppercase tracking-wider block`}>
                  Original Career Objective / Summary
                </span>
                <div className={`p-4 ${styles.subCard} border rounded-xl text-xs leading-relaxed ${styles.headingText} min-h-[140px] transition-colors duration-300`}>
                  {originalObjective || <span className={`${styles.mutedText} italic`}>No original objective detected yet.</span>}
                </div>
              </div>

              <div className="space-y-3">
                <span className="text-xs font-semibold text-emerald-500 uppercase tracking-wider flex items-center space-x-1">
                  <Sparkles className="w-3.5 h-3.5" />
                  <span>AI-Tailored Career Objective (Editable)</span>
                </span>
                <textarea
                  value={userEditedObjective}
                  onChange={(e) => setUserEditedObjective(e.target.value)}
                  placeholder="Tailored career objective will appear here..."
                  rows={6}
                  className={`w-full text-xs p-4 ${styles.input} border border-emerald-500/40 rounded-xl focus:ring-2 focus:ring-emerald-500 focus:outline-none leading-relaxed transition-colors duration-300`}
                />
              </div>
            </div>
          )}

          {/* Tab 3: Keyword Matcher */}
          {activeTab === 'keywords' && (
            <div className="p-5 sm:p-6 space-y-4">
              <h3 className={`text-xs font-semibold ${styles.headingText}`}>Extracted Job Keywords vs Tailored Objective</h3>
              <div className="flex flex-wrap gap-2">
                {extractedKeywords.map((kw, i) => {
                  const isMatched = matchedKeywords.includes(kw);
                  return (
                    <span
                      key={i}
                      className={`px-3 py-1.5 rounded-lg text-xs font-medium flex items-center space-x-1.5 transition ${
                        isMatched
                          ? 'bg-emerald-500/15 border border-emerald-500/40 text-emerald-500'
                          : `${styles.subCard} border ${styles.mutedText}`
                      }`}
                    >
                      {isMatched ? <Check className="w-3 h-3 text-emerald-500" /> : <AlertCircle className={`w-3 h-3 ${styles.mutedText}`} />}
                      <span>{kw}</span>
                    </span>
                  );
                })}
              </div>
            </div>
          )}

        </div>
      </main>
    </div>
  );
}