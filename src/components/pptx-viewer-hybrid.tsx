"use client";

import { useCallback, useState, useRef, useEffect } from "react";
import { useDropzone } from "react-dropzone";
import {
  Upload,
  ChevronLeft,
  ChevronRight,
  Maximize2,
  Minimize2,
  Presentation,
  X,
  Link,
  Loader2,
  AlertCircle,
} from "lucide-react";
import { Button } from "@/components/ui/button";
import { Input } from "@/components/ui/input";
import { cn } from "@/lib/utils";
import {
  isSharePointOrOneDriveUrl,
  downloadSharedFile,
  tryDirectDownload,
  extractFileName,
} from "@/lib/sharepoint-shares";

type PPTXPreviewerType = {
  preview: (file: ArrayBuffer) => Promise<unknown>;
  load: (file: ArrayBuffer) => Promise<unknown>;
  renderSingleSlide: (slideIndex: number) => void;
  slideCount: number;
  currentIndex: number;
  destroy: () => void;
};

type InputMode = "upload" | "url";

export function PptxViewerHybrid() {
  const [fileName, setFileName] = useState<string | null>(null);
  const [slideCount, setSlideCount] = useState(0);
  const [currentSlide, setCurrentSlide] = useState(0);
  const [isLoading, setIsLoading] = useState(false);
  const [error, setError] = useState<string | null>(null);
  const [isFullscreen, setIsFullscreen] = useState(false);
  const [inputMode, setInputMode] = useState<InputMode>("upload");
  const [urlInput, setUrlInput] = useState("");
  const [loadingMessage, setLoadingMessage] = useState("");

  const containerRef = useRef<HTMLDivElement>(null);
  const slideContainerRef = useRef<HTMLDivElement>(null);
  const previewerRef = useRef<PPTXPreviewerType | null>(null);

  const loadPresentation = useCallback(async (arrayBuffer: ArrayBuffer, name: string) => {
    // Clean up previous previewer
    if (previewerRef.current) {
      previewerRef.current.destroy();
      previewerRef.current = null;
    }

    // Dynamic import pptx-preview
    const pptxPreview = await import("pptx-preview");

    // Get the container element
    const container = slideContainerRef.current;
    if (!container) {
      throw new Error("Container not found");
    }

    // Clear container
    while (container.firstChild) {
      container.removeChild(container.firstChild);
    }

    // Initialize the previewer
    const previewer = pptxPreview.init(container, {
      mode: "slide",
      width: 960,
      height: 540,
    });

    previewerRef.current = previewer;

    // Load and preview the file
    await previewer.load(arrayBuffer);
    previewer.renderSingleSlide(0);

    setSlideCount(previewer.slideCount);
    setFileName(name);
  }, []);

  const processLocalFile = useCallback(async (file: File) => {
    setIsLoading(true);
    setError(null);
    setSlideCount(0);
    setCurrentSlide(0);
    setLoadingMessage("Processing file...");

    try {
      const arrayBuffer = await file.arrayBuffer();
      await loadPresentation(arrayBuffer, file.name);
    } catch (err) {
      console.error("Error parsing PPTX:", err);
      setError(
        err instanceof Error
          ? err.message
          : "Failed to parse PowerPoint file. Make sure it's a valid .pptx file."
      );
    } finally {
      setIsLoading(false);
      setLoadingMessage("");
    }
  }, [loadPresentation]);

  const processUrl = useCallback(async (url: string) => {
    setIsLoading(true);
    setError(null);
    setSlideCount(0);
    setCurrentSlide(0);

    try {
      let arrayBuffer: ArrayBuffer | null = null;
      let name = extractFileName(url) || "presentation.pptx";

      if (isSharePointOrOneDriveUrl(url)) {
        // Try Graph API first (Shares API)
        setLoadingMessage("Trying Microsoft Graph API...");
        try {
          arrayBuffer = await downloadSharedFile(url);
        } catch (graphError) {
          console.log("Graph API failed, trying direct download:", graphError);

          // Fall back to direct download hack
          setLoadingMessage("Trying direct download...");
          arrayBuffer = await tryDirectDownload(url);

          if (!arrayBuffer) {
            throw new Error(
              "Could not access this file. It may require authentication or the link may not be publicly shared. " +
              "Try downloading the file locally and using the drag & drop feature instead."
            );
          }
        }
      } else if (url.endsWith(".pptx") || url.includes(".pptx")) {
        // Direct URL to a .pptx file
        setLoadingMessage("Downloading file...");
        const response = await fetch(url);
        if (!response.ok) {
          throw new Error(`Failed to download: ${response.status} ${response.statusText}`);
        }
        arrayBuffer = await response.arrayBuffer();
      } else {
        throw new Error(
          "This doesn't appear to be a PowerPoint file URL. " +
          "Please enter a direct link to a .pptx file or a SharePoint/OneDrive sharing link."
        );
      }

      if (!arrayBuffer) {
        throw new Error("Failed to download the file");
      }

      setLoadingMessage("Processing presentation...");
      await loadPresentation(arrayBuffer, name);
    } catch (err) {
      console.error("Error loading from URL:", err);
      setError(
        err instanceof Error
          ? err.message
          : "Failed to load presentation from URL."
      );
    } finally {
      setIsLoading(false);
      setLoadingMessage("");
    }
  }, [loadPresentation]);

  const onDrop = useCallback(
    (acceptedFiles: File[]) => {
      const file = acceptedFiles[0];
      if (file) {
        processLocalFile(file);
      }
    },
    [processLocalFile]
  );

  const { getRootProps, getInputProps, isDragActive } = useDropzone({
    onDrop,
    accept: {
      "application/vnd.openxmlformats-officedocument.presentationml.presentation":
        [".pptx"],
    },
    multiple: false,
    noClick: inputMode === "url",
    noDrag: inputMode === "url",
  });

  const handleUrlSubmit = (e: React.FormEvent) => {
    e.preventDefault();
    if (urlInput.trim()) {
      processUrl(urlInput.trim());
    }
  };

  // Navigate to slide
  const goToSlide = useCallback((index: number) => {
    if (previewerRef.current && index >= 0 && index < slideCount) {
      previewerRef.current.renderSingleSlide(index);
      setCurrentSlide(index);
    }
  }, [slideCount]);

  // Keyboard navigation
  useEffect(() => {
    const handleKeyDown = (e: KeyboardEvent) => {
      if (slideCount === 0) return;
      if ((e.target as HTMLElement).tagName === "INPUT") return;

      switch (e.key) {
        case "ArrowLeft":
        case "ArrowUp":
          goToSlide(Math.max(0, currentSlide - 1));
          break;
        case "ArrowRight":
        case "ArrowDown":
        case " ":
          goToSlide(Math.min(slideCount - 1, currentSlide + 1));
          e.preventDefault();
          break;
        case "Home":
          goToSlide(0);
          break;
        case "End":
          goToSlide(slideCount - 1);
          break;
        case "Escape":
          if (isFullscreen) {
            document.exitFullscreen?.();
          }
          break;
      }
    };

    window.addEventListener("keydown", handleKeyDown);
    return () => window.removeEventListener("keydown", handleKeyDown);
  }, [slideCount, currentSlide, isFullscreen, goToSlide]);

  // Fullscreen handling
  useEffect(() => {
    const handleFullscreenChange = () => {
      setIsFullscreen(!!document.fullscreenElement);
    };

    document.addEventListener("fullscreenchange", handleFullscreenChange);
    return () =>
      document.removeEventListener("fullscreenchange", handleFullscreenChange);
  }, []);

  const toggleFullscreen = () => {
    if (!containerRef.current) return;

    if (isFullscreen) {
      document.exitFullscreen?.();
    } else {
      containerRef.current.requestFullscreen?.();
    }
  };

  const clearFile = () => {
    if (previewerRef.current) {
      previewerRef.current.destroy();
      previewerRef.current = null;
    }
    setFileName(null);
    setSlideCount(0);
    setCurrentSlide(0);
    setError(null);
    setUrlInput("");
  };

  // Cleanup on unmount
  useEffect(() => {
    return () => {
      if (previewerRef.current) {
        previewerRef.current.destroy();
      }
    };
  }, []);

  // Input view (upload or URL)
  if (!fileName && !isLoading) {
    return (
      <div className="w-full max-w-3xl mx-auto p-6">
        {/* Mode toggle */}
        <div className="flex justify-center mb-6">
          <div className="inline-flex rounded-lg border border-gray-200 dark:border-gray-700 p-1 bg-gray-50 dark:bg-gray-900">
            <button
              onClick={() => setInputMode("upload")}
              className={cn(
                "px-4 py-2 text-sm font-medium rounded-md transition-all",
                inputMode === "upload"
                  ? "bg-white dark:bg-gray-800 text-gray-900 dark:text-white shadow-sm"
                  : "text-gray-600 dark:text-gray-400 hover:text-gray-900 dark:hover:text-white"
              )}
            >
              <Upload className="w-4 h-4 inline-block mr-2" />
              Upload File
            </button>
            <button
              onClick={() => setInputMode("url")}
              className={cn(
                "px-4 py-2 text-sm font-medium rounded-md transition-all",
                inputMode === "url"
                  ? "bg-white dark:bg-gray-800 text-gray-900 dark:text-white shadow-sm"
                  : "text-gray-600 dark:text-gray-400 hover:text-gray-900 dark:hover:text-white"
              )}
            >
              <Link className="w-4 h-4 inline-block mr-2" />
              From URL
            </button>
          </div>
        </div>

        {inputMode === "upload" ? (
          <div
            {...getRootProps()}
            className={cn(
              "border-2 border-dashed rounded-2xl p-12 text-center cursor-pointer transition-all duration-200",
              isDragActive
                ? "border-blue-500 bg-blue-50 dark:bg-blue-950/30"
                : "border-gray-300 dark:border-gray-700 hover:border-gray-400 dark:hover:border-gray-600"
            )}
          >
            <input {...getInputProps()} />
            <div className="flex flex-col items-center gap-4">
              <div
                className={cn(
                  "w-16 h-16 rounded-full flex items-center justify-center transition-colors",
                  isDragActive
                    ? "bg-blue-100 dark:bg-blue-900"
                    : "bg-gray-100 dark:bg-gray-800"
                )}
              >
                {isDragActive ? (
                  <Presentation className="w-8 h-8 text-blue-500" />
                ) : (
                  <Upload className="w-8 h-8 text-gray-500 dark:text-gray-400" />
                )}
              </div>
              <div>
                <p className="text-lg font-medium text-gray-900 dark:text-gray-100">
                  {isDragActive
                    ? "Drop your presentation here"
                    : "Drag & drop a PowerPoint file"}
                </p>
                <p className="text-sm text-gray-500 dark:text-gray-400 mt-1">
                  or click to browse • Supports .pptx files
                </p>
              </div>
            </div>
          </div>
        ) : (
          <div className="border-2 border-dashed border-gray-300 dark:border-gray-700 rounded-2xl p-8">
            <form onSubmit={handleUrlSubmit} className="space-y-4">
              <div className="flex flex-col items-center gap-4">
                <div className="w-16 h-16 rounded-full bg-gray-100 dark:bg-gray-800 flex items-center justify-center">
                  <Link className="w-8 h-8 text-gray-500 dark:text-gray-400" />
                </div>
                <div className="text-center">
                  <p className="text-lg font-medium text-gray-900 dark:text-gray-100">
                    Enter a SharePoint or OneDrive link
                  </p>
                  <p className="text-sm text-gray-500 dark:text-gray-400 mt-1">
                    Works with publicly shared files or direct .pptx URLs
                  </p>
                </div>
              </div>

              <div className="flex gap-2">
                <Input
                  type="url"
                  value={urlInput}
                  onChange={(e) => setUrlInput(e.target.value)}
                  placeholder="https://sharepoint.com/... or https://example.com/file.pptx"
                  className="flex-1"
                />
                <Button type="submit" disabled={!urlInput.trim()}>
                  Load
                </Button>
              </div>

              <div className="text-xs text-gray-500 dark:text-gray-400 space-y-1">
                <p className="font-medium">Supported formats:</p>
                <ul className="list-disc list-inside space-y-0.5 ml-2">
                  <li>SharePoint sharing links</li>
                  <li>OneDrive sharing links</li>
                  <li>Direct .pptx file URLs</li>
                </ul>
                <p className="mt-2 text-yellow-600 dark:text-yellow-500">
                  Note: Private files may require authentication. For best results,
                  ensure the file is shared with &quot;Anyone with the link&quot;.
                </p>
              </div>
            </form>
          </div>
        )}

        {error && (
          <div className="mt-4 p-4 bg-red-50 dark:bg-red-950/30 border border-red-200 dark:border-red-800 rounded-lg flex gap-3">
            <AlertCircle className="w-5 h-5 text-red-500 flex-shrink-0 mt-0.5" />
            <p className="text-red-600 dark:text-red-400 text-sm">{error}</p>
          </div>
        )}
      </div>
    );
  }

  // Loading view
  if (isLoading) {
    return (
      <div className="w-full max-w-3xl mx-auto p-6">
        <div className="border-2 border-dashed border-gray-300 dark:border-gray-700 rounded-2xl p-12 text-center">
          <div className="flex flex-col items-center gap-4">
            <div className="w-16 h-16 rounded-full bg-blue-100 dark:bg-blue-900 flex items-center justify-center">
              <Loader2 className="w-8 h-8 text-blue-500 animate-spin" />
            </div>
            <div>
              <p className="text-lg font-medium text-gray-900 dark:text-gray-100">
                {loadingMessage || "Loading..."}
              </p>
              <p className="text-sm text-gray-500 dark:text-gray-400 mt-1">
                This may take a moment
              </p>
            </div>
          </div>
        </div>
      </div>
    );
  }

  // Viewer
  return (
    <div
      ref={containerRef}
      className={cn(
        "flex flex-col rounded-xl overflow-hidden border",
        isFullscreen
          ? "fixed inset-0 z-50 bg-black rounded-none border-0"
          : "w-full max-w-5xl mx-auto border-gray-200 dark:border-gray-800"
      )}
    >
      {/* Header */}
      <div
        className={cn(
          "flex items-center justify-between p-3 border-b",
          isFullscreen
            ? "bg-gray-900 border-gray-800"
            : "bg-white dark:bg-gray-900 border-gray-200 dark:border-gray-800"
        )}
      >
        <div className="flex items-center gap-3">
          <Presentation
            className={cn(
              "w-5 h-5",
              isFullscreen ? "text-gray-400" : "text-gray-500 dark:text-gray-400"
            )}
          />
          <span
            className={cn(
              "font-medium truncate max-w-[200px] sm:max-w-[400px]",
              isFullscreen ? "text-white" : "text-gray-900 dark:text-gray-100"
            )}
          >
            {fileName}
          </span>
        </div>

        <div className="flex items-center gap-2">
          <Button
            variant="ghost"
            size="sm"
            onClick={toggleFullscreen}
            className={isFullscreen ? "text-gray-300 hover:text-white hover:bg-gray-800" : ""}
          >
            {isFullscreen ? (
              <Minimize2 className="w-4 h-4" />
            ) : (
              <Maximize2 className="w-4 h-4" />
            )}
          </Button>
          {!isFullscreen && (
            <Button variant="ghost" size="sm" onClick={clearFile}>
              <X className="w-4 h-4" />
            </Button>
          )}
        </div>
      </div>

      {/* Slide display */}
      <div
        className={cn(
          "flex-1 flex items-center justify-center p-4 overflow-hidden min-h-[400px]",
          isFullscreen ? "bg-black" : "bg-gray-100 dark:bg-gray-950"
        )}
      >
        <div
          ref={slideContainerRef}
          className={cn(
            "w-full max-w-4xl bg-white rounded-lg shadow-xl overflow-hidden [&_.pptx-previewer-wrapper]:!bg-transparent [&_.pptx-slide]:!shadow-none",
            isFullscreen && "max-w-[90vw]"
          )}
          style={{ aspectRatio: "16/9" }}
        />
      </div>

      {/* Navigation footer */}
      <div
        className={cn(
          "flex items-center justify-center gap-4 p-3 border-t",
          isFullscreen
            ? "bg-gray-900 border-gray-800"
            : "bg-white dark:bg-gray-900 border-gray-200 dark:border-gray-800"
        )}
      >
        <Button
          variant="outline"
          size="sm"
          onClick={() => goToSlide(currentSlide - 1)}
          disabled={currentSlide === 0}
          className={isFullscreen ? "bg-gray-800 border-gray-700 text-white hover:bg-gray-700" : ""}
        >
          <ChevronLeft className="w-4 h-4 mr-1" />
          Previous
        </Button>

        <span
          className={cn(
            "text-sm font-medium min-w-[100px] text-center",
            isFullscreen ? "text-gray-300" : "text-gray-600 dark:text-gray-400"
          )}
        >
          {slideCount > 0 ? `${currentSlide + 1} / ${slideCount}` : "Loading..."}
        </span>

        <Button
          variant="outline"
          size="sm"
          onClick={() => goToSlide(currentSlide + 1)}
          disabled={currentSlide === slideCount - 1}
          className={isFullscreen ? "bg-gray-800 border-gray-700 text-white hover:bg-gray-700" : ""}
        >
          Next
          <ChevronRight className="w-4 h-4 ml-1" />
        </Button>
      </div>
    </div>
  );
}
