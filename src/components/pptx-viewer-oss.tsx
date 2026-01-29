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
} from "lucide-react";
import { Button } from "@/components/ui/button";
import { cn } from "@/lib/utils";

type PPTXPreviewerType = {
  preview: (file: ArrayBuffer) => Promise<unknown>;
  load: (file: ArrayBuffer) => Promise<unknown>;
  renderSingleSlide: (slideIndex: number) => void;
  slideCount: number;
  currentIndex: number;
  destroy: () => void;
};

export function PptxViewerOSS() {
  const [file, setFile] = useState<File | null>(null);
  const [slideCount, setSlideCount] = useState(0);
  const [currentSlide, setCurrentSlide] = useState(0);
  const [isLoading, setIsLoading] = useState(false);
  const [error, setError] = useState<string | null>(null);
  const [isFullscreen, setIsFullscreen] = useState(false);

  const containerRef = useRef<HTMLDivElement>(null);
  const slideContainerRef = useRef<HTMLDivElement>(null);
  const previewerRef = useRef<PPTXPreviewerType | null>(null);

  const processFile = useCallback(async (file: File) => {
    setIsLoading(true);
    setError(null);
    setSlideCount(0);
    setCurrentSlide(0);

    // Clean up previous previewer
    if (previewerRef.current) {
      previewerRef.current.destroy();
      previewerRef.current = null;
    }

    try {
      // Dynamic import pptx-preview
      const pptxPreview = await import("pptx-preview");

      const arrayBuffer = await file.arrayBuffer();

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
      setFile(file);
    } catch (err) {
      console.error("Error parsing PPTX:", err);
      setError(
        err instanceof Error
          ? err.message
          : "Failed to parse PowerPoint file. Make sure it's a valid .pptx file."
      );
    } finally {
      setIsLoading(false);
    }
  }, []);

  const onDrop = useCallback(
    (acceptedFiles: File[]) => {
      const file = acceptedFiles[0];
      if (file) {
        processFile(file);
      }
    },
    [processFile]
  );

  const { getRootProps, getInputProps, isDragActive } = useDropzone({
    onDrop,
    accept: {
      "application/vnd.openxmlformats-officedocument.presentationml.presentation":
        [".pptx"],
    },
    multiple: false,
  });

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
    setFile(null);
    setSlideCount(0);
    setCurrentSlide(0);
    setError(null);
  };

  // Cleanup on unmount
  useEffect(() => {
    return () => {
      if (previewerRef.current) {
        previewerRef.current.destroy();
      }
    };
  }, []);

  // Upload view
  if (!file && !isLoading) {
    return (
      <div className="w-full max-w-3xl mx-auto p-6">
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

        {error && (
          <div className="mt-4 p-4 bg-red-50 dark:bg-red-950/30 border border-red-200 dark:border-red-800 rounded-lg">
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
            <div className="w-16 h-16 rounded-full bg-blue-100 dark:bg-blue-900 flex items-center justify-center animate-pulse">
              <Presentation className="w-8 h-8 text-blue-500" />
            </div>
            <div>
              <p className="text-lg font-medium text-gray-900 dark:text-gray-100">
                Processing presentation...
              </p>
              <p className="text-sm text-gray-500 dark:text-gray-400 mt-1">
                This may take a moment for large files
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
            {file?.name}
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
