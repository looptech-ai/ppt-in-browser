import { Button } from "@/components/ui/button";
import { Card, CardContent, CardDescription, CardHeader, CardTitle } from "@/components/ui/card";
import { Separator } from "@/components/ui/separator";
import { ArrowRight, Shield, Zap, Eye, FileText, Lock, CheckCircle2 } from "lucide-react";

/**
 * SlideView Landing Page - looptech.ai
 *
 * Features:
 * - Dark theme with electric cyan accents
 * - Animated gradient hero background
 * - Feature cards showcasing enterprise capabilities
 * - Mock viewer preview section
 * - Fully responsive mobile-first design
 * - Accessibility: ARIA labels, semantic HTML, keyboard navigation
 *
 * @accessibility
 * - All interactive elements keyboard accessible
 * - Semantic HTML structure
 * - ARIA labels on icon buttons
 * - Focus states on all interactive elements
 */
export default function Home() {
  return (
    <div className="min-h-screen bg-background">
      {/* Header */}
      <header className="fixed top-0 left-0 right-0 z-50 border-b border-border/40 bg-background/80 backdrop-blur-lg">
        <div className="container mx-auto px-4 sm:px-6 lg:px-8">
          <div className="flex h-16 items-center justify-between">
            <div className="flex items-center gap-2">
              <div className="flex items-center gap-2">
                <div className="size-8 rounded-md bg-gradient-to-br from-primary to-cyan-400 flex items-center justify-center">
                  <FileText className="size-5 text-background" />
                </div>
                <div className="flex flex-col">
                  <span className="text-xs text-muted-foreground font-mono">looptech.ai</span>
                  <span className="text-sm font-semibold tracking-tight">SlideView</span>
                </div>
              </div>
            </div>
            <nav className="hidden md:flex items-center gap-6 text-sm">
              <a href="#features" className="text-muted-foreground hover:text-foreground transition-colors">
                Features
              </a>
              <a href="#preview" className="text-muted-foreground hover:text-foreground transition-colors">
                Preview
              </a>
              <a href="https://looptech.ai" className="text-muted-foreground hover:text-foreground transition-colors">
                About
              </a>
            </nav>
            <div className="flex items-center gap-3">
              <Button variant="ghost" size="sm" asChild>
                <a href="https://looptech.ai/contact">Contact</a>
              </Button>
              <Button size="sm" asChild>
                <a href="#demo">Try Demo</a>
              </Button>
            </div>
          </div>
        </div>
      </header>

      {/* Hero Section */}
      <section className="relative pt-32 pb-20 sm:pt-40 sm:pb-32 overflow-hidden">
        {/* Animated Gradient Background */}
        <div
          className="absolute inset-0 -z-10 animate-gradient opacity-20"
          style={{
            backgroundImage: 'linear-gradient(135deg, oklch(0.68 0.15 230), oklch(0.65 0.2 280), oklch(0.7 0.18 180))',
          }}
          aria-hidden="true"
        />

        {/* Grid Pattern Overlay */}
        <div
          className="absolute inset-0 -z-10 opacity-[0.03]"
          style={{
            backgroundImage: 'linear-gradient(oklch(0.98 0 0) 1px, transparent 1px), linear-gradient(90deg, oklch(0.98 0 0) 1px, transparent 1px)',
            backgroundSize: '64px 64px',
          }}
          aria-hidden="true"
        />

        <div className="container mx-auto px-4 sm:px-6 lg:px-8">
          <div className="mx-auto max-w-4xl text-center">
            <div className="inline-flex items-center gap-2 rounded-full border border-primary/20 bg-primary/10 px-3 py-1 text-xs font-medium text-primary mb-6">
              <Zap className="size-3" />
              Enterprise PowerPoint Viewer
            </div>

            <h1 className="text-4xl sm:text-5xl lg:text-6xl font-bold tracking-tight mb-6">
              View PowerPoints.
              <br />
              <span className="text-transparent bg-clip-text bg-gradient-to-r from-primary via-cyan-400 to-primary">
                No Login Walls.
              </span>
            </h1>

            <p className="text-lg sm:text-xl text-muted-foreground max-w-2xl mx-auto mb-8 leading-relaxed">
              SlideView delivers Microsoft-quality PowerPoint rendering from OneDrive without authentication friction.
              Built for enterprises that need secure, seamless presentation sharing.
            </p>

            <div className="flex flex-col sm:flex-row items-center justify-center gap-4 mb-12">
              <Button size="lg" asChild className="w-full sm:w-auto group">
                <a href="#demo" className="gap-2">
                  Try Demo
                  <ArrowRight className="size-4 transition-transform group-hover:translate-x-1" />
                </a>
              </Button>
              <Button size="lg" variant="outline" asChild className="w-full sm:w-auto">
                <a href="#features">Learn More</a>
              </Button>
            </div>

            {/* Trust Indicators */}
            <div className="flex flex-wrap items-center justify-center gap-6 text-sm text-muted-foreground">
              <div className="flex items-center gap-2">
                <CheckCircle2 className="size-4 text-primary" />
                Enterprise-Ready
              </div>
              <div className="flex items-center gap-2">
                <CheckCircle2 className="size-4 text-primary" />
                Microsoft OneDrive
              </div>
              <div className="flex items-center gap-2">
                <CheckCircle2 className="size-4 text-primary" />
                Zero End-User Auth
              </div>
            </div>
          </div>
        </div>
      </section>

      {/* Features Section */}
      <section id="features" className="py-20 sm:py-32 bg-muted/30">
        <div className="container mx-auto px-4 sm:px-6 lg:px-8">
          <div className="mx-auto max-w-2xl text-center mb-16">
            <h2 className="text-3xl sm:text-4xl font-bold mb-4">
              Built for Enterprise
            </h2>
            <p className="text-lg text-muted-foreground">
              Secure, scalable, and seamless PowerPoint viewing without the authentication headaches.
            </p>
          </div>

          <div className="grid md:grid-cols-3 gap-6 max-w-6xl mx-auto">
            {/* Feature 1 */}
            <Card className="border-border/50 hover:border-primary/50 transition-colors">
              <CardHeader>
                <div className="size-12 rounded-lg bg-primary/10 flex items-center justify-center mb-4">
                  <Eye className="size-6 text-primary" />
                </div>
                <CardTitle>Microsoft Quality Rendering</CardTitle>
                <CardDescription>
                  Pixel-perfect PowerPoint rendering using Microsoft's own APIs.
                  Animations, transitions, and complex layouts just work.
                </CardDescription>
              </CardHeader>
            </Card>

            {/* Feature 2 */}
            <Card className="border-border/50 hover:border-primary/50 transition-colors">
              <CardHeader>
                <div className="size-12 rounded-lg bg-primary/10 flex items-center justify-center mb-4">
                  <Shield className="size-6 text-primary" />
                </div>
                <CardTitle>Enterprise OneDrive Support</CardTitle>
                <CardDescription>
                  Direct integration with OneDrive for Business. Access control managed at the organization level,
                  not per user.
                </CardDescription>
              </CardHeader>
            </Card>

            {/* Feature 3 */}
            <Card className="border-border/50 hover:border-primary/50 transition-colors">
              <CardHeader>
                <div className="size-12 rounded-lg bg-primary/10 flex items-center justify-center mb-4">
                  <Lock className="size-6 text-primary" />
                </div>
                <CardTitle>No End-User Auth</CardTitle>
                <CardDescription>
                  Share presentation links without forcing recipients to authenticate.
                  Perfect for client-facing deliverables and public sharing.
                </CardDescription>
              </CardHeader>
            </Card>
          </div>
        </div>
      </section>

      {/* Preview Section */}
      <section id="preview" className="py-20 sm:py-32">
        <div className="container mx-auto px-4 sm:px-6 lg:px-8">
          <div className="mx-auto max-w-2xl text-center mb-16">
            <h2 className="text-3xl sm:text-4xl font-bold mb-4">
              Clean, Professional Interface
            </h2>
            <p className="text-lg text-muted-foreground">
              A distraction-free viewer focused on what matters: your content.
            </p>
          </div>

          {/* Mock Viewer Preview */}
          <div className="max-w-5xl mx-auto">
            <Card className="overflow-hidden border-border/50">
              <CardContent className="p-0">
                {/* Mock Toolbar */}
                <div className="bg-card border-b border-border/50 px-4 py-3 flex items-center justify-between">
                  <div className="flex items-center gap-2 text-sm text-muted-foreground">
                    <FileText className="size-4" />
                    <span className="font-medium text-foreground">Q4 Results Presentation.pptx</span>
                  </div>
                  <div className="flex items-center gap-2">
                    <div className="text-xs text-muted-foreground">Slide 1 of 24</div>
                    <Separator orientation="vertical" className="h-4" />
                    <div className="flex items-center gap-1">
                      <Button variant="ghost" size="icon-sm">
                        <span className="sr-only">Previous slide</span>
                        <ArrowRight className="size-3 rotate-180" />
                      </Button>
                      <Button variant="ghost" size="icon-sm">
                        <span className="sr-only">Next slide</span>
                        <ArrowRight className="size-3" />
                      </Button>
                    </div>
                  </div>
                </div>

                {/* Mock Slide Area */}
                <div className="aspect-video bg-muted/50 flex items-center justify-center relative">
                  <div className="absolute inset-0 flex items-center justify-center">
                    <div className="max-w-md text-center space-y-4 p-8">
                      <div className="size-16 mx-auto rounded-full bg-primary/10 flex items-center justify-center mb-6">
                        <FileText className="size-8 text-primary" />
                      </div>
                      <h3 className="text-2xl font-bold">Slide Content</h3>
                      <p className="text-muted-foreground">
                        High-fidelity rendering of PowerPoint slides with full support for formatting,
                        images, and layouts.
                      </p>
                    </div>
                  </div>
                </div>
              </CardContent>
            </Card>
          </div>
        </div>
      </section>

      {/* CTA Section */}
      <section id="demo" className="py-20 sm:py-32 bg-muted/30">
        <div className="container mx-auto px-4 sm:px-6 lg:px-8">
          <div className="mx-auto max-w-3xl">
            <Card className="border-primary/20 bg-gradient-to-br from-card to-primary/5">
              <CardContent className="text-center p-12">
                <h2 className="text-3xl sm:text-4xl font-bold mb-4">
                  Ready to simplify presentation sharing?
                </h2>
                <p className="text-lg text-muted-foreground mb-8 max-w-xl mx-auto">
                  Get started with SlideView and eliminate authentication friction for your organization.
                </p>
                <div className="flex flex-col sm:flex-row items-center justify-center gap-4">
                  <Button size="lg" asChild>
                    <a href="https://looptech.ai/contact">Request Demo</a>
                  </Button>
                  <Button size="lg" variant="outline" asChild>
                    <a href="https://looptech.ai/docs">Documentation</a>
                  </Button>
                </div>
              </CardContent>
            </Card>
          </div>
        </div>
      </section>

      {/* Footer */}
      <footer className="border-t border-border/40 py-12">
        <div className="container mx-auto px-4 sm:px-6 lg:px-8">
          <div className="flex flex-col md:flex-row items-center justify-between gap-4">
            <div className="flex items-center gap-2">
              <div className="size-6 rounded bg-gradient-to-br from-primary to-cyan-400" />
              <span className="text-sm text-muted-foreground">
                Built by{" "}
                <a
                  href="https://looptech.ai"
                  className="font-medium text-foreground hover:text-primary transition-colors"
                >
                  looptech.ai
                </a>
              </span>
            </div>

            <nav className="flex items-center gap-6 text-sm text-muted-foreground">
              <a href="https://looptech.ai/privacy" className="hover:text-foreground transition-colors">
                Privacy
              </a>
              <a href="https://looptech.ai/terms" className="hover:text-foreground transition-colors">
                Terms
              </a>
              <a href="https://looptech.ai/contact" className="hover:text-foreground transition-colors">
                Contact
              </a>
            </nav>

            <div className="text-xs text-muted-foreground">
              © 2026 looptech.ai. All rights reserved.
            </div>
          </div>
        </div>
      </footer>
    </div>
  );
}
