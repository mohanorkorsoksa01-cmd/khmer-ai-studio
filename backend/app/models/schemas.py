"""Pydantic Schemas for Khmer AI Suite v4.0 ULTIMATE — Unlimited Pages, Animations & 3-Pass Translation."""

from __future__ import annotations

from typing import Any, Literal, Optional
from pydantic import BaseModel, Field


class AIProviderConfig(BaseModel):
    """Per-request AI provider config. Defaults to `free_auto` (Zero-Key Free Forever!)."""
    provider: Literal["free_auto", "pollinations", "gemini", "groq", "openrouter", "openai", "ollama", "smart_local"] = "free_auto"
    api_key: Optional[str] = None
    model: Optional[str] = None
    base_url: Optional[str] = None


class WorkflowStep(BaseModel):
    step_number: int = 1
    title: str
    description: str = ""
    icon_hint: str = ""


class FlowchartNode(BaseModel):
    id: str
    label: str
    node_type: Literal["start", "process", "decision", "end"] = "process"
    next_ids: list[str] = Field(default_factory=list)
    edge_labels: list[str] = Field(default_factory=list)


class ComparisonColumn(BaseModel):
    title: str
    points: list[str] = Field(default_factory=list)
    badge: str = ""


class ChartData(BaseModel):
    chart_type: Literal["bar", "column", "line", "pie"] = "column"
    title: str = ""
    categories: list[str] = Field(default_factory=list)
    series_name: str = "ទិន្នន័យ"
    values: list[float] = Field(default_factory=list)


class TableData(BaseModel):
    headers: list[str] = Field(default_factory=list)
    rows: list[list[str]] = Field(default_factory=list)


class SlideSpec(BaseModel):
    slide_number: int
    layout_type: Literal[
        "cover",
        "agenda",
        "section_header",
        "key_points",
        "layered_cards",
        "kpi_cards",
        "roadmap",
        "two_column",
        "workflow",
        "flowchart",
        "cycle",
        "hierarchy",
        "timeline",
        "comparison",
        "pyramid",
        "matrix_2x2",
        "chevron_process",
        "funnel",
        "table",
        "chart",
        "visual_explain",
        "quiz_activity",
        "summary",
    ] = "key_points"
    title: str
    subtitle: str = ""
    bullets: list[str] = Field(default_factory=list)
    workflow_steps: list[WorkflowStep] = Field(default_factory=list)
    flowchart_nodes: list[FlowchartNode] = Field(default_factory=list)
    comparison_columns: list[ComparisonColumn] = Field(default_factory=list)
    table: Optional[TableData] = None
    chart: Optional[ChartData] = None
    image_query: str = ""
    image_caption: str = ""
    teacher_note: str = ""
    callout_text: str = ""
    stats: list[dict[str, str]] = Field(default_factory=list)


class PresentationBlueprint(BaseModel):
    presentation_title: str
    subtitle: str = ""
    mode: Literal["auto", "teaching", "presentation"] = "teaching"
    audience: str = ""
    theme_id: str = "angkor_royal"
    domain: str = "general"
    slides: list[SlideSpec] = Field(default_factory=list)


class SlideGenerationRequest(BaseModel):
    topic: str = ""
    source_text: str = ""
    mode: Literal["auto", "teaching", "presentation"] = "auto"
    # 0 = Auto (automatically adapts slide count to full document length without limit!)
    slide_count: int = Field(default=0, ge=0)
    theme_id: str = "angkor_royal"
    custom_template_id: Optional[str] = None
    audience: str = ""
    domain: str = "auto"
    animation_style: Literal["auto", "modern_smooth", "executive_crisp", "dynamic_story", "teaching_step", "none"] = "auto"
    include_animations: bool = True
    include_mascot: bool = True
    include_animated_visuals: bool = True
    include_khmer_motifs: bool = True
    include_diagrams: bool = True
    include_images: bool = True
    include_speaker_notes: bool = True
    ai_config: AIProviderConfig = Field(default_factory=AIProviderConfig)


class ConversionReport(BaseModel):
    job_id: str
    filename: str
    download_url: str
    preview_slides: list[dict[str, Any]] = Field(default_factory=list)
    pages_processed: int = 0
    ocr_pages_count: int = 0
    tables_preserved: int = 0
    images_preserved: int = 0
    khmer_quality_score: float = 1.0
    warnings: list[str] = Field(default_factory=list)
    summary_km: str = ""
