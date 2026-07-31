import os
from docx import Document
from docx.shared import Inches


def generate_run_results_report(
    results_dir: str,
    output_path: str,
    report_title: str | None = None,
    image_captions: list[tuple[str, str]] | None = None,
) -> str:
    """Generate a Word report from a run results folder and saved plots."""
    report_title = report_title or f"{os.path.basename(results_dir).replace('_', ' ').title()} Run Results Report"
    image_captions = image_captions or [
        ("sse_plot.png", "SSE Convergence Plot"),
        ("pca_clusters.png", "Clusters PCA Plot"),
    ]

    document = Document()
    document.add_heading(report_title, level=1)

    all_summary_path = os.path.join(results_dir, "all_runs_summary.txt")
    if os.path.exists(all_summary_path):
        document.add_heading("Overall Summary", level=2)
        with open(all_summary_path, "r", encoding="utf-8") as f:
            lines = [line.strip() for line in f if line.strip()]
        for line in lines:
            document.add_paragraph(line, style="List Number")
    else:
        document.add_paragraph(
            f"No overall summary found at: {all_summary_path}"
        )

    run_dirs = sorted(
        d
        for d in os.listdir(results_dir)
        if os.path.isdir(os.path.join(results_dir, d))
    )

    for index, run_dir in enumerate(run_dirs):
        if index > 0:
            document.add_page_break()

        run_path = os.path.join(results_dir, run_dir)
        document.add_heading(run_dir, level=2)

        summary_path = os.path.join(run_path, "summary.txt")
        if os.path.exists(summary_path):
            with open(summary_path, "r", encoding="utf-8") as f:
                for line in f:
                    line = line.strip()
                    if line:
                        document.add_paragraph(line)
        else:
            document.add_paragraph("No summary.txt found for this run.")

        for image_name, caption in image_captions:
            image_path = os.path.join(run_path, image_name)
            if os.path.exists(image_path):
                document.add_paragraph(caption)
                document.add_picture(image_path, width=Inches(6))
            else:
                document.add_paragraph(f"Missing image: {image_name}")

    document.save(output_path)
    return os.path.abspath(output_path)


if __name__ == "__main__":
    base_dir = os.path.dirname(os.path.abspath(__file__))
    reports = [
        ("pso_run_results", "pso_run_results_report.docx", "PSO Run Results Report"),
        (
            "firefly_run_results",
            "firefly_run_results_report.docx",
            "Firefly Run Results Report",
        ),
        (
            "hybrid_pso_ga_run_results",
            "hybrid_pso_ga_run_results_report.docx",
            "Hybrid PSO-GA Run Results Report",
        ),
    ]

    for results_dir, output_name, title in reports:
        results_path = os.path.join(base_dir, results_dir)
        output_path = os.path.join(base_dir, output_name)
        if not os.path.exists(results_path):
            print(f"Skipping missing folder: {results_path}")
            continue
        report_path = generate_run_results_report(
            results_path,
            output_path,
            report_title=title,
        )
        print(f"Generated report: {report_path}")
