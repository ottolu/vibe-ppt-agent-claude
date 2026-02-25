"""Data tools: read CSV/Excel and batch generate presentations."""

from __future__ import annotations

from pathlib import Path

from ppt_agent.tools.base import Tool, ToolResult


class ReadDataTool(Tool):
    name = "read_data"
    description = "Read a CSV or Excel file and return its contents as a formatted table. Useful for understanding data before creating charts or data-driven slides."
    input_schema = {
        "type": "object",
        "properties": {
            "path": {
                "type": "string",
                "description": "Path to CSV or Excel (.xlsx) file",
            },
            "sheet": {
                "type": "string",
                "description": "Sheet name for Excel files (optional, defaults to first sheet)",
            },
            "max_rows": {
                "type": "integer",
                "description": "Maximum rows to return (default 50)",
            },
        },
        "required": ["path"],
    }

    async def execute(self, input_data, session) -> ToolResult:
        path = Path(input_data["path"])
        if not path.exists():
            return ToolResult.error(f"File not found: {path}")

        max_rows = input_data.get("max_rows", 50)
        suffix = path.suffix.lower()

        try:
            if suffix == ".csv":
                return self._read_csv(path, max_rows)
            elif suffix in (".xlsx", ".xls"):
                return self._read_excel(path, input_data.get("sheet"), max_rows)
            else:
                return ToolResult.error(f"Unsupported file type: {suffix}. Use .csv or .xlsx")
        except Exception as e:
            return ToolResult.error(f"Failed to read {path.name}: {e}")

    def _read_csv(self, path: Path, max_rows: int) -> ToolResult:
        import csv

        with open(path, newline="", encoding="utf-8-sig") as f:
            reader = csv.reader(f)
            rows = []
            for i, row in enumerate(reader):
                if i > max_rows:
                    break
                rows.append(row)

        if not rows:
            return ToolResult.error("CSV file is empty")

        headers = rows[0]
        data_rows = rows[1:]
        total_in_file = len(data_rows)

        return self._format_table(path.name, headers, data_rows, total_in_file, max_rows)

    def _read_excel(self, path: Path, sheet: str | None, max_rows: int) -> ToolResult:
        try:
            import openpyxl
        except ImportError:
            # Fallback: try csv-style reading
            return ToolResult.error(
                "openpyxl not installed. Install it with: pip install openpyxl\n"
                "Or convert your Excel file to CSV first."
            )

        wb = openpyxl.load_workbook(str(path), read_only=True, data_only=True)
        sheet_names = wb.sheetnames

        if sheet:
            if sheet not in sheet_names:
                wb.close()
                return ToolResult.error(f"Sheet '{sheet}' not found. Available: {sheet_names}")
            ws = wb[sheet]
        else:
            ws = wb.active

        rows = []
        for i, row in enumerate(ws.iter_rows(values_only=True)):
            if i > max_rows:
                break
            rows.append([str(cell) if cell is not None else "" for cell in row])

        wb.close()

        if not rows:
            return ToolResult.error("Sheet is empty")

        headers = rows[0]
        data_rows = rows[1:]

        lines = [f"File: {path.name}"]
        if len(sheet_names) > 1:
            lines.append(f"Sheets: {sheet_names}")
            lines.append(f"Active sheet: {ws.title}")

        result = self._format_table(path.name, headers, data_rows, len(data_rows), max_rows)
        if len(sheet_names) > 1:
            result.content = f"Sheets: {sheet_names}\nActive: {ws.title}\n\n" + result.content
        return result

    def _format_table(self, filename, headers, data_rows, total, max_rows) -> ToolResult:
        lines = [f"## {filename} ({total} rows, {len(headers)} columns)", ""]

        # Column info
        lines.append("Columns: " + " | ".join(headers))
        lines.append("")

        # Data preview
        lines.append("| " + " | ".join(headers) + " |")
        lines.append("| " + " | ".join(["---"] * len(headers)) + " |")
        for row in data_rows[:max_rows]:
            padded = row + [""] * (len(headers) - len(row))
            lines.append("| " + " | ".join(padded[:len(headers)]) + " |")

        if total > max_rows:
            lines.append(f"\n... and {total - max_rows} more rows")

        # Summary stats for numeric columns
        lines.append("\n### Column Summary:")
        for col_idx, header in enumerate(headers):
            values = []
            for row in data_rows:
                if col_idx < len(row):
                    try:
                        values.append(float(row[col_idx].replace(",", "")))
                    except (ValueError, AttributeError):
                        pass
            if values:
                lines.append(
                    f"  {header}: min={min(values):.2f}, max={max(values):.2f}, "
                    f"avg={sum(values)/len(values):.2f}, count={len(values)}"
                )

        content = "\n".join(lines)
        return ToolResult.ok(content, summary=f"Read {filename}: {total} rows × {len(headers)} cols")


class BatchGenerateInfo(Tool):
    name = "batch_generate_info"
    description = "Explain how to use batch generation. Batch mode reads a CSV/Excel where each row becomes a personalized PPT. Use read_data first to inspect the data, then create a template PPT, then use batch_generate to produce one PPT per row."
    input_schema = {
        "type": "object",
        "properties": {},
        "required": [],
    }

    async def execute(self, input_data, session) -> ToolResult:
        info = """## Batch Generation Workflow

1. **Prepare data**: Have a CSV/Excel file where each row = one PPT
   Example: sales_data.csv with columns [Name, Region, Revenue, Target]

2. **Read data**: Use `read_data` to inspect the file
   → Understand columns and data types

3. **Create template**: Build one PPT with placeholder text like {Name}, {Revenue}
   → Use the normal tools to design a great-looking template

4. **Generate batch**: Use `batch_generate` with the data file and template
   → One PPT per row, placeholders replaced with actual values

### Placeholder Syntax
Use {column_name} in any text content. Case-sensitive, must match CSV headers exactly.

### Example
Template text: "Q4 Report for {Region}"
CSV row: Region=APAC
Output: "Q4 Report for APAC"
"""
        return ToolResult.ok(info, summary="Batch generation instructions")


class BatchGenerateTool(Tool):
    name = "batch_generate"
    description = "Generate multiple PPTs from a template and data file. Each row in the data file produces one PPT with placeholders replaced by row values. Use {column_name} as placeholders in the template."
    input_schema = {
        "type": "object",
        "properties": {
            "template_path": {
                "type": "string",
                "description": "Path to the template .pptx file with {placeholder} text",
            },
            "data_path": {
                "type": "string",
                "description": "Path to CSV or Excel file",
            },
            "output_dir": {
                "type": "string",
                "description": "Output directory for generated PPTs",
            },
            "filename_column": {
                "type": "string",
                "description": "Column name to use for output filenames (optional, defaults to row number)",
            },
            "sheet": {
                "type": "string",
                "description": "Sheet name for Excel files (optional)",
            },
        },
        "required": ["template_path", "data_path", "output_dir"],
    }

    async def execute(self, input_data, session) -> ToolResult:
        import csv
        import re
        import io
        from pptx import Presentation

        template_path = Path(input_data["template_path"])
        data_path = Path(input_data["data_path"])
        output_dir = Path(input_data["output_dir"])

        if not template_path.exists():
            return ToolResult.error(f"Template not found: {template_path}")
        if not data_path.exists():
            return ToolResult.error(f"Data file not found: {data_path}")

        output_dir.mkdir(parents=True, exist_ok=True)

        # Read data
        suffix = data_path.suffix.lower()
        try:
            if suffix == ".csv":
                with open(data_path, newline="", encoding="utf-8-sig") as f:
                    reader = csv.DictReader(f)
                    rows = list(reader)
                    headers = reader.fieldnames or []
            elif suffix in (".xlsx", ".xls"):
                try:
                    import openpyxl
                    wb = openpyxl.load_workbook(str(data_path), read_only=True, data_only=True)
                    ws = wb[input_data["sheet"]] if input_data.get("sheet") else wb.active
                    all_rows = list(ws.iter_rows(values_only=True))
                    wb.close()
                    if not all_rows:
                        return ToolResult.error("Data file is empty")
                    headers = [str(h) if h else f"col_{i}" for i, h in enumerate(all_rows[0])]
                    rows = [dict(zip(headers, [str(c) if c else "" for c in row])) for row in all_rows[1:]]
                except ImportError:
                    return ToolResult.error("openpyxl not installed for Excel support")
            else:
                return ToolResult.error(f"Unsupported data format: {suffix}")
        except Exception as e:
            return ToolResult.error(f"Failed to read data: {e}")

        if not rows:
            return ToolResult.error("Data file has no data rows")

        # Read template bytes once
        template_bytes = template_path.read_bytes()
        filename_col = input_data.get("filename_column")
        generated = []
        errors = []

        for idx, row in enumerate(rows):
            try:
                prs = Presentation(io.BytesIO(template_bytes))

                # Replace placeholders in all text
                for slide in prs.slides:
                    for shape in slide.shapes:
                        if shape.has_text_frame:
                            for paragraph in shape.text_frame.paragraphs:
                                for run in paragraph.runs:
                                    for key, value in row.items():
                                        placeholder = "{" + key + "}"
                                        if placeholder in run.text:
                                            run.text = run.text.replace(placeholder, str(value))
                        if shape.has_table:
                            for r in range(len(shape.table.rows)):
                                for c in range(len(shape.table.columns)):
                                    cell = shape.table.cell(r, c)
                                    for key, value in row.items():
                                        placeholder = "{" + key + "}"
                                        if placeholder in cell.text:
                                            cell.text = cell.text.replace(placeholder, str(value))

                # Determine filename
                if filename_col and filename_col in row:
                    safe_name = re.sub(r'[^\w\-.]', '_', str(row[filename_col]))
                    fname = f"{safe_name}.pptx"
                else:
                    fname = f"output_{idx + 1:03d}.pptx"

                out_path = output_dir / fname
                prs.save(str(out_path))
                generated.append(fname)

            except Exception as e:
                errors.append(f"Row {idx + 1}: {e}")

        lines = [f"Batch generation complete: {len(generated)}/{len(rows)} files"]
        lines.append(f"Output directory: {output_dir}")
        if errors:
            lines.append(f"\nErrors ({len(errors)}):")
            for err in errors[:5]:
                lines.append(f"  - {err}")

        return ToolResult.ok(
            "\n".join(lines),
            summary=f"Generated {len(generated)}/{len(rows)} PPTs",
        )
