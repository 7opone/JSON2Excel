# JSON2Excel Strict Aligned Extractor 🚀

A robust extraction tool purpose-built for **complex, non-standard, and deeply nested** JSON/JSONL data.

In daily data processing and automation tasks, flattening hierarchical data (JSON/YAML) into structured Excel spreadsheets is a common requirement. However, when dealing with non-uniform structures or missing fields, traditional JSONPath extraction tools often suffer from **"data shifting"** or **"misalignment"**.

This project completely eliminates cross-array data misalignment through an original **Path Index-based absolute coordinate algorithm**, ensuring that extracted table columns are perfectly and strictly aligned.

## ✨ Core Features

- **🛡️ Strict Anti-Misalignment**: Even if adjacent data objects have 50 fields and 2 fields respectively, missing fields are strictly left blank. Subsequent data is never allowed to shift forward and occupy the wrong cells.
- **🧠 Adaptive Armor Reading Engine**: Whether your file is standard JSON, a core array buried deep within a dictionary, or a JSONL file with hundreds of thousands of lines and broken formatting, the engine automatically probes, falls back, and stream-loads data. Say goodbye to `JSONDecodeError` and Memory Overflows (OOM).
- **🎯 Smart Syntax Patching**: Supports standard JSONPath (e.g., `$.data.items[*].name`) while gracefully accommodating casual shorthand paths (e.g., `id`, `.info.desc`). The tool automatically corrects and normalizes the syntax.
- **📦 Zero-Config Dependencies**: Features a built-in dependency detector. If modules like `jsonpath-ng`, `openpyxl`, or `tqdm` are missing, it silently auto-installs them before running. Out-of-the-box ready.

## ❓ Why do you need it? (The Pain Point)

Assume you have the following JSON data with non-uniform fields:

JSON

```
{
  "apps": [
    {"name": "App_A"}, 
    {"name": "App_B", "description": "This is a description"}
  ]
}
```

If you try to extract `name` and `description`, **ordinary extraction tools/scripts** match these fields independently, resulting in this erroneous and shifted table:

| **❌ Ordinary Tool Output** | **$.apps[\*].name** | **$.apps[\*].description**                                   |
| -------------------------- | ------------------- | ------------------------------------------------------------ |
| Row 1                      | App_A               | This is a description **(Severe misalignment, occupying App_A's slot)** |
| Row 2                      | App_B               | *(Empty)*                                                    |

**This tool (Strict Aligned Extractor)** uses absolute coordinates to accurately restore the true data structure:

| **✅ This Tool Output** | **$.apps[\*].name** | **$.apps[\*].description**               |
| ---------------------- | ------------------- | ---------------------------------------- |
| Row 1                  | App_A               | *(Strictly left blank as a placeholder)* |
| Row 2                  | Row_B               | This is a description                    |

## 🚀 Quick Start

### Prerequisites

- Python 3.x

### Basic Usage

Run the script directly from your terminal, specifying the input file, the fields you want to extract, and the output path:

Bash

```
python run.py --json <input_file_path> --fields "<field1>,<field2>,..." --output <output_file_path>
```

### Arguments

| **Argument** | **Required** | **Description**                                              | **Example**                                         |
| ------------ | ------------ | ------------------------------------------------------------ | --------------------------------------------------- |
| `--json`     | ✅            | Path to the input JSON or JSONL file.                        | `--json data.json`                                  |
| `--fields`   | ✅            | The field paths to extract, separated by commas. Supports JSONPath syntax. | `--fields "$.id, openapi_app[*].name, description"` |
| `--output`   | ❌            | Path to save the output Excel spreadsheet. Defaults to `result.xlsx`. | `--output report.xlsx`                              |

### Running Example

Extracting multi-level nested API response data, grabbing the App ID, Name, and potentially missing Description:

Bash

```
python run.py \
  --json response_data.json \
  --fields "$.data.id, $.data.openapi_app[*].name, $.data.openapi_app[*].description" \
  --output target_apps.xlsx
```

During execution, the terminal will display a detailed probing process and a real-time progress bar:

Plaintext

```
📂 [Probing Phase] Analyzing file structure and loading data...
✅ Successfully loaded in [Standard JSON] format!
💡 Detected dictionary as root node, automatically extracting internal core array [data]
📝 Initializing Excel writing engine...
🚀 Starting absolute alignment based on true JSON node indices...
Extraction Alignment Progress: 100%|████████████████| 4500/4500 [00:03<00:00, 1205.14it/s]

✅ Extraction and alignment fully completed!
📊 Extraction Summary: Strictly aligned and wrote 8214 rows of data to the spreadsheet.
💾 Result saved to: /path/to/target_apps.xlsx
```

## 🛠️ Technical Details

- **JSONPath Engine**: Powered by `jsonpath-ng.ext`, supporting highly complex conditional filtering and slice syntax.
- **Coordinate Algorithm**: Parses absolute JSON paths (Full Path), extracting all pure numeric array levels as the data's "Absolute ID Card" to eradicate cross-array concatenation from the root.
- **Auto-Backtracking Mechanism**: If a top-level constant is extracted (e.g., a single outer field like `$.status`), it automatically broadcasts and populates down to all inner array rows perfectly.

## 📄 License

This project is licensed under the MIT License - feel free to use, modify, and distribute.