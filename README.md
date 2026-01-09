# PowerPoint Automated Analysis Refiner

An automated tool that uses LLM (Large Language Model) to generate and inject strategic analysis text into PowerPoint presentations. The tool extracts data from slides (tables, charts, structured text), generates contextual analysis using OpenAI's API, and automatically updates presentation slides with formatted analysis text.

## Features

- **Automatic Data Extraction**: Extracts data from tables, charts, and structured text boxes on slides
- **LLM-Powered Analysis**: Generates strategic insights and analysis using OpenAI's GPT models
- **Smart Text Box Detection**: Automatically locates analysis text boxes using configurable strategies
- **Formatting Preservation**: Maintains consistent formatting across slides while preserving original layout
- **Data Box Protection**: Prevents overflow and formatting issues in data/label text boxes
- **Post-Processing**: Applies consistent formatting, line breaks, and number rounding

## Project Structure

```
.
├── main.py                      # Main entry point and orchestration
├── llm_client.py               # OpenAI API client and prompt management
├── slide_context_extractor.py  # Extracts data from slides (tables, charts, text)
├── ppt_updater.py              # Updates PowerPoint slides with generated text
├── post_processor.py            # Applies consistent formatting to slides
├── statistical_analyzer.py      # Statistical analysis utilities
├── config.json                  # Configuration file (create from config.example.json)
├── config.example.json          # Example configuration template
├── requirements.txt             # Python dependencies
└── README.md                    # This file
```


## Quick Start

Follow these steps to get the pipeline running on a new machine:

### Prerequisites Checklist

Before starting, ensure you have:
- [ ] Python 3.8 or higher installed (`python --version`)
- [ ] An OpenAI API key (get one from https://platform.openai.com/)
- [ ] A PowerPoint file (`.pptx`) ready to process
- [ ] Internet connection (required for API calls)

1. **Install Python 3.8 or higher** (check with `python --version`)

2. **Install dependencies**:
   ```bash
   pip install -r requirements.txt
   ```
   This installs:
   - `python-pptx` (PowerPoint file manipulation)
   - `openai` (OpenAI API client)

3. **Set up OpenAI API key**:
   
   **On Linux/Mac:**
   ```bash
   export OPENAI_API_KEY="your-api-key-here"
   ```
   
   **On Windows (PowerShell):**
   ```powershell
   $env:OPENAI_API_KEY="your-api-key-here"
   ```
   
   **On Windows (Command Prompt):**
   ```cmd
   set OPENAI_API_KEY=your-api-key-here
   ```
   
   **Verify the API key is set**:
   ```bash
   # Linux/Mac:
   echo $OPENAI_API_KEY
   
   # Windows PowerShell:
   echo $env:OPENAI_API_KEY
   
   # Windows Command Prompt:
   echo %OPENAI_API_KEY%
   ```

4. **Create your configuration file**:
   ```bash
   # On Linux/Mac:
   cp config.example.json config.json
   
   # On Windows:
   copy config.example.json config.json
   ```

5. **Edit `config.json`**:
   - Set `unfinished_pptx` to your PowerPoint file name (e.g., `"my_presentation.pptx"`)
   - Set `client` to your client name (e.g., `"Jyske Bank"`)
   - **Note**: The example config includes all slide-specific settings. You typically only need to change these two fields.

6. **Place your PowerPoint file** in the same directory as `main.py`

7. **Verify setup** (optional but recommended):
   ```bash
   # Test that all imports work
   python -c "import pptx; import openai; print('✓ All dependencies installed')"
   
   # Test that config file is readable
   python -c "import json; json.load(open('config.json')); print('✓ Config file is valid')"
   ```

8. **Run the pipeline**:
   ```bash
   python main.py
   ```

9. **Output**: The refined presentation will be saved as `{input_filename}_refined.pptx` in the same directory

## Installation

See **Quick Start** section above for step-by-step setup instructions.

## Configuration

The `config.json` file controls all aspects of the automation:

### Basic Settings

```json
{
  "unfinished_pptx": "pp_test.pptx",        # Input PowerPoint file
  "client": "Jyske Bank",                    # Client name for context
  "slides_to_process": [10, 11, 12],         # List of slide numbers (1-indexed)
  "llm_model": "gpt-4o",                     # OpenAI model to use
  "brevity_slides": [16, 21, 22]             # Slides that need shorter analysis
}
```

### Analysis Text Box Strategy

The tool needs to locate the analysis text box on each slide. You can configure this per slide:

```json
{
  "analysis_textbox_strategy": {
    "default": {
      "placeholder_marker": "[ANALYSIS]"     # Default: find text box with this marker
    },
    "overrides": {
      "10": {
        "shape_index": 7,                     # Use specific shape index (0-based)
        "title_shape_index": 8                # Index for analysis title text box
      },
      "11": {
        "placeholder_marker": "Custom text"  # Find text box containing this text
      }
    }
  }
}
```

**Strategy Priority**:
1. `shape_index` (if specified) - Uses exact shape index
2. `placeholder_marker` - Finds text box containing this marker
3. Fallback - Uses largest non-title text box

### Formatting Settings

```json
{
  "formatting": {
    "paragraph_spacing_before": 6,           # Points before paragraph
    "paragraph_spacing_after": 6,             # Points after paragraph
    "line_spacing": 1.15,                     # Line spacing multiplier
    "text_alignment": "left"                  # "left", "right", "center", "justify"
  }
}
```

## Usage

### Basic Usage

1. **Prepare your PowerPoint file**:
   - Ensure your PowerPoint file (`.pptx`) is in the project directory
   - The file should contain slides with data (tables, charts, structured text)
   - For best results, add a placeholder marker like `[ANALYSIS]` to the text box where you want analysis inserted

2. **Configure `config.json`**:
   - Set `unfinished_pptx` to your PowerPoint file name (e.g., `"my_presentation.pptx"`)
   - Set `slides_to_process` to a list of slide numbers you want to process (e.g., `[1, 2, 3]`)
   - Set `client` to your client name (optional, but helps focus the analysis)
   - Set `llm_model` to the OpenAI model you want to use (`"gpt-4o"` or `"gpt-4o-mini"`)
   - Configure `analysis_textbox_strategy` if your slides don't have `[ANALYSIS]` markers (see Configuration section)

3. **Run the tool**:
   ```bash
   python main.py
   ```

4. **Monitor progress**: The tool will:
   - Process each slide sequentially
   - Print debug information for each slide
   - Save progress after each slide (so you can stop and resume)
   - Apply post-processing formatting at the end

5. **Output**: A new file `{input_filename}_refined.pptx` will be created with generated analysis.

### Example Workflow

```bash
# 1. Set up environment
export OPENAI_API_KEY="sk-..."

# 2. Install dependencies (one-time setup)
pip install -r requirements.txt

# 3. Create config from example
cp config.example.json config.json

# 4. Edit config.json with your settings
# (Use any text editor)

# 5. Run the pipeline
python main.py

# 6. Check output
# Output file: your_presentation_refined.pptx
```

### Advanced Usage

#### Custom Configuration Path

```bash
export PPT_REFINER_CONFIG="custom_config.json"
python main.py
```

#### Append Mode

For slides 12, 13, 23, and 27, the tool uses "append mode" which adds short supplementary analysis to existing content instead of replacing it.

## How It Works

### 1. Context Extraction (`slide_context_extractor.py`)

For each slide, the tool extracts:
- **Slide title**
- **Tables** (converted to markdown format)
- **Charts** (series, categories, values)
- **Structured text data** (rankings, lists with percentages)
- **Descriptive text** (contextual information)
- **Key insights** (calculated from data: trends, comparisons, statistics)

### 2. LLM Analysis Generation (`llm_client.py`)

The extracted context is sent to OpenAI's API with:
- Raw data context from the slide
- Client-specific context
- Instructions for generating strategic analysis

The LLM generates:
- **Slide title** (main slide title)
- **Analysis title** (header above analysis text box)
- **Analysis text** (bullet-pointed strategic insights)

### 3. Slide Update (`ppt_updater.py`)

The generated text is injected into slides:
- **Main slide title**: Updated with generated title
- **Analysis title**: Placed in configured title text box
- **Analysis text**: Formatted and placed in analysis text box

### 4. Post-Processing (`post_processor.py`)

After all slides are processed:
- **Consistent formatting**: Applies paragraph spacing, alignment, line spacing
- **Data box protection**: Skips data text boxes to prevent overflow
- **Line break cleanup**: Ensures proper spacing between bullet points
- **Number rounding**: Rounds percentages to 1 decimal place

## Data Text Box Protection

The tool automatically identifies and protects data text boxes (containing structured data, percentages, labels) from formatting changes. This prevents:
- Text overflow in data boxes
- Unwanted formatting changes
- Layout issues

Data boxes are identified by patterns like:
- Percentages with structured format
- Labels with colons (e.g., "6 måneder:", "Bedste udvikling:")
- Short structured text
- Data summary patterns

## Troubleshooting

### Import Errors

If you get `ModuleNotFoundError`:
```bash
# Make sure all dependencies are installed
pip install -r requirements.txt

# Verify installation
python -c "import pptx; import openai; print('All imports successful')"
```

### Configuration File Not Found

If you get `FileNotFoundError: config.json`:
- Make sure `config.json` exists in the same directory as `main.py`
- Copy from example: `cp config.example.json config.json` (Linux/Mac) or `copy config.example.json config.json` (Windows)

### OpenAI API Key Not Set

If you get authentication errors:
- Verify the API key is set: `echo $OPENAI_API_KEY` (Linux/Mac) or `echo %OPENAI_API_KEY%` (Windows)
- Make sure there are no extra spaces or quotes in the API key
- The API key should start with `sk-`

### Text Box Not Found

If the tool can't find the analysis text box:
1. **Add a placeholder marker**: Add `[ANALYSIS]` to the text box where you want analysis
2. **Use shape_index**: If you know the exact shape index, add it to config:
   ```json
   "overrides": {
     "1": {
       "shape_index": 7,
       "title_shape_index": 8
     }
   }
   ```
3. **Check slide structure**: Open the PowerPoint file and verify the text box exists and has editable text

### PowerPoint File Not Found

If you get `FileNotFoundError` for the PowerPoint file:
- Make sure the file is in the same directory as `main.py`
- Check that the filename in `config.json` matches exactly (case-sensitive on Linux/Mac)
- Use relative paths (e.g., `"my_file.pptx"`) not absolute paths

### Text Overflow

If text overflows in data boxes:
- The tool should automatically skip these boxes (you'll see "skipped X data text box(es)" in output)
- This is expected behavior - data boxes are protected from formatting changes
- If analysis text boxes overflow, check the `formatting` settings in config

### Formatting Issues

If formatting is inconsistent:
- Check `formatting` settings in config
- Verify post-processing is running (check console output for "Post-processing complete")
- Ensure the PowerPoint file isn't corrupted or password-protected

### API Errors

If OpenAI API calls fail:
- **Rate limits**: The tool includes automatic retry logic with exponential backoff
- **Quota exceeded**: Check your OpenAI account usage at https://platform.openai.com/usage
- **Invalid model**: Verify model name is correct (`"gpt-4o"` or `"gpt-4o-mini"`)
- **Network issues**: Check your internet connection

### Python Version Issues

If you get syntax errors or compatibility issues:
- Verify Python version: `python --version` (should be 3.8+)
- On some systems, use `python3` instead of `python`

## Development

### Key Modules

- **`main.py`**: Orchestrates the entire pipeline
- **`llm_client.py`**: Handles OpenAI API communication and prompt engineering
- **`slide_context_extractor.py`**: Extracts and structures slide data
- **`ppt_updater.py`**: Updates PowerPoint slides with generated content
- **`post_processor.py`**: Applies consistent formatting
- **`statistical_analyzer.py`**: Provides statistical analysis utilities

### Adding New Features

1. **New data extraction**: Extend `slide_context_extractor.py`
2. **New formatting rules**: Modify `post_processor.py`
3. **New LLM prompts**: Update `llm_client.py`
4. **New text box strategies**: Extend `ppt_updater.py`

## Requirements

- **Python 3.8 or higher** (tested with Python 3.8-3.11)
- **python-pptx >= 0.6.21** (PowerPoint file manipulation)
- **openai >= 1.0.0** (OpenAI API client)

All dependencies are listed in `requirements.txt` and can be installed with:
```bash
pip install -r requirements.txt
```

### System Requirements

- **Operating System**: Windows, macOS, or Linux
- **Python**: 3.8 or higher
- **Internet Connection**: Required for OpenAI API calls
- **OpenAI API Key**: Required (get one from https://platform.openai.com/)

## License

This project is for internal use. All rights reserved.

## Reproducing Results

To reproduce results on a different machine:

1. **Copy the entire project folder** (all `.py` files, `config.json`, `requirements.txt`, `README.md`)

2. **Install Python 3.8+** on the target machine

3. **Install dependencies**:
   ```bash
   pip install -r requirements.txt
   ```

4. **Set up OpenAI API key** (see Quick Start section)

5. **Ensure the PowerPoint file** is in the project directory and matches the filename in `config.json`

6. **Run the pipeline**:
   ```bash
   python main.py
   ```

**Note**: The code uses only relative paths and environment variables - no hardcoded paths. It should work identically on Windows, macOS, and Linux.

## Support

For issues or questions:
1. Check the **Troubleshooting** section above
2. Review configuration file settings
3. Check console output for detailed error messages
4. Verify slide structure (ensure text boxes are accessible and editable)
5. Ensure all dependencies are installed correctly
