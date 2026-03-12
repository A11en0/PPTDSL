# PPTDSL Examples

This directory contains example scripts demonstrating how to use PPTDSL.

## Examples

### create_presentation.py

Creates a simple presentation programmatically using the DSL format.

```bash
python examples/create_presentation.py
```

This will create `example_output.pptx` with a title slide.

## Usage Patterns

### 1. Parse existing PPTX to JSON

```python
from pptdsl import PPTXParser
import json

parser = PPTXParser("input.pptx")
dsl_data = parser.parse()

with open("output.json", "w") as f:
    json.dump(dsl_data, f, indent=2)
```

### 2. Build PPTX from JSON

```python
from pptdsl import PPTXBuilder
import json

with open("input.json", "r") as f:
    dsl_data = json.load(f)

builder = PPTXBuilder(dsl_data)
builder.build("output.pptx")
```

### 3. Modify and rebuild

```python
from pptdsl import PPTXParser, PPTXBuilder

# Parse
parser = PPTXParser("input.pptx")
dsl_data = parser.parse()

# Modify
dsl_data["title"] = "Modified Title"
dsl_data["slides"][0]["shapes"][0]["text_frame"]["paragraphs"][0]["runs"][0]["text"] = "New Text"

# Rebuild
builder = PPTXBuilder(dsl_data)
builder.build("modified.pptx")
```
