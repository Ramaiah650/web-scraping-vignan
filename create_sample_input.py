"""Create a sample input Excel file."""

from pathlib import Path

import pandas as pd

sample = pd.DataFrame(
    {
        "Reg": [
            "N220001",
            "N220002",
            "N220003",
        ]
    }
)

output = Path(__file__).resolve().parent / "input_regs.xlsx"
sample.to_excel(output, index=False)
print(f"Created sample file: {output}")
