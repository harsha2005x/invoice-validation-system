# \# Invoice Validation System

# 

# \## Project Overview

# 

# The Invoice Validation System is a Python-based solution designed to evaluate the accuracy of automated invoice data extraction. It compares extracted invoice data against a predefined master answer key and generates a structured Excel validation report.

# 

# The system includes 30 synthetic invoices with fictional company details for testing and evaluation.

# 

# \## Key Features

# 

# \- Automated invoice data extraction from PDF documents.

# \- Field-level comparison against a master answer key.

# \- Date normalization to DD-MM-YYYY format.

# \- Preservation of original date values for reference.

# \- Detection of ambiguous and invalid dates without guessing.

# \- Identification of incorrect and missing field values.

# \- Detection of missing, extra and duplicate invoices.

# \- Automated Excel report generation.

# \- Colour-coded validation results and summary statistics.

# 

# \## Technologies Used

# 

# \- Python

# \- pdfplumber

# \- openpyxl

# \- CSV

# \- Microsoft Excel

# \- Git and GitHub

# 

# \## Project Files

# 

# | File | Description |

# |---|---|

# | sample\_invoices\_30.pdf | Collection of 30 synthetic invoices |

# | correct\_answers.xlsx | Master answer key |

# | extract\_invoices.py | PDF invoice data extraction program |

# | compare\_answers.py | Invoice data validation program |

# | extracted\_answers.csv | Extracted invoice data |

# | example\_extracted\_answers.csv | Sample data containing intentional errors |

# | comparison\_report.xlsx | Generated validation report |

# | requirements.txt | Required Python dependencies |

# | .gitattributes | Git file handling configuration |

# 

# \## Installation

# 

# Ensure Python is installed on your system.

# 

# Install the required dependencies:

# 

# ```bash

# python -m pip install -r requirements.txt

# ```

# 

# \## Usage

# 

# \### Step 1: Extract Invoice Data

# 

# ```bash

# python extract\_invoices.py

# ```

# 

# This generates the extracted\_answers.csv file.

# 

# \### Step 2: Validate Extracted Data

# 

# ```bash

# python compare\_answers.py --input extracted\_answers.csv

# ```

# 

# This generates comparison\_report.xlsx.

# 

# \### Step 3: Validate Alternative Input

# 

# ```bash

# python compare\_answers.py --input example\_extracted\_answers.csv --output error\_test\_report.xlsx

# ```

# 

# \## Date Normalization and Validation

# 

# Recognized, unambiguous dates are converted to DD-MM-YYYY format before comparison. Original date values are retained separately to maintain transparency and traceability.

# 

# Dates with multiple possible interpretations are flagged as TO CHECK rather than assigning an assumed date.

# 

# | Original Date | Normalized Date | Result |

# |---|---|---|

# | 2026-01-25 | 25-01-2026 | VALID |

# | 25/01/2026 | 25-01-2026 | VALID |

# | 01/25/2026 | 25-01-2026 | VALID |

# | 05/01/2026 | Not assigned | TO CHECK |

# | 31/02/2026 | Not assigned | TO CHECK |

# | Empty value | Not assigned | MISSING |

# 

# \## Validation Statuses

# 

# | Status | Description |

# |---|---|

# | CORRECT | Extracted value matches the expected value |

# | WRONG | Extracted value differs from the expected value |

# | MISSING | Required extracted field is empty |

# | TO CHECK | Date is ambiguous, invalid or requires manual verification |

# | MISSING INVOICE | Expected invoice is absent from the extracted data |

# | EXTRA INVOICE | Extracted invoice is not present in the answer key |

# | DUPLICATE INVOICE | Multiple records contain the same invoice number |

# 

# \## Excel Report Structure

# 

# The generated report contains two worksheets.

# 

# \### Field Results

# 

# \- Invoice number

# \- Field name

# \- Original expected value

# \- Original extracted value

# \- Normalized expected date

# \- Normalized extracted date

# \- Validation status

# 

# \### Summary

# 

# \- Correct field count

# \- Wrong field count

# \- Missing field count

# \- Manual verification count

# \- Missing invoice count

# \- Extra invoice count

# \- Duplicate invoice count

# \- Invoice identification details

# 

# \## Testing and Results

# 

# The system was tested using 30 invoices containing 390 evaluated fields.

# 

# | Validation Status | Original Dataset | Ambiguous Date Test |

# |---|---:|---:|

# | CORRECT | 390 | 389 |

# | WRONG | 0 | 0 |

# | MISSING | 0 | 0 |

# | TO CHECK | 0 | 1 |

# | MISSING INVOICE | 0 | 0 |

# | EXTRA INVOICE | 0 | 0 |

# | DUPLICATE INVOICE | 0 | 0 |

# 

# The original dataset achieved 100% field-level accuracy. The ambiguous date test successfully identified the modified date and flagged it for manual verification without affecting the remaining fields.

# \## Reproducing the Ambiguous Date Test

# 

# The tests directory contains a sample dataset with an intentionally ambiguous date and its corresponding validation report.

# 

# | File | Description |

# |---|---|

# | tests/date\_test.csv | Dataset containing an ambiguous invoice date |

# | tests/date\_test\_report.xlsx | Verified ambiguous date validation report |

# 

# Run the following command to reproduce the test:

# 

# ```bash

# python compare\_answers.py --input tests/date\_test.csv --output tests/date\_test\_report.xlsx

# ```

# 

# Expected results:

# 

# \- Correct: 389

# \- To Check: 1

# \- Wrong: 0

# \- Missing: 0

# \- Missing invoices: 0

# \- Extra invoices: 0

# \- Duplicate invoices: 0

# 

# This test demonstrates that ambiguous dates are identified and flagged for manual verification without affecting the remaining invoice fields.

# 



# \## Limitations

# 

# \- Invoice extraction is designed for the supplied sample invoice layout.

# \- Unsupported or ambiguous date formats require manual verification.

# \- Validation accuracy depends on the correctness of the master answer key.

# 

# \## Future Enhancements

# 

# \- Support for multiple invoice layouts.

# \- OCR integration for scanned invoices.

# \- Automated unit testing.

# \- Additional date format support.

# \- Interactive validation dashboard.

# 

# \## Conclusion

# 

# The Invoice Validation System provides a structured and reliable approach to evaluating invoice extraction accuracy. Date normalization, original value preservation and ambiguity detection improve the consistency, transparency and reliability of the validation process.

# 

