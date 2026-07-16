import os
import logging
from pypdf import PdfWriter

logger = logging.getLogger(__name__)

def merge_pdfs(pdf_paths: list[str], output_path: str) -> None:
    """
    Merges multiple PDF files into a single PDF file.
    
    Args:
        pdf_paths (list[str]): List of absolute paths to the PDF files to merge.
        output_path (str): Absolute path to the destination merged PDF file.
        
    Raises:
        ValueError: If there are fewer than 2 files to merge.
        FileNotFoundError: If any of the source PDF files are missing.
        Exception: For other write or read issues.
    """
    if not pdf_paths or len(pdf_paths) < 2:
        raise ValueError("At least two PDF files are required for merging.")
        
    output_path = os.path.abspath(output_path)
    
    # Ensure all input paths are absolute and exist
    resolved_paths = []
    for path in pdf_paths:
        abs_path = os.path.abspath(path)
        if not os.path.exists(abs_path):
            raise FileNotFoundError(f"Source PDF file not found: {abs_path}")
        resolved_paths.append(abs_path)
        
    logger.info(f"Starting merge of {len(resolved_paths)} PDF files into: {output_path}")
    
    merger = PdfWriter()
    try:
        for path in resolved_paths:
            logger.info(f"Appending PDF: {path}")
            merger.append(path)
            
        logger.info(f"Writing merged PDF to: {output_path}")
        # Ensure target directory exists
        os.makedirs(os.path.dirname(output_path), exist_ok=True)
        
        with open(output_path, "wb") as output_file:
            merger.write(output_file)
            
        logger.info("PDF merge completed successfully.")
        
    except Exception as e:
        logger.error(f"Error during PDF merge: {str(e)}")
        raise e
        
    finally:
        merger.close()
        logger.info("PDF merger closed and cleaned up.")
