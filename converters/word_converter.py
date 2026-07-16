import os
import logging
import pythoncom
import win32com.client

logger = logging.getLogger(__name__)

def convert_word_to_pdf(input_path: str, output_path: str) -> None:
    """
    Converts a Word (.docx or .doc) document to a PDF file using Microsoft Word COM automation.
    
    Args:
        input_path (str): Absolute path to the source Word document.
        output_path (str): Absolute path to the destination PDF file.
        
    Raises:
        Exception: If Word is not installed, if conversion fails, or if an I/O error occurs.
    """
    input_path = os.path.abspath(input_path)
    output_path = os.path.abspath(output_path)
    
    if not os.path.exists(input_path):
        raise FileNotFoundError(f"Source file not found: {input_path}")
        
    # COM Initialization is critical for multithreaded environments
    pythoncom.CoInitialize()
    
    word = None
    doc = None
    try:
        logger.info("Initializing Word COM library...")
        try:
            # DispatchEx starts a new process instance of Word, but Dispatch works too.
            # Using Dispatch is generally preferred as it attaches to an existing instance if available,
            # which is faster. If that fails, it launches a new one.
            word = win32com.client.Dispatch("Word.Application")
        except Exception as e:
            raise RuntimeError(
                "Microsoft Word is not installed or could not be loaded via COM automation."
            ) from e

        # Ensure Word is hidden and doesn't show alerts
        word.Visible = False
        word.DisplayAlerts = 0  # wdAlertsNone
        
        logger.info(f"Opening Word document: {input_path}")
        # Open(FileName, ConfirmConversions, ReadOnly, ...)
        doc = word.Documents.Open(input_path, ConfirmConversions=False, ReadOnly=True)
        
        logger.info(f"Saving PDF to: {output_path}")
        # SaveAs2 format 17 is wdFormatPDF
        doc.SaveAs2(output_path, FileFormat=17)
        logger.info("Word conversion completed successfully.")
        
    except Exception as e:
        logger.error(f"Error during Word conversion: {str(e)}")
        raise e
        
    finally:
        # Guarantee cleanup of COM objects
        if doc:
            try:
                doc.Close(0)  # wdDoNotSaveChanges
            except Exception as e:
                logger.warning(f"Error closing Word document: {e}")
        if word:
            try:
                word.Quit()
            except Exception as e:
                logger.warning(f"Error quitting Word application: {e}")
                
        # Uninitialize COM for this thread
        pythoncom.CoUninitialize()
        logger.info("Word COM library uninitialized.")
