import os
import logging
import pythoncom
import win32com.client

logger = logging.getLogger(__name__)

def convert_powerpoint_to_pdf(input_path: str, output_path: str) -> None:
    """
    Converts a PowerPoint (.pptx or .ppt) presentation to a PDF file using Microsoft PowerPoint COM automation.
    
    Args:
        input_path (str): Absolute path to the source PowerPoint presentation.
        output_path (str): Absolute path to the destination PDF file.
        
    Raises:
        Exception: If PowerPoint is not installed, if conversion fails, or if an I/O error occurs.
    """
    input_path = os.path.abspath(input_path)
    output_path = os.path.abspath(output_path)
    
    if not os.path.exists(input_path):
        raise FileNotFoundError(f"Source file not found: {input_path}")
        
    # COM Initialization is critical for multithreaded environments
    pythoncom.CoInitialize()
    
    powerpoint = None
    presentation = None
    try:
        logger.info("Initializing PowerPoint COM library...")
        try:
            powerpoint = win32com.client.Dispatch("PowerPoint.Application")
        except Exception as e:
            raise RuntimeError(
                "Microsoft PowerPoint is not installed or could not be loaded via COM automation."
            ) from e
            
        logger.info(f"Opening PowerPoint presentation: {input_path}")
        # Presentations.Open(FileName, ReadOnly, Untitled, WithWindow)
        # We pass ReadOnly=True (True), Untitled=False (False), WithWindow=False (False)
        # Using True/False works, but using integer constants -1 (msoTrue) and 0 (msoFalse) is most robust.
        presentation = powerpoint.Presentations.Open(
            input_path,
            -1,  # ReadOnly = msoTrue
            0,   # Untitled = msoFalse
            0    # WithWindow = msoFalse (prevents window from flashing open)
        )
        
        logger.info(f"Saving PDF to: {output_path}")
        # SaveAs format 32 is ppSaveAsPDF
        presentation.SaveAs(output_path, 32)
        logger.info("PowerPoint conversion completed successfully.")
        
    except Exception as e:
        logger.error(f"Error during PowerPoint conversion: {str(e)}")
        raise e
        
    finally:
        # Guarantee cleanup of COM objects
        if presentation:
            try:
                presentation.Close()
            except Exception as e:
                logger.warning(f"Error closing PowerPoint presentation: {e}")
        if powerpoint:
            try:
                powerpoint.Quit()
            except Exception as e:
                logger.warning(f"Error quitting PowerPoint application: {e}")
                
        # Uninitialize COM for this thread
        pythoncom.CoUninitialize()
        logger.info("PowerPoint COM library uninitialized.")
