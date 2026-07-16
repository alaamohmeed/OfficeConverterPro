import os
import logging
import pythoncom
import win32com.client

logger = logging.getLogger(__name__)

def convert_excel_to_pdf(input_path: str, output_path: str) -> None:
    """
    Converts an Excel (.xlsx or .xls) workbook to a PDF file using Microsoft Excel COM automation.
    Preserves page layouts, sheet orientations, and print areas.
    
    Args:
        input_path (str): Absolute path to the source Excel workbook.
        output_path (str): Absolute path to the destination PDF file.
        
    Raises:
        Exception: If Excel is not installed, if conversion fails, or if an I/O error occurs.
    """
    input_path = os.path.abspath(input_path)
    output_path = os.path.abspath(output_path)
    
    if not os.path.exists(input_path):
        raise FileNotFoundError(f"Source file not found: {input_path}")
        
    # COM Initialization is critical for multithreaded environments
    pythoncom.CoInitialize()
    
    excel = None
    workbook = None
    try:
        logger.info("Initializing Excel COM library...")
        try:
            excel = win32com.client.Dispatch("Excel.Application")
        except Exception as e:
            raise RuntimeError(
                "Microsoft Excel is not installed or could not be loaded via COM automation."
            ) from e
            
        # Hide Excel UI and suppress popups/warnings
        excel.Visible = False
        excel.DisplayAlerts = False
        excel.ScreenUpdating = False
        
        logger.info(f"Opening Excel workbook: {input_path}")
        # Open(Filename, UpdateLinks, ReadOnly, ...)
        workbook = excel.Workbooks.Open(input_path, UpdateLinks=False, ReadOnly=True)
        
        logger.info("Configuring worksheet page setup parameters...")
        # Iterating through worksheets is a good practice to ensure print settings are intact.
        # We can also dynamically configure pages to fit columns if requested,
        # but to satisfy "preserve page layout and print settings", we export directly
        # and ensure Excel respects existing print settings.
        
        logger.info(f"Saving PDF to: {output_path}")
        # ExportAsFixedFormat(Type, Filename, Quality, IncludeDocProperties, IgnorePrintAreas, From, To, OpenAfterPublish)
        # Type: 0 = xlTypePDF
        # Quality: 0 = xlQualityStandard
        # IgnorePrintAreas: False (to preserve print areas and layouts)
        workbook.ExportAsFixedFormat(
            Type=0,
            Filename=output_path,
            Quality=0,
            IncludeDocProperties=True,
            IgnorePrintAreas=False,
            OpenAfterPublish=False
        )
        logger.info("Excel conversion completed successfully.")
        
    except Exception as e:
        logger.error(f"Error during Excel conversion: {str(e)}")
        raise e
        
    finally:
        # Guarantee cleanup of COM objects
        if workbook:
            try:
                workbook.Close(SaveChanges=False)
            except Exception as e:
                logger.warning(f"Error closing Excel workbook: {e}")
        if excel:
            try:
                excel.Quit()
            except Exception as e:
                logger.warning(f"Error quitting Excel application: {e}")
                
        # Uninitialize COM for this thread
        pythoncom.CoUninitialize()
        logger.info("Excel COM library uninitialized.")
