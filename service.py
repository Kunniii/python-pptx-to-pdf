import comtypes.client
import pythoncom

def pptx_to_pdf(input_path, output_path, formatType = 32):
    powerpoint = None
    pythoncom.CoInitialize()
    try:
        powerpoint = comtypes.client.CreateObject("PowerPoint.Application")
        powerpoint.Visible = 1
        presentation = powerpoint.Presentations.Open(input_path, WithWindow=False)
        presentation.SaveAs(output_path, formatType)  # 32 = PDF
        presentation.Close()
    finally:
        if powerpoint:
            powerpoint.Quit()
        pythoncom.CoUninitialize()
