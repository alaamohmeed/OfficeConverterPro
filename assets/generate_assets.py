import os
import sys
from PIL import Image, ImageDraw, ImageFont

def get_font(font_name="segoeui.ttf", size=16):
    """Try to load a font from standard Windows locations, or return default."""
    if sys.platform == "win32":
        paths = [
            os.path.join(os.environ.get("SystemRoot", "C:\\Windows"), "Fonts", font_name),
            os.path.join(os.environ.get("SystemRoot", "C:\\Windows"), "Fonts", "arial.ttf")
        ]
        for path in paths:
            if os.path.exists(path):
                try:
                    return ImageFont.truetype(path, size)
                except Exception:
                    pass
    return ImageFont.load_default()

def draw_gradient(draw, width, height, color_start, color_end):
    """Draws a smooth diagonal linear gradient."""
    r1, g1, b1 = color_start
    r2, g2, b2 = color_end
    
    for y in range(height):
        for x in range(width):
            # Calculate interpolation factor based on diagonal distance
            factor = (x + y) / (width + height)
            r = int(r1 + (r2 - r1) * factor)
            g = int(g1 + (g2 - g1) * factor)
            b = int(b1 + (b2 - b1) * factor)
            draw.point((x, y), fill=(r, g, b))

def generate_logo(assets_dir):
    """Generates a premium 256x256 logo.png."""
    width, height = 256, 256
    img = Image.new("RGBA", (width, height), (0, 0, 0, 0))
    draw = ImageDraw.Draw(img)
    
    # 1. Background Circle with Gradient (drawn inside a mask)
    mask = Image.new("L", (width, height), 0)
    mask_draw = ImageDraw.Draw(mask)
    mask_draw.ellipse((8, 8, width - 8, height - 8), fill=255)
    
    gradient_img = Image.new("RGB", (width, height))
    grad_draw = ImageDraw.Draw(gradient_img)
    # Fluent blue to purple gradient
    draw_gradient(grad_draw, width, height, (0, 120, 212), (134, 96, 169))
    
    # Composite the gradient into the circle
    img.paste(gradient_img, (0, 0), mask=mask)
    
    # 2. Draw Stylized Document Shapes in the center
    # Document 1 (background sheet)
    draw.rounded_rectangle(
        (60, 50, 170, 180),
        radius=12,
        fill=(255, 255, 255, 60),
        outline=(255, 255, 255, 100),
        width=3
    )
    
    # Document 2 (foreground sheet, slightly offset)
    draw.rounded_rectangle(
        (85, 75, 195, 205),
        radius=12,
        fill=(255, 255, 255, 235),
        outline=(255, 255, 255, 255),
        width=4
    )
    
    # Draw horizontal text lines on the foreground document
    draw.line((110, 110, 170, 110), fill=(0, 120, 212), width=4)
    draw.line((110, 130, 170, 130), fill=(0, 120, 212), width=4)
    draw.line((110, 150, 150, 150), fill=(0, 120, 212), width=4)
    
    # 3. Draw a sleek modern arrow looping around (conversion representation)
    # Arrow tail circle
    draw.ellipse((40, 150, 80, 190), fill=(16, 124, 65), outline=(255, 255, 255), width=3)
    # White checkmark or double arrow in tail circle
    font_bold = get_font("segoeui.ttf", 20)
    # Draw a bold PDF text in a small label
    draw.rounded_rectangle(
        (35, 155, 95, 185),
        radius=6,
        fill=(232, 17, 35),
        outline=(255, 255, 255),
        width=2
    )
    draw.text((45, 158), "PDF", fill=(255, 255, 255), font=get_font("segoeui.ttf", 12))
    
    # Save logo
    logo_path = os.path.join(assets_dir, "logo.png")
    img.save(logo_path, "PNG")
    print(f"Generated logo at: {logo_path}")
    
    # Save icon.ico (using multiple standard sizes)
    icon_path = os.path.join(assets_dir, "icon.ico")
    img.save(
        icon_path,
        format="ICO",
        sizes=[(16, 16), (32, 32), (48, 48), (256, 256)]
    )
    print(f"Generated icon at: {icon_path}")

def generate_splash(assets_dir):
    """Generates a professional 600x350 splash.png."""
    width, height = 600, 350
    img = Image.new("RGB", (width, height))
    draw = ImageDraw.Draw(img)
    
    # Dark Fluent gradient background
    draw_gradient(draw, width, height, (18, 18, 20), (32, 32, 36))
    
    # Draw some sleek background circles for depth
    draw.ellipse((400, -100, 750, 250), outline=(255, 255, 255, 10), width=1)
    draw.ellipse((350, -150, 800, 300), outline=(255, 255, 255, 5), width=1)
    
    # Paste Logo
    logo_path = os.path.join(assets_dir, "logo.png")
    if os.path.exists(logo_path):
        logo_img = Image.open(logo_path).resize((130, 130), Image.Resampling.LANCZOS)
        img.paste(logo_img, (50, 100), logo_img)
        
    # App Title
    font_title = get_font("segoeuib.ttf", 36)
    if isinstance(font_title, ImageFont.ImageFont):
        # Bold title fallback helper if segoeuib doesn't load
        font_title = get_font("segoeui.ttf", 36)
        
    draw.text((210, 110), "OfficeConverterPro", fill=(255, 255, 255), font=font_title)
    
    # Subtitle
    font_sub = get_font("segoeui.ttf", 16)
    draw.text((215, 160), "Word, PowerPoint, and Excel to PDF", fill=(174, 174, 175), font=font_sub)
    
    # Version & Info
    font_version = get_font("segoeui.ttf", 12)
    draw.text((215, 195), "Version 1.0.0 (64-bit)", fill=(110, 110, 115), font=font_version)
    draw.text((50, 300), "Loading application modules...", fill=(150, 150, 155), font=font_version)
    
    # Copyright
    draw.text((450, 300), "© 2026 OfficeConverterPro", fill=(110, 110, 115), font=font_version)
    
    # Loading Accent strip
    draw.rectangle((0, 344, width, 350), fill=(0, 120, 212))
    
    # Save splash
    splash_path = os.path.join(assets_dir, "splash.png")
    img.save(splash_path, "PNG")
    print(f"Generated splash at: {splash_path}")

def generate_checkbox_tick(assets_dir):
    """Generates check.png used by QSS checkbox ticks."""
    img = Image.new("RGBA", (16, 16), (0, 0, 0, 0))
    draw = ImageDraw.Draw(img)
    # Draw simple white tick/checkmark
    draw.line((3, 8, 7, 12), fill=(255, 255, 255), width=2)
    draw.line((7, 12, 13, 4), fill=(255, 255, 255), width=2)
    check_path = os.path.join(assets_dir, "check.png")
    img.save(check_path, "PNG")
    print(f"Generated check.png tick at: {check_path}")

if __name__ == "__main__":
    target_dir = os.path.dirname(os.path.abspath(__file__))
    os.makedirs(target_dir, exist_ok=True)
    generate_logo(target_dir)
    generate_splash(target_dir)
    generate_checkbox_tick(target_dir)
    print("All assets generated successfully.")
