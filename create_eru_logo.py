#!/usr/bin/env python3
"""Create ERU logo image programmatically"""

import math
from PIL import Image, ImageDraw, ImageFont
import os

def create_eru_logo(output_path="eru_logo.png", size=400):
    img = Image.new("RGBA", (size, size), (255, 255, 255, 0))
    draw = ImageDraw.Draw(img)

    cx, cy = size // 2, size // 2

    # --- Colors ---
    red = (139, 0, 14)
    blue = (0, 45, 114)

    # --- Draw the 6-pointed star (ERU style) ---
    # The ERU logo has a star-like shape with 6 points
    def star_polygon(cx, cy, r_outer, r_inner, num_points, rotation=0):
        points = []
        for i in range(num_points * 2):
            angle = math.pi / num_points * i + rotation
            r = r_outer if i % 2 == 0 else r_inner
            x = cx + r * math.sin(angle)
            y = cy - r * math.cos(angle)
            points.append((x, y))
        return points

    # Draw star
    star_pts = star_polygon(cx, cy - 20, r_outer=85, r_inner=22, num_points=6, rotation=0)
    draw.polygon(star_pts, fill=red)

    # --- Draw "ERU" text ---
    try:
        font_big = ImageFont.truetype("/usr/share/fonts/truetype/liberation/LiberationSans-Bold.ttf", 55)
        font_medium = ImageFont.truetype("/usr/share/fonts/truetype/liberation/LiberationSans-Bold.ttf", 22)
        font_small = ImageFont.truetype("/usr/share/fonts/truetype/liberation/LiberationSans-Regular.ttf", 18)
        font_arabic = ImageFont.truetype("/usr/share/fonts/truetype/liberation/LiberationSans-Regular.ttf", 20)
    except Exception:
        font_big = ImageFont.load_default()
        font_medium = font_big
        font_small = font_big
        font_arabic = font_big

    # ERU text
    eru_y = cy + 52
    bbox = draw.textbbox((0, 0), "ERU", font=font_big)
    text_w = bbox[2] - bbox[0]
    draw.text((cx - text_w // 2, eru_y), "ERU", fill=red, font=font_big)

    # Circular text "Egyptian Russian University"
    radius_text = 148
    text_arc = "Egyptian Russian University"
    num_chars = len(text_arc)
    
    total_angle = math.pi * 0.90  # span 90% of the top arc
    start_angle = -math.pi / 2 - total_angle / 2 + math.radians(5)

    for i, char in enumerate(text_arc):
        angle = start_angle + (i / (num_chars - 1)) * total_angle
        x = cx + radius_text * math.cos(angle) - 6
        y = cy - 20 + radius_text * math.sin(angle) - 8
        # Rotate each character
        char_img = Image.new("RGBA", (30, 30), (255, 255, 255, 0))
        char_draw = ImageDraw.Draw(char_img)
        char_draw.text((0, 0), char, fill=blue, font=font_medium)
        rot_angle = math.degrees(angle) + 90
        char_img_r = char_img.rotate(-rot_angle, expand=True)
        img.paste(char_img_r, (int(x), int(y)), char_img_r)

    # Arabic text below ERU
    arabic_text = "الجامعة المصرية الروسية"
    bbox2 = draw.textbbox((0, 0), arabic_text, font=font_arabic)
    tw2 = bbox2[2] - bbox2[0]
    draw.text((cx - tw2 // 2, cy + 118), arabic_text, fill=blue, font=font_arabic)

    # Draw circle border
    border_r = 155
    draw.ellipse(
        [cx - border_r - 20, cy - 20 - border_r, cx + border_r - 20, cy - 20 + border_r],
        outline=blue, width=3
    )

    img.save(output_path, "PNG")
    print(f"Logo saved to {output_path}")

if __name__ == "__main__":
    create_eru_logo()
