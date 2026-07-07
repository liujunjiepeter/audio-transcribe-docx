#!/usr/bin/env python3
import sys
import os
import argparse
import subprocess
import shutil

# Make sure we can import docx
try:
    import docx
    from docx.shared import Pt, Inches, RGBColor
    from docx.enum.text import WD_ALIGN_PARAGRAPH
    from docx.oxml.ns import qn
except ImportError:
    print("Error: 'python-docx' library is not installed in the python environment.", file=sys.stderr)
    print("Please install it using: pip install python-docx", file=sys.stderr)
    sys.exit(1)

def set_run_font(run, font_name="Microsoft YaHei"):
    """Set both Latin and East Asian font names to ensure font consistency in Word."""
    run.font.name = font_name
    rPr = run._r.get_or_add_rPr()
    rFonts = rPr.get_or_add_rFonts()
    rFonts.set(qn('w:ascii'), font_name)
    rFonts.set(qn('w:hAnsi'), font_name)
    rFonts.set(qn('w:eastAsia'), font_name)

def run_transcribe(audio_path, output_dir, model="base", language="Chinese"):
    """Run Whisper CLI to transcribe the audio."""
    whisper_path = "/opt/anaconda3/bin/whisper"
    if not os.path.exists(whisper_path):
        # Fallback to searching PATH
        resolved_path = shutil.which("whisper")
        if resolved_path:
            whisper_path = resolved_path
        else:
            print(f"Error: Whisper CLI not found at '{whisper_path}' or on PATH.", file=sys.stderr)
            sys.exit(1)
            
    if not os.path.exists(audio_path):
        print(f"Error: Audio file not found at '{audio_path}'", file=sys.stderr)
        sys.exit(1)
        
    os.makedirs(output_dir, exist_ok=True)
    
    cmd = [
        whisper_path,
        audio_path,
        "--model", model,
        "--language", language,
        "--output_dir", output_dir
    ]
    
    print(f"Executing: {' '.join(cmd)}")
    try:
        # Run Whisper and forward stdout/stderr
        result = subprocess.run(cmd, check=True, text=True)
        print("Whisper transcription completed successfully.")
        return 0
    except subprocess.CalledProcessError as e:
        print(f"Error: Whisper process failed with exit code {e.returncode}", file=sys.stderr)
        return e.returncode

def run_compile(input_txt_path, output_docx_path, title="语音转文字速记"):
    """Compile formatted markdown/text to a styled DOCX file with unified font."""
    if not os.path.exists(input_txt_path):
        print(f"Error: Input file not found at '{input_txt_path}'", file=sys.stderr)
        sys.exit(1)
        
    doc = docx.Document()
    
    # Page margins (Standard 2.54 cm / 1 inch)
    for section in doc.sections:
        section.top_margin = Inches(1.0)
        section.bottom_margin = Inches(1.0)
        section.left_margin = Inches(1.0)
        section.right_margin = Inches(1.0)
        
    # Title
    p_title = doc.add_paragraph()
    p_title.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run_title = p_title.add_run(title)
    set_run_font(run_title, "Microsoft YaHei")
    run_title.font.size = Pt(18)
    run_title.font.bold = True
    run_title.font.color.rgb = RGBColor(0x11, 0x11, 0x11)
    p_title.paragraph_format.space_before = Pt(12)
    p_title.paragraph_format.space_after = Pt(24)
    
    with open(input_txt_path, 'r', encoding='utf-8') as f:
        content = f.read()
        
    lines = content.split('\n')
    for line in lines:
        line = line.strip()
        if not line:
            continue
            
        if line.startswith('## '):
            # Heading 1 (Markdown H2)
            p = doc.add_paragraph()
            p.paragraph_format.space_before = Pt(16)
            p.paragraph_format.space_after = Pt(6)
            p.paragraph_format.keep_with_next = True
            
            run = p.add_run(line[3:])
            set_run_font(run, "Microsoft YaHei")
            run.font.size = Pt(14)
            run.font.bold = True
            run.font.color.rgb = RGBColor(0x22, 0x22, 0x22)
            
        elif line.startswith('### '):
            # Heading 2 (Markdown H3)
            p = doc.add_paragraph()
            p.paragraph_format.space_before = Pt(12)
            p.paragraph_format.space_after = Pt(4)
            p.paragraph_format.keep_with_next = True
            
            run = p.add_run(line[4:])
            set_run_font(run, "Microsoft YaHei")
            run.font.size = Pt(11.5)
            run.font.bold = True
            run.font.color.rgb = RGBColor(0x44, 0x44, 0x44)
            
        elif line.startswith('* ') or line.startswith('- '):
            # Bullet list items
            p = doc.add_paragraph(style='List Bullet')
            p.paragraph_format.line_spacing = 1.3
            p.paragraph_format.space_after = Pt(4)
            
            bullet_text = line[2:].strip()
            
            # Simple bold checks
            if bullet_text.startswith('**') and '**' in bullet_text[2:]:
                end_bold_idx = bullet_text.find('**', 2)
                bold_part = bullet_text[2:end_bold_idx]
                normal_part = bullet_text[end_bold_idx+2:].strip()
                
                run_bold = p.add_run(bold_part)
                set_run_font(run_bold, "Microsoft YaHei")
                run_bold.font.size = Pt(10.5)
                run_bold.font.bold = True
                
                run_normal = p.add_run(normal_part)
                set_run_font(run_normal, "Microsoft YaHei")
                run_normal.font.size = Pt(10.5)
            else:
                run = p.add_run(bullet_text)
                set_run_font(run, "Microsoft YaHei")
                run.font.size = Pt(10.5)
                
        elif any(line.startswith(f"{i}. ") for i in range(1, 10)):
            # Numbered list items
            p = doc.add_paragraph()
            p.paragraph_format.line_spacing = 1.3
            p.paragraph_format.space_after = Pt(4)
            
            if '**' in line:
                parts = line.split('**')
                run_prefix = p.add_run(parts[0])
                set_run_font(run_prefix, "Microsoft YaHei")
                run_prefix.font.size = Pt(10.5)
                
                run_bold = p.add_run(parts[1])
                set_run_font(run_bold, "Microsoft YaHei")
                run_bold.font.size = Pt(10.5)
                run_bold.font.bold = True
                
                run_normal = p.add_run(parts[2])
                set_run_font(run_normal, "Microsoft YaHei")
                run_normal.font.size = Pt(10.5)
            else:
                run = p.add_run(line)
                set_run_font(run, "Microsoft YaHei")
                run.font.size = Pt(10.5)
                
        elif line.startswith('---'):
            continue
            
        else:
            # Paragraph
            p = doc.add_paragraph()
            p.paragraph_format.line_spacing = 1.3
            p.paragraph_format.space_after = Pt(6)
            
            text_rem = line
            while '**' in text_rem:
                start_bold = text_rem.find('**')
                end_bold = text_rem.find('**', start_bold + 2)
                if end_bold == -1:
                    break
                
                if start_bold > 0:
                    run_normal = p.add_run(text_rem[:start_bold])
                    set_run_font(run_normal, "Microsoft YaHei")
                    run_normal.font.size = Pt(10.5)
                
                run_bold = p.add_run(text_rem[start_bold+2:end_bold])
                set_run_font(run_bold, "Microsoft YaHei")
                run_bold.font.size = Pt(10.5)
                run_bold.font.bold = True
                
                text_rem = text_rem[end_bold+2:]
            
            if text_rem:
                run_normal = p.add_run(text_rem)
                set_run_font(run_normal, "Microsoft YaHei")
                run_normal.font.size = Pt(10.5)
                
    doc.save(output_docx_path)
    print(f"DOCX compiled successfully at: {output_docx_path}")
    return 0

def main():
    parser = argparse.ArgumentParser(description="Helper script for audio transcription and Word document compilation.")
    subparsers = parser.add_subparsers(dest="command", required=True)
    
    # Transcribe parser
    parser_transcribe = subparsers.add_parser("transcribe", help="Transcribe audio file using Whisper CLI.")
    parser_transcribe.add_argument("--audio", required=True, help="Path to audio file.")
    parser_transcribe.add_argument("--output-dir", required=True, help="Directory to save transcription files.")
    parser_transcribe.add_argument("--model", default="base", help="Whisper model to use (default: base).")
    parser_transcribe.add_argument("--language", default="Chinese", help="Whisper transcription language (default: Chinese).")
    
    # Compile parser
    parser_compile = subparsers.add_parser("compile", help="Compile formatted markdown/text to DOCX.")
    parser_compile.add_argument("--input", required=True, help="Path to formatted text file.")
    parser_compile.add_argument("--output", required=True, help="Path to target DOCX file.")
    parser_compile.add_argument("--title", default="语音转文字速记", help="Document title.")
    
    args = parser.parse_args()
    
    if args.command == "transcribe":
        sys.exit(run_transcribe(args.audio, args.output_dir, args.model, args.language))
    elif args.command == "compile":
        sys.exit(run_compile(args.input, args.output, args.title))

if __name__ == '__main__':
    main()
