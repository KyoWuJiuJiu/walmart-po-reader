"""Cross-platform RTF-to-text conversion.
- macOS: uses built-in textutil (subprocess)
- Linux/Windows: uses striprtf (pure Python, install via pip)
"""
import os
import re
import subprocess
import sys


def rtf_to_text(rtf_path):
    """Convert an RTF file to plain text.
    
    Args:
        rtf_path: Path to the .rtf file
    
    Returns:
        Plain text string
    """
    # Try macOS textutil first (built-in, no deps)
    if sys.platform == 'darwin':
        try:
            result = subprocess.run(
                ['textutil', '-convert', 'txt', '-stdout', rtf_path],
                capture_output=True, text=True, timeout=30
            )
            if result.returncode == 0:
                return result.stdout
        except (subprocess.TimeoutExpired, FileNotFoundError):
            pass
    
    # Fall back to striprtf (pure Python)
    try:
        from striprtf.striprtf import rtf_to_text as _striprtf
        with open(rtf_path, 'r', encoding='utf-8', errors='replace') as f:
            rtf = f.read()
        return _striprtf(rtf)
    except ImportError:
        raise RuntimeError(
            "Could not convert RTF. Install striprtf: pip install striprtf\n"
            "Or use macOS with textutil."
        )


def convert_all_rtfs(rtf_dir, txt_dir):
    """Convert all poDel*.rtf files in rtf_dir to .txt in txt_dir."""
    import glob
    os.makedirs(txt_dir, exist_ok=True)
    for rtf_path in sorted(glob.glob(os.path.join(rtf_dir, 'poDel*.rtf'))):
        fname = os.path.basename(rtf_path)
        txt_name = fname.replace('.rtf', '.txt')
        txt_path = os.path.join(txt_dir, txt_name)
        print(f"  Converting {fname}...")
        text = rtf_to_text(rtf_path)
        with open(txt_path, 'w', encoding='utf-8') as f:
            f.write(text)
    print(f"Done. Text files saved to {txt_dir}/")
