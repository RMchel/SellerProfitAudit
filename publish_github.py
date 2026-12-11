from pathlib import Path
import subprocess

base_dir = Path(__file__).resolve().parent
repo_url = "https://github.com"

# Удаляем временные скрипты сборки перед пушем, чтобы в репо были только чистые файлы
for temp_name in ["build_readme.py", "make_preview.py"]:
    temp_file = base_dir / temp_name
    if temp_file.exists():
        temp_file.unlink()

print("Файлы для публикации:", [f.name for f in base_dir.iterdir()])

commands = [
    ["git", "init"],
    ["git", "branch", "-M", "main"],
    ["git", "add", "."],
    ["git", "commit", "-m", "Release Zero-Leak WB/Ozon Unit Economics Demo V10"],
    ["git", "remote", "add", "origin", repo_url],
    ["git", "push", "-u", "origin", "main"],
]

for cmd in commands:
    print(">>>", " ".join(cmd))
    subprocess.run(cmd, cwd=base_dir, check=False)
