#!/usr/bin/env python3
from pathlib import Path
import extract_msg

IN_DIR = Path("in")
OUT_DIR = Path("out")

def main():
    OUT_DIR.mkdir(parents=True, exist_ok=True)
    msg_files = list(IN_DIR.glob("*.msg"))
    
    if not msg_files:
        print(f"Nema .msg datoteka u {IN_DIR}/")
        return

    count = 0
    for msg_path in msg_files:
        try:
            # Otvaramo msg datoteku
            with extract_msg.openMsg(str(msg_path)) as msg:
                for att in msg.attachments:
                    filename = att.longFilename or att.shortFilename
                    
                    # Provjeri je li zip
                    if filename and filename.lower().endswith(".pdf"):
                        dst = OUT_DIR / filename
                        
                        # Sprječavanje prepisivanja ako isti zip postoji
                        counter = 1
                        while dst.exists():
                            dst = OUT_DIR / f"{dst.stem}_{counter}{dst.suffix}"
                            counter += 1
                            
                        # Spremi privitak
                        with open(dst, "wb") as f:
                            f.write(att.data)
                            
                        print(f"Izvučeno: {filename} -> {dst.name} (iz {msg_path.name})")
                        count += 1
                        
        except Exception as e:
            print(f"Greška pri čitanju {msg_path.name}: {e}")

    print(f"\nGotovo! Ukupno izvučenih PDF datoteka: {count}")

if __name__ == "__main__":
    main()