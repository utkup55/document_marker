# -*- coding: utf-8 -*-
import sys
import os
import glob

# Sistem cikti kodlamasini evrensel formata (utf-8) zorlar
if hasattr(sys.stdout, 'reconfigure'):
    sys.stdout.reconfigure(encoding='utf-8')

def find_file(doc_id, version=None):
    # Betigin calistigi klasoru ana arama dizini kabul eder
    search_dir = os.path.dirname(os.path.abspath(__file__))
    
    all_files = os.listdir(search_dir)
    matched_files = []
    
    # Klasordeki tum dosyalari tarayip ID ile baslayanlari bulur
    # Bu yapi sayesinde 8 hane siniri yoktur, doc_id kac haneliyse ona gore eslesme yapar
    for f in all_files:
        name, ext = os.path.splitext(f)
        if name == doc_id or name.startswith(f"{doc_id}-"):
            matched_files.append(os.path.join(search_dir, f))
            
    if not matched_files:
        print(f"ERROR: Sisteme kayitli '{doc_id}' ID'sine ait belge bulunamadi.")
        return

    if version:
        # Eger versiyon girilmisse sadece spesifik formati arar (Orn: 111-2)
        target_name = f"{doc_id}-{version}"
        found = [f for f in matched_files if os.path.splitext(os.path.basename(f))[0] == target_name]
        if found:
            print(found[0])
        else:
            print(f"ERROR: '{doc_id}' ID'li belgenin {version}. versiyonu sistemde yok.")
    else:
        # Versiyon girilmediginde en yuksek numarali versiyonu matematiksel olarak bulur
        highest_ver = -1
        latest_file = None
        
        for f in matched_files:
            basename = os.path.basename(f)
            name_without_ext = os.path.splitext(basename)[0]
            
            if name_without_ext == doc_id:
                # Eger dosya yalnizca ID'den olusuyorsa (versiyonsuz) yedek olarak tutar
                if highest_ver < 0:
                    highest_ver = 0
                    latest_file = f
            else:
                try:
                    # 111-2 formatindan '2' rakamini ceker
                    parts = name_without_ext.split('-')
                    v_num = int(parts[-1])
                    if v_num > highest_ver:
                        highest_ver = v_num
                        latest_file = f
                except ValueError:
                    continue
        
        if latest_file:
            print(latest_file)
        else:
            # Versiyon ayristirilamazsa guvenlik amaciyla bulunan ilk dosyayi firlatir
            print(matched_files[0])

if __name__ == "__main__":
    if len(sys.argv) < 2:
        print("ERROR: ID parametresi sisteme ulasmadi.")
        sys.exit(1)
        
    doc_id = sys.argv[1].strip()
    version = sys.argv[2].strip() if len(sys.argv) > 2 and sys.argv[2].strip() != "" else None
    
    find_file(doc_id, version)