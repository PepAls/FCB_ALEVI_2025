import os
import time
import subprocess
import datetime
from actualitzar_web import build_html, EXCEL_FILE

def publicar_a_github():
    print(f"\n[{datetime.datetime.now().strftime('%H:%M:%S')}] Actualitzant pàgina web des de '{EXCEL_FILE}'...")
    try:
        build_html()
        # Comprovem si hi ha un repositori git configurat
        if os.path.exists('.git'):
            subprocess.run(['git', 'add', 'index.html', 'Torneig_FCB_Directe.html', 'torneig_data.json'], check=False)
            res = subprocess.run(['git', 'commit', '-m', f"Actualitzacio resultats {datetime.datetime.now().strftime('%H:%M:%S')}"], capture_output=True, text=True)
            if 'nothing to commit' not in res.stdout and 'nothing to commit' not in res.stderr:
                print("Pujant nous resultats a GitHub Pages...")
                push_res = subprocess.run(['git', 'push'], capture_output=True, text=True)
                if push_res.returncode == 0:
                    print("✅ Resultats publicats a Internet correctament!")
                else:
                    print("⚠️ Avís en pujar a GitHub:", push_res.stderr.strip())
            else:
                print("ℹ️ La web local s'ha actualitzat (sense canvis nous per pujar a GitHub).")
        else:
            print("ℹ️ Web actualitzada en local ('index.html'). Quan connectem el repositori de GitHub, es pujarà sola a internet!")
    except PermissionError:
        print("⏳ L'Excel s'està desant... reintentant en 1 segon.")
    except Exception as e:
        print("❌ Error:", e)

def vigilar_excel():
    print("==========================================================")
    print(" 🔵🔴 VIGILANT AUTOMÀTIC DEL TORNEIG FCB HANDBOL ALEVÍ")
    print("==========================================================")
    print(f" Monitoritzant el fitxer: {EXCEL_FILE}")
    print(" -> Deixa aquesta finestra oberta.")
    print(" -> Cada vegada que facis 'Guardar' (Ctrl+G) a l'Excel,")
    print("    la web s'actualitzarà i es publicarà SOLA!")
    print("==========================================================\n")

    publicar_a_github()
    last_mtime = os.path.getmtime(EXCEL_FILE) if os.path.exists(EXCEL_FILE) else 0

    while True:
        try:
            time.sleep(2)
            if os.path.exists(EXCEL_FILE):
                mtime = os.path.getmtime(EXCEL_FILE)
                if mtime != last_mtime:
                    time.sleep(0.8)  # Esperem que Excel acabi d'escriure el fitxer
                    last_mtime = os.path.getmtime(EXCEL_FILE)
                    publicar_a_github()
        except KeyboardInterrupt:
            print("\nAturant el vigilant...")
            break

if __name__ == '__main__':
    vigilar_excel()

