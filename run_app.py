import os
import sys
import subprocess

def main():
    # Se estiver rodando com python.exe (janela de CMD visível), relança com pythonw.exe
    exe = sys.executable
    if exe.lower().endswith("python.exe") and not getattr(sys, "frozen", False):
        pythonw = exe[:-10] + "pythonw.exe"
        if os.path.exists(pythonw):
            script = os.path.abspath(__file__)
            subprocess.Popen([pythonw, script])
            sys.exit(0)

    # Garante que o diretório do script esteja no path
    base = getattr(sys, '_MEIPASS', os.path.dirname(os.path.abspath(__file__)))
    sys.path.insert(0, base)

    import relatorio_app
    app = relatorio_app.RelatorioApp()
    app.mainloop()

if __name__ == '__main__':
    main()
