# gen_hashes.py (compatible con versiones nuevas 0.3.x–0.4.x)
import getpass
import streamlit_authenticator as stauth  # pip install streamlit-authenticator bcrypt

def main():
    print("Generador de hashes BCRYPT (API nueva)")
    usuarios, claves = [], []
    while True:
        u = input("Nombre de usuario (o ENTER para terminar): ").strip()
        if not u:
            break
        p = getpass.getpass(f"Clave para {u}: ")
        usuarios.append(u)
        claves.append(p)

    if not claves:
        print("No se ingresaron usuarios.")
        return

    # <-- Cambia ESTA línea: usa la API nueva -->
    try:
        # v0.3.3+ documenta métodos de clase:
        hashed = stauth.Hasher.hash_list(claves)       # ✅
    except AttributeError:
        # fallback si tu build expone .utilities.hasher
        from streamlit_authenticator.utilities.hasher import Hasher
        hashed = Hasher.hash_list(claves)              # ✅

    print("\n=== HASHES GENERADOS ===")
    for u, h in zip(usuarios, hashed):
        print(f"{u}: {h}")

if __name__ == "__main__":
    main()
