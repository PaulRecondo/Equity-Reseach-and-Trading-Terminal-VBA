# Inclusion des configurations Windows standard
!include <win32.mak>

# --- VARIABLES ---
PROJ = exe.exe
SAV_DIR = saves

# NMAKE ne gère pas $(wildcard *.c). 
# Il faut lister les fichiers objets manuellement ici.
# Remplace 'main.obj' et 'autre.obj' par les noms de tes fichiers .c (mais avec l'extension .obj)
OBJS = mainTP.obj fonctionsTP.obj 

# --- CIBLES PRINCIPALES ---

all: $(PROJ)

# Règle d'inférence : Comment transformer un .c en .obj
# Équivalent du .c.o sous Linux
.c.obj:
    $(cc) $(cdebug) $(cflags) $(cvars) $*.c

# Linkage de l'exécutable
# $** remplace $^ (toutes les dépendances, donc tous les .obj)
$(PROJ): $(OBJS)
    $(link) $(ldebug) $(conflags) -out:$(PROJ) $** $(conlibs)

# --- UTILITAIRES ---

# Cible pour nettoyer. 
# Note : '-' devant une commande signifie "ignorer l'erreur si le fichier n'existe pas"
clean: save
    -del *.obj *.pdb *.ilk *.res $(PROJ)
    -rmdir /S /Q latex html DoxyFile

# Création du dossier de sauvegarde et copie
save: 
    if not exist $(SAV_DIR) mkdir $(SAV_DIR)
    copy *.c $(SAV_DIR)
    copy *.h $(SAV_DIR)

# Documentation Doxygen
doxy:
    doxygen -g DoxyFile 
    doxygen DoxyFile

# Ouvrir la doc (start permet de lancer le programme par défaut, ici firefox si spécifié)
docHtml: doxy
    start firefox html\index.html

# Aide
help:
    @echo -----------------------------------------------------------
    @echo CIBLES GENERALES:
    @echo   all       - Compile le projet
    @echo   clean     - Sauvegarde les sources et nettoie les fichiers generes
    @echo   doxy      - Genere la documentation
    @echo   docHtml   - Genere la doc et l'ouvre dans le navigateur
    @echo   help      - Affiche ce message
    @echo -----------------------------------------------------------