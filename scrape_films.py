import requests
import pandas as pd
import time

# Cette fonction récupère les films d'une année spécifique
def recuperer_films(annee):
    # L'adresse du site web
    url = "https://www.scrapethissite.com/pages/ajax-javascript/"
    
    # On envoie l'année qu'on veut chercher
    parametres = {
        "ajax": "true", 
        "year": str(annee)
    }
    
    # On se présente comme un navigateur normal
    en_tetes = {
        "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36"
    }
    
    # On fait la requête au site
    reponse = requests.get(url, params=parametres, headers=en_tetes)
    
    # Si ça a marché (code 200 = succès)
    if reponse.status_code == 200:
        try:
            # On transforme la réponse en format JSON (liste de films)
            return reponse.json()
        except:
            print(f"Problème avec les données de {annee}")
            return []
    else:
        print(f"Erreur {reponse.status_code} pour {annee}")
        return []

# Programme principal
def main():
    print("Début du scraping des films...\n")
    
    # On définit les années à chercher (le site a seulement 2010-2015)
    annee_debut = 2010
    annee_fin = 2015
    
    # Liste vide pour stocker tous les films
    tous_les_films = []
    
    # On parcourt chaque année
    for annee in range(annee_debut, annee_fin + 1):
        print(f"Année {annee}...", end=" ")
        
        # On récupère les films de cette année
        films = recuperer_films(annee)
        
        if films:
            # On ajoute l'année à chaque film
            for film in films:
                film["year"] = annee
            
            # On ajoute ces films à notre grande liste
            tous_les_films.extend(films)
            print(f"{len(films)} film(s) trouvé(s)")
        else:
            print("Aucun film")
        
        # Petite pause pour être poli avec le serveur
        time.sleep(0.5)
    
    # À la fin, on crée le fichier Excel
    if tous_les_films:
        print(f"\nCréation du fichier Excel...")
        df = pd.DataFrame(tous_les_films)
        df.to_excel("films_all_years.xlsx", index=False)
        print(f"Terminé ! {len(tous_les_films)} films sauvegardés dans 'films_all_years.xlsx'")
    else:
        print("\nAucun film récupéré")

# Point d'entrée du programme
if __name__ == "__main__":
    main()
