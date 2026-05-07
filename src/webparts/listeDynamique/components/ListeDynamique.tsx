import * as React from "react";
// import styles from "./ListeDynamique.module.scss";
import { IListeDynamiqueProps } from "./IListeDynamiqueProps";
import { useEffect, useState } from "react";
import { SPHttpClient, SPHttpClientResponse } from "@microsoft/sp-http";

// Définition de l'interface pour les éléments de la liste
interface Itache {
  Id: number;
  Title: string;
}

// Composant principal
const ListeDynamique: React.FC<IListeDynamiqueProps> = ({context, listName, siteUrl}) => {
  // États pour stocker les éléments de la liste et l'état de chargement
  const [items, setItems] = useState<Itache[]>([]);
  const [loading, setLoading] = useState<boolean>(true);

// Effet pour récupérer les éléments de la liste lors du montage du composant
  useEffect(() => {
    // Fonction asynchrone pour récupérer les tâches depuis la liste SharePoint
    const fetchTaches = async (): Promise<void> => {
      // Résolution de l'URL du site à utiliser pour l'appel API
      const resolvedUrl  = siteUrl || context.pageContext.web.absoluteUrl;

     // Construction de l'URL de l'API REST pour récupérer les éléments de la liste

      const endpoint = `${resolvedUrl }/_api/web/lists/getbytitle('${encodeURIComponent(listName)}')/items?$select=ID,Title`;
      try {
        // Appel à l'API REST de SharePoint pour récupérer les éléments de la liste
        const response: SPHttpClientResponse = await context.spHttpClient.get(
          endpoint,
          SPHttpClient.configurations.v1
        );
        // Vérification de la réponse HTTP
        if (!response.ok) 
          // Si la réponse n'est pas OK, on lance une erreur avec le statut HTTP
          throw new Error(`Erreur HTTP ${response.status}`);
        // Conversion de la réponse en JSON pour extraire les données
        const data = await response.json();
        // Mise à jour de l'état avec les éléments récupérés
        setItems(data.value);
        //
      } catch (error) {
        // En cas d'erreur, on affiche un message d'erreur dans la console
        console.error('Erreur :', error);

      } finally {
        // Quel que soit le résultat de l'appel API, on met à jour l'état de chargement pour indiquer que le chargement est terminé
        setLoading(false);
      }
    };
    // Appel de la fonction pour récupérer les tâches
    void fetchTaches();
    // L'effet dépend du contexte, donc il se déclenchera à chaque fois que le contexte change
  }, [context]);

  // Rendu du composant
  return (
    <div>
      <h1>Liste des tâches</h1>
      {/* Affichage du message de chargement */}
      {loading ? (
        <p>Chargement...</p>

      ) : items.length > 0 ? (
        <ul>
          {/* Affichage de la liste des tâches sous forme de liste non ordonnée */  }

          {items.map(item => (
           <li key={item.Id}>{item.Title}</li>
          ))}
        </ul>
      ) : (
        <p>Aucune tâche trouvée.</p>
      )}
    </div>
  );
 

}

export default ListeDynamique;