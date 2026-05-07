// Importation des modules nécessaires
import { WebPartContext } from "@microsoft/sp-webpart-base";

// Définition de l'interface des propriétés du composant
export interface IListeDynamiqueProps {
  context: WebPartContext;
  listName: string;
  siteUrl: string;
}
