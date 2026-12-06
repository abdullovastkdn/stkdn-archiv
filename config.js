/* Nastavenia portálu Archív STKDN.
   clientId a tenantId sa doplnia po registrácii aplikácie v Microsoft Entra
   (entra.microsoft.com → Registrácie aplikácií). Kým je clientId prázdne,
   stránka beží v režime UKÁŽKA s vymyslenými údajmi. Nie sú tu žiadne heslá. */
window.CONFIG = {
  clientId: "94ed2dfe-60a5-4619-877f-6127a0c4eaa4",                                // ID aplikácie (klienta) z Entra
  tenantId: "e54e8105-65ea-43de-b7f2-9f782a0ec817",                                // ID adresára (nájomníka) z Entra, alebo "stkdn.sk"
  siteHost: "stkdn.sharepoint.com",
  sitePath: "/sites/ArchivSTKDN",
  libraries: ["Archív", "Dôverné"],              // knižnice zobrazené v portáli (v tomto poradí)
  scopes: ["User.Read", "Sites.ReadWrite.All"]   // čítanie, nahrávanie a podpisy; oprávnenia určuje SharePoint
};
