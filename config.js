// AAP žurnalo nustatymai. Užpildykite pagal savo Microsoft 365 aplinką (žr. README.md).
// Šios reikšmės nėra slaptos: Client ID ir Tenant ID gali matyti bet kas, kas atidaro puslapį.
window.AAP_CONFIG = {
  // Entra ID programėlės „Application (client) ID“
  clientId: "00000000-0000-0000-0000-000000000000",
  // Entra ID „Directory (tenant) ID“
  tenantId: "00000000-0000-0000-0000-000000000000",

  // SharePoint svetainė, kurioje yra sąrašai.
  // Pvz. jei svetainės adresas https://imone.sharepoint.com/sites/Sandelis :
  siteHostname: "imone.sharepoint.com",
  sitePath: "/sites/Sandelis",

  // Sąrašų pavadinimai SharePoint'e
  lists: {
    darbuotojai: "Darbuotojai",
    aap: "AAP",
    isdavimai: "Isdavimai",
  },
};
