// AAP žurnalo nustatymai. Užpildykite pagal savo Microsoft 365 aplinką (žr. README.md).
// Šios reikšmės nėra slaptos: Client ID ir Tenant ID gali matyti bet kas, kas atidaro puslapį.
window.AAP_CONFIG = {
  // Entra ID programėlės „Application (client) ID“
  clientId: "d1cbc85d-a0c1-4196-b870-602301005073",
  // Entra ID „Directory (tenant) ID“
  tenantId: "f300c84f-87f0-4d9e-8284-1e36dbe06fbe",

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
