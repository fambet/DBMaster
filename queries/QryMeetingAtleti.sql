SELECT
  MeetingAtleti.*,
  DescCategorie.Categoria,
  Società.Società,
  IIf(
    [Società]![CodFiscale] <> "", [Società]![Società] & " - " & [Società]![CodFiscale],
    [Società]![Società]
  ) AS SocietaCodFiscale,
  Società.CodFiscale AS CodFiscaleSoc,
  Società.Regione,
  DescCategorie.DescCategoria,
  Società.Regione AS CodiceRegSocietà
FROM
  DescCategorie
  INNER JOIN (
    Società
    INNER JOIN (
      Categorie
      INNER JOIN MeetingAtleti ON (
        Categorie.AnnoNascita = MeetingAtleti.AnnoNascita
      )
      AND (
        MeetingAtleti.Sesso = Categorie.Sesso
      )
      AND (
        MeetingAtleti.TipoAtleta = Categorie.TipoAtleta
      )
    ) ON Società.CodSocietà = MeetingAtleti.CodSocietà
  ) ON DescCategorie.Categoria = Categorie.Categoria
WHERE
  (
    (
      (MeetingAtleti.CodiceAtleta) <> DLookUp("CodiceFittizio", "DimCodici")
    )
  )
ORDER BY
  MeetingAtleti.Atleta;
