INSERT INTO StaffettaVirtualePuntiTabTempM (
  TipoAtleta, PuntiTab, CodSocietà,
  Sesso, CodiceAtleta, Categoria, IdGara,
  IdGaraLocalità, Tempo, DescRiga
)
SELECT
  Categorie.TipoAtleta,
  MeetingIscrizioni.PuntiTab,
  Società.CodSocietà,
  MeetingAtleti.Sesso,
  MeetingIscrizioni.CodiceAtleta,
  DescCategorie.DescCategoria2 AS Categoria,
  GareLocalità.IdGara,
  MeetingIscrizioni.IdGaraLocalità,
  Format([MinG], "00")& "." & Format([SecG], "00")& "." & Format([CentG], "00") AS Tempo,
  [MeetingAtleti]![Cognome] & " (" & [DescCategorie]![DescCategoria2] & ") " & [GareLocalità]![IdGara] & " " & Format(
    [MeetingIscrizioni]![PuntiTab],
    "0"
  ) AS DescRiga
FROM
  Società
  INNER JOIN (
    DescCategorie
    INNER JOIN (
      GareLocalità
      INNER JOIN (
        (
          (
            MeetingIscrizioni
            INNER JOIN MeetingAtleti ON MeetingIscrizioni.CodiceAtleta = MeetingAtleti.CodiceAtleta
          )
          INNER JOIN Categorie ON (
            MeetingAtleti.Sesso = Categorie.Sesso
          )
          AND (
            MeetingAtleti.AnnoNascita = Categorie.AnnoNascita
          )
          AND (
            MeetingAtleti.TipoAtleta = Categorie.TipoAtleta
          )
        )
        LEFT JOIN StaffettaVirtualePuntiTab ON MeetingAtleti.CodiceAtleta = StaffettaVirtualePuntiTab.CodiceAtleta
      ) ON GareLocalità.IdgaraLocalità = MeetingIscrizioni.IdGaraLocalità
    ) ON DescCategorie.Categoria = Categorie.Categoria
  ) ON Società.CodSocietà = MeetingAtleti.CodSocietà
WHERE
  (
    (
      (Categorie.TipoAtleta) = "M"
    )
    AND (
      (MeetingIscrizioni.IdLocalità) = [forms]![LocalitàDati]![IdLocalità]
    )
    AND (
      (MeetingIscrizioni.EsitoGara) = 1
    )
    AND (
      (
        StaffettaVirtualePuntiTab.CodiceAtleta
      ) Is Null
    )
  )
ORDER BY
  MeetingIscrizioni.PuntiTab DESC;
