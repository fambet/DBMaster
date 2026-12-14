SELECT DISTINCTROW
  Categorie.Categoria,
  MeetingAtleti.Sesso,
  MeetingIscrizioni.TempoGara,
  MeetingIscrizioni.PiazzamentoVeterani,
  GareLocalità.IdGaraLocalità
FROM
  GareLocalità
  INNER JOIN (
    Categorie
    INNER JOIN (
      MeetingAtleti
      INNER JOIN (
        Località
        INNER JOIN MeetingIscrizioni ON Località.IdLocalità = MeetingIscrizioni.IdLocalità
      ) ON MeetingAtleti.CodiceAtleta = MeetingIscrizioni.CodiceAtleta
    ) ON (
      Categorie.AnnoNascita = MeetingAtleti.AnnoNascita
    )
    AND (
      Categorie.TipoAtleta = MeetingAtleti.TipoAtleta
    )
    AND (
      Categorie.Sesso = MeetingAtleti.Sesso
    )
  ) ON GareLocalità.IdGaraLocalità = MeetingIscrizioni.IdGaraLocalità
WHERE
  (
    (
      (GareLocalità.IdGaraLocalità) = [Forms]![RisultatiConRegistrazione]![IdGaraLocalità]
    )
    AND (
      (MeetingIscrizioni.EsitoGara) = 1
    )
    AND (
      (MeetingAtleti.Veterano) = Yes
    )
  )
ORDER BY
  GareLocalità.GaraNum,
  MeetingAtleti.Sesso,
  Categorie.Categoria,
  MeetingIscrizioni.TempoGara;
