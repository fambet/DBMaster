SELECT DISTINCT
  MeetingIscritti.IdLocalità,
  Località.Descrizione AS DescLocalità,
  MeetingAtleti.CodSocietà,
  Società.Società,
  MeetingAtleti.CodiceAtleta,
  MeetingAtleti.Sesso,
  IIf(
    [MeetingAtleti]![TipoAtleta] = "A",
    "Agonisti", "Master"
  ) AS TipoAtleta
FROM
  (
    Società
    INNER JOIN (
      MeetingAtleti
      INNER JOIN (
        Località
        INNER JOIN MeetingIscritti ON Località.IdLocalità = MeetingIscritti.IdLocalità
      ) ON MeetingAtleti.CodiceAtleta = MeetingIscritti.CodiceAtleta
    ) ON Società.CodSocietà = MeetingAtleti.CodSocietà
  )
  INNER JOIN MeetingIscrizioni ON (
    MeetingIscritti.IdLocalità = MeetingIscrizioni.IdLocalità
  )
  AND (
    MeetingIscritti.CodiceAtleta = MeetingIscrizioni.CodiceAtleta
  )
WHERE
  (
    (
      (MeetingIscrizioni.EsitoGara) <> 2
    )
  )
GROUP BY
  MeetingIscritti.IdLocalità,
  Località.Descrizione,
  MeetingAtleti.CodSocietà,
  Società.Società,
  MeetingAtleti.CodiceAtleta,
  MeetingAtleti.Sesso,
  IIf(
    [MeetingAtleti]![TipoAtleta] = "A",
    "Agonisti", "Master"
  )
HAVING
  (
    (
      (MeetingIscritti.IdLocalità) = [Forms]![ImpostaLocalitàMeeting]![CercaLocalità]
    )
  );
