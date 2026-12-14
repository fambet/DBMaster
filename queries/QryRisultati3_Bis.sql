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
  Società
  INNER JOIN (
    MeetingAtleti
    INNER JOIN (
      Località
      INNER JOIN MeetingIscritti ON Località.IdLocalità = MeetingIscritti.IdLocalità
    ) ON MeetingAtleti.CodiceAtleta = MeetingIscritti.CodiceAtleta
  ) ON Società.CodSocietà = MeetingAtleti.CodSocietà
WHERE
  (
    (
      (MeetingIscritti.IdLocalità) = [Forms]![ImpostaLocalitàMeeting]![CercaLocalità]
    )
  );
