SELECT DISTINCTROW
  MeetingAtleti.CodiceAtleta,
  MeetingAtleti.Atleta,
  Società.Società,
  Località.Descrizione AS DescLocalità
FROM
  (
    Società
    INNER JOIN Regioni ON Società.Regione = Regioni.Codice
  )
  INNER JOIN (
    (
      MeetingAtleti
      INNER JOIN MeetingIscrizioni ON MeetingAtleti.CodiceAtleta = MeetingIscrizioni.CodiceAtleta
    )
    INNER JOIN Località ON MeetingIscrizioni.IdLocalità = Località.IdLocalità
  ) ON Società.CodSocietà = MeetingAtleti.CodSocietà
WHERE
  (
    (
      (MeetingAtleti.CodiceAtleta) Like "*x*"
    )
    AND (
      (MeetingIscrizioni.IdLocalità) = [forms]![ImpostaLocalitàmeeting]![CercaLocalità]
    )
    AND (
      (Regioni.Straniera) = False
    )
  )
ORDER BY
  Società.Società,
  MeetingAtleti.Atleta;
