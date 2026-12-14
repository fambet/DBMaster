SELECT DISTINCTROW
  Località.Località,
  Località.Descrizione AS DescLocalità,
  Località.IdVasca,
  Vasca.Vasca,
  Società.CodSocietà,
  Società.Società,
  0 AS Piazzamento,
  Sum(MeetingIscrizioni.Punteggio) AS Punteggio INTO ClassificaSocietà
FROM
  (
    Società
    INNER JOIN (
      MeetingAtleti
      INNER JOIN (
        Vasca
        INNER JOIN (
          Località
          INNER JOIN MeetingIscrizioni ON Località.IdLocalità = MeetingIscrizioni.IdLocalità
        ) ON Vasca.IdVasca = Località.IdVasca
      ) ON MeetingAtleti.CodiceAtleta = MeetingIscrizioni.CodiceAtleta
    ) ON Società.CodSocietà = MeetingAtleti.CodSocietà
  )
  INNER JOIN GareLocalità ON Località.IdLocalità = GareLocalità.IdLocalità
WHERE
  (
    (
      (GareLocalità.GaraNum) <= [Forms]![ImpostaLocalitàMeeting]![GaraNum]
    )
    AND (
      (MeetingIscrizioni.IdLocalità) = [Forms]![ImpostaLocalitàmeeting]![CercaLocalità]
    )
    AND (
      (MeetingIscrizioni.EsitoGara) = 1
    )
  )
GROUP BY
  Località.Località,
  Località.Descrizione,
  Località.IdVasca,
  Vasca.Vasca,
  Società.CodSocietà,
  Società.Società,
  0
ORDER BY
  Sum(MeetingIscrizioni.Punteggio) DESC;
