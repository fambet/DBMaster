DELETE Passaggi.*,
MeetingIscrizioni.EsitoGara,
GareLocalità.IdLocalità
FROM
  GareLocalità
  INNER JOIN (
    MeetingIscrizioni
    INNER JOIN Passaggi ON (
      MeetingIscrizioni.IdGaraLocalità = Passaggi.IdGaraLocalità
    )
    AND (
      MeetingIscrizioni.CodiceAtleta = Passaggi.CodiceAtleta
    )
  ) ON GareLocalità.IdGaraLocalità = MeetingIscrizioni.IdGaraLocalità
WHERE
  (
    (
      (MeetingIscrizioni.EsitoGara) = 2
    )
    AND (
      (GareLocalità.IdLocalità) = [forms]![ImpostaLocalitàmeeting]![CercaLocalità]
    )
  );
