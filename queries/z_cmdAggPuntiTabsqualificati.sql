UPDATE
  MeetingIscrizioni
SET
  MeetingIscrizioni.Punteggio = 0,
  MeetingIscrizioni.PuntiTab = 0
WHERE
  (
    (
      (MeetingIscrizioni.EsitoGara) = 3
    )
  );
