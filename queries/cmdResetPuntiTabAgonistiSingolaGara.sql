UPDATE
  (
    MeetingIscrizioni
    INNER JOIN MeetingAtleti ON MeetingIscrizioni.CodiceAtleta = MeetingAtleti.CodiceAtleta
  )
  INNER JOIN StampaRisultati ON MeetingIscrizioni.IdGaraLocalità = StampaRisultati.IdGaraLocalità
SET
  MeetingIscrizioni.PuntiTab = 0
WHERE
  (
    (
      (MeetingAtleti.TipoAtleta) = "A"
    )
    AND (
      (MeetingIscrizioni.IdLocalità) = [forms]![ImpostaLocalitàMeeting]![CercaLocalità]
    )
  );
