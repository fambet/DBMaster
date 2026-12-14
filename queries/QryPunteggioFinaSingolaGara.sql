UPDATE
  (
    (
      MeetingIscrizioni
      INNER JOIN MeetingAtleti ON (
        MeetingIscrizioni.CodiceAtleta = MeetingAtleti.CodiceAtleta
      )
      AND (
        GareLocalità.IdGaraLocalità = MeetingIscrizioni.IdGaraLocalità
      )
    )
    INNER JOIN (
      GareLocalità
      INNER JOIN PuntiFina ON (
        GareLocalità.IdVasca = PuntiFina.IdVasca
      )
      AND (
        GareLocalità.IdGara = PuntiFina.IdGara
      )
    ) ON MeetingAtleti.Sesso = PuntiFina.Sesso
  )
  INNER JOIN StampaRisultati ON GareLocalità.IdGaraLocalità = StampaRisultati.IdGaraLocalità
SET
  MeetingIscrizioni.PuntiTab = Int(
    1000 *(
      PuntiFina!TempoBase / MeetingIscrizioni!TempoGara
    )^ 3
  )
WHERE
  (
    (
      (GareLocalità.IdLocalità) = [Forms]![ImpostaLocalitàMeeting]![CercaLocalità]
    )
    AND (
      (MeetingIscrizioni.EsitoGara) = 1
    )
    AND (
      (MeetingAtleti.TipoAtleta) = "A"
    )
  );
