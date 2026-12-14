UPDATE
  (
    (
      GareLocalità
      INNER JOIN PuntiFina ON (
        GareLocalità.IdVasca = PuntiFina.IdVasca
      )
      AND (
        GareLocalità.IdGara = PuntiFina.IdGara
      )
    )
    INNER JOIN MeetingIscrizioni ON GareLocalità.IdGaraLocalità = MeetingIscrizioni.IdGaraLocalità
  )
  INNER JOIN MeetingAtleti ON (
    MeetingIscrizioni.CodiceAtleta = MeetingAtleti.CodiceAtleta
  )
  AND (
    MeetingAtleti.Sesso = PuntiFina.Sesso
  )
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
