SELECT
  MeetingIscrizioni.CodiceAtleta,
  MeetingAtleti.Atleta,
  MeetingAtleti.Sesso,
  MeetingAtleti.AnnoNascita,
  MeetingAtleti.CodSocietà,
  MeetingIscrizioni.IdLocalità,
  MeetingIscrizioni.IdGaraLocalità,
  GareLocalità.IdGara,
  MeetingIscrizioni.Min,
  MeetingIscrizioni.Sec,
  MeetingIscrizioni.Cent,
  MeetingIscrizioni.TempoIscrizione,
  MeetingIscrizioni.Registrazione,
  MeetingIscrizioni.GaraValida,
  Località.ProgressivoGare,
  MeetingIscrizioni.SerieCrono AS Batteria,
  MeetingIscrizioni.IdGaraStoria,
  MeetingIscrizioni.OrdineTempoIscrizione,
  MeetingIscrizioni.FlagPunti,
  MeetingIscrizioni.OnLine,
  GareLocalità.Turno,
  GareLocalità.Livello,
  MeetingIscrizioni.GaraModificata,
  MeetingIscrizioni.GaraAssente,
  MeetingIscrizioni.PuntiJolly,
  [MeetingIscrizioni].[AssenzaOnLine]
FROM
  (
    MeetingAtleti
    INNER JOIN MeetingIscritti ON MeetingAtleti.CodiceAtleta = MeetingIscritti.CodiceAtleta
  )
  INNER JOIN (
    (
      Località
      INNER JOIN GareLocalità ON Località.IdLocalità = GareLocalità.IdLocalità
    )
    INNER JOIN MeetingIscrizioni ON GareLocalità.IdGaraLocalità = MeetingIscrizioni.IdGaraLocalità
  ) ON (
    MeetingIscritti.IdLocalità = MeetingIscrizioni.IdLocalità
  )
  AND (
    MeetingIscritti.CodiceAtleta = MeetingIscrizioni.CodiceAtleta
  )
WHERE
  (
    (
      (MeetingIscrizioni.IdLocalità) = [Forms]![ImpostaLocalitàMeeting]![CercaLocalità]
    )
  );
