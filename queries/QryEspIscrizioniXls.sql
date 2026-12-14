SELECT
  GareLocalità.Turno,
  GareLocalità.GaraNum,
  MeetingIscrizioni.SerieCrono,
  MeetingIscrizioni.Batteria,
  MeetingIscrizioni.Corsia,
  MeetingIscrizioni.OrdineTempoIscrizione AS Progressivo,
  GareLocalità.IdGara AS Gara,
  MeetingAtleti.CodiceAtleta,
  MeetingAtleti.Sesso,
  MeetingAtleti.Atleta,
  MeetingAtleti.AnnoNascita AS Anno,
  Categorie.Categoria AS Cat,
  Società.Società,
  Società.Regione,
  MeetingIscrizioni.TempoIscrizione AS Tempo,
  MeetingIscrizioni.Min,
  MeetingIscrizioni.Sec,
  MeetingIscrizioni.Cent
FROM
  GareLocalità
  INNER JOIN (
    Società
    INNER JOIN (
      (
        MeetingAtleti
        INNER JOIN MeetingIscrizioni ON MeetingAtleti.CodiceAtleta = MeetingIscrizioni.CodiceAtleta
      )
      INNER JOIN Categorie ON (
        MeetingAtleti.AnnoNascita = Categorie.AnnoNascita
      )
      AND (
        Categorie.TipoAtleta = MeetingAtleti.TipoAtleta
      )
      AND (
        Categorie.Sesso = MeetingAtleti.Sesso
      )
    ) ON Società.CodSocietà = MeetingAtleti.CodSocietà
  ) ON GareLocalità.IdGaraLocalità = MeetingIscrizioni.IdGaraLocalità
WHERE
  (
    (
      (GareLocalità.IdLocalità) = [Forms]![ImpostaLocalitàMeeting]![CercaLocalità]
    )
  )
ORDER BY
  GareLocalità.Turno,
  GareLocalità.GaraNum,
  MeetingIscrizioni.SerieCrono,
  MeetingIscrizioni.Batteria,
  MeetingIscrizioni.Corsia,
  MeetingIscrizioni.OrdineTempoIscrizione;
