INSERT INTO TempiRecordEsp (
  IdRecord, IdLocalità, Cat, Gara, Sesso,
  Atleta, Societa, TempoRecord, AnnoRif,
  DataRif, Localita, Vasca
)
SELECT DISTINCT
  MeetingIscrizioni.IdRecord,
  MeetingIscrizioni.IdLocalità,
  Categorie.Categoria AS Cat,
  GareLocalità.IdGara AS Gara,
  GareLocalità.Sesso,
  MeetingAtleti.Atleta,
  Società.Società,
  MeetingIscrizioni.TempoGara,
  DLookUp("Stagione", "Stagione") AS AnnoRif,
  LocalitàTurni.DataI,
  Località.Località,
  GareLocalità.IdVasca AS Vasca
FROM
  Società
  INNER JOIN (
    (
      Località
      INNER JOIN LocalitàTurni ON Località.IdLocalità = LocalitàTurni.IdLocalità
    )
    INNER JOIN (
      GareLocalità
      INNER JOIN (
        (
          MeetingIscrizioni
          INNER JOIN MeetingAtleti ON MeetingIscrizioni.CodiceAtleta = MeetingAtleti.CodiceAtleta
        )
        INNER JOIN Categorie ON (
          MeetingAtleti.TipoAtleta = Categorie.TipoAtleta
        )
        AND (
          MeetingAtleti.Sesso = Categorie.Sesso
        )
        AND (
          MeetingAtleti.AnnoNascita = Categorie.AnnoNascita
        )
      ) ON GareLocalità.IdGaraLocalità = MeetingIscrizioni.IdGaraLocalità
    ) ON (
      LocalitàTurni.IdLocalità = GareLocalità.IdLocalità
    )
    AND (
      LocalitàTurni.Turno = GareLocalità.Turno
    )
  ) ON Società.CodSocietà = MeetingAtleti.CodSocietà
WHERE
  (
    (
      (MeetingIscrizioni.Primato) = 4
    )
  );
