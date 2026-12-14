INSERT INTO TempiRecordEsp (
  IdRecord, IdLocalità, Cat, Gara, Sesso,
  Atleta, Societa, TempoRecord, AnnoRif,
  Localita, DataRif, Vasca
)
SELECT DISTINCT
  Staffette.IdRecord,
  GareLocalità.IdLocalità,
  Staffette.CategoriaStaffetta AS Cat,
  GareLocalità.IdGara AS Gara,
  GareLocalità.Sesso,
  [MeetingAtleti]![Atleta] & "-" & [MeetingAtleti_1]![Atleta] & "-" & [MeetingAtleti_2]![Atleta] & "-" & [MeetingAtleti_3]![Atleta] AS Atleta,
  Format([Società]![Società], ">") AS Società,
  Staffette.TempoStaffetta AS TempoRecord,
  DLookUp("Stagione", "Stagione") AS AnnoRif,
  Località.Località,
  LocalitàTurni.DataI,
  GareLocalità.IdVasca AS Vasca
FROM
  Società
  INNER JOIN (
    MeetingAtleti
    INNER JOIN (
      (
        Località
        INNER JOIN LocalitàTurni ON Località.IdLocalità = LocalitàTurni.IdLocalità
      )
      INNER JOIN (
        GareLocalità
        INNER JOIN (
          (
            (
              Staffette
              INNER JOIN MeetingAtleti AS MeetingAtleti_1 ON Staffette.CodiceAtleta2 = MeetingAtleti_1.CodiceAtleta
            )
            INNER JOIN MeetingAtleti AS MeetingAtleti_2 ON Staffette.CodiceAtleta3 = MeetingAtleti_2.CodiceAtleta
          )
          INNER JOIN MeetingAtleti AS MeetingAtleti_3 ON Staffette.CodiceAtleta4 = MeetingAtleti_3.CodiceAtleta
        ) ON GareLocalità.IdGaraLocalità = Staffette.IdGaraLocalità
      ) ON (
        LocalitàTurni.IdLocalità = GareLocalità.IdLocalità
      )
      AND (
        LocalitàTurni.Turno = GareLocalità.Turno
      )
    ) ON MeetingAtleti.CodiceAtleta = Staffette.CodiceAtleta1
  ) ON Società.CodSocietà = Staffette.CodSocietà
WHERE
  (
    (
      (Staffette.Primato) = 4
    )
  );
