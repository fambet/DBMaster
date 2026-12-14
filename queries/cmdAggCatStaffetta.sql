UPDATE
  MeetingAtleti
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
  ) ON MeetingAtleti.CodiceAtleta = Staffette.CodiceAtleta1
SET
  Staffette.CategoriaStaffetta = CatStaffettaIscrizioni(
    [MeetingAtleti]![AnnoNascita], [MeetingAtleti_1]![AnnoNascita],
    [MeetingAtleti_2]![AnnoNascita],
    [MeetingAtleti_3]![AnnoNascita],
    [MeetingAtleti]![Sesso], [MeetingAtleti_1]![Sesso],
    [MeetingAtleti_2]![Sesso], [MeetingAtleti_3]![Sesso],
    [MeetingAtleti]![TipoAtleta]
  )
WHERE
  (
    (
      (GareLocalità.IdLocalità) = [forms]![Localitàdati]![IdLocalità]
    )
    AND (
      (Staffette.CodiceAtleta1) <> "000000"
    )
    AND (
      (Staffette.CodiceAtleta2) <> "000000"
    )
    AND (
      (Staffette.CodiceAtleta3) <> "000000"
    )
    AND (
      (Staffette.CodiceAtleta4) <> "000000"
    )
  );
