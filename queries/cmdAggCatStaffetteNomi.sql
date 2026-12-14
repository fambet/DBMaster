UPDATE
  (
    (
      (
        StaffetteNomi
        INNER JOIN MeetingAtleti ON StaffetteNomi.CodiceAtleta1 = MeetingAtleti.CodiceAtleta
      )
      INNER JOIN MeetingAtleti AS MeetingAtleti_1 ON StaffetteNomi.CodiceAtleta2 = MeetingAtleti_1.CodiceAtleta
    )
    INNER JOIN MeetingAtleti AS MeetingAtleti_2 ON StaffetteNomi.CodiceAtleta3 = MeetingAtleti_2.CodiceAtleta
  )
  INNER JOIN MeetingAtleti AS MeetingAtleti_3 ON StaffetteNomi.CodiceAtleta4 = MeetingAtleti_3.CodiceAtleta
SET
  StaffetteNomi.Categoria = CatStaffettaIscrizioni(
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
      (StaffetteNomi.CodiceAtleta1) <> "000000"
    )
    AND (
      (StaffetteNomi.CodiceAtleta2) <> "000000"
    )
    AND (
      (StaffetteNomi.CodiceAtleta3) <> "000000"
    )
    AND (
      (StaffetteNomi.CodiceAtleta4) <> "000000"
    )
  );
