SELECT
  Staffette.CodiceAtleta1,
  Staffette.CodiceAtleta2,
  Staffette.CodiceAtleta3,
  Staffette.CodiceAtleta4,
  Staffette.CategoriaStaffetta,
  MeetingAtleti.AnnoNascita AS AnnoNascita1,
  MeetingAtleti_1.AnnoNascita AS AnnoNascità2,
  MeetingAtleti_2.AnnoNascita AS AnnoNascita3,
  MeetingAtleti_3.AnnoNascita AS AnnoNascita4
FROM
  (
    (
      (
        Staffette
        INNER JOIN MeetingAtleti ON Staffette.CodiceAtleta1 = MeetingAtleti.CodiceAtleta
      )
      INNER JOIN MeetingAtleti AS MeetingAtleti_1 ON Staffette.CodiceAtleta2 = MeetingAtleti_1.CodiceAtleta
    )
    INNER JOIN MeetingAtleti AS MeetingAtleti_2 ON Staffette.CodiceAtleta3 = MeetingAtleti_2.CodiceAtleta
  )
  INNER JOIN MeetingAtleti AS MeetingAtleti_3 ON Staffette.CodiceAtleta4 = MeetingAtleti_3.CodiceAtleta
WHERE
  (
    (
      (Staffette.CodiceAtleta1) = [CodiceAtleta1Imp]
    )
    AND (
      (Staffette.IdGaraLocalità) = [forms]![ImpostaLocalitàmeeting]![CercaLocalità]
    )
  )
  OR (
    (
      (Staffette.CodiceAtleta2) = [CodiceAtleta2Imp]
    )
    AND (
      (Staffette.IdGaraLocalità) = [forms]![ImpostaLocalitàmeeting]![CercaLocalità]
    )
  )
  OR (
    (
      (Staffette.CodiceAtleta3) = [CodiceAtleta3Imp]
    )
    AND (
      (Staffette.IdGaraLocalità) = [forms]![ImpostaLocalitàmeeting]![CercaLocalità]
    )
  )
  OR (
    (
      (Staffette.CodiceAtleta4) = [CodiceAtleta4Imp]
    )
    AND (
      (Staffette.IdGaraLocalità) = [forms]![ImpostaLocalitàmeeting]![CercaLocalità]
    )
  );
