SELECT DISTINCTROW
  Staffette.IdGaraLocalità,
  Staffette.Registrazione,
  [MeetingAtleti]![Atleta] AS Atleta1Txt,
  MeetingAtleti_1!Atleta AS Atleta2Txt,
  MeetingAtleti_2!Atleta AS Atleta3Txt,
  MeetingAtleti_3!Atleta AS Atleta4Txt,
  MeetingAtleti.AnnoNascita AS AnnoNascita1,
  MeetingAtleti_1.AnnoNascita AS AnnoNascita2,
  MeetingAtleti_2.AnnoNascita AS AnnoNascita3,
  MeetingAtleti_3.AnnoNascita AS AnnoNascita4
FROM
  MeetingAtleti AS MeetingAtleti_3
  INNER JOIN (
    MeetingAtleti AS MeetingAtleti_2
    INNER JOIN (
      MeetingAtleti AS MeetingAtleti_1
      INNER JOIN (
        MeetingAtleti
        INNER JOIN Staffette ON MeetingAtleti.CodiceAtleta = Staffette.CodiceAtleta1
      ) ON MeetingAtleti_1.CodiceAtleta = Staffette.CodiceAtleta2
    ) ON MeetingAtleti_2.CodiceAtleta = Staffette.CodiceAtleta3
  ) ON MeetingAtleti_3.CodiceAtleta = Staffette.CodiceAtleta4;
