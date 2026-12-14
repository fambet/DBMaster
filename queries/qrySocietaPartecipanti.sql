SELECT DISTINCT
  Società.CodSocietà
FROM
  (
    Società
    INNER JOIN MeetingAtleti ON Società.CodSocietà = MeetingAtleti.CodSocietà
  )
  INNER JOIN MeetingIscritti ON MeetingAtleti.CodiceAtleta = MeetingIscritti.CodiceAtleta
WHERE
  (
    (
      (MeetingIscritti.IdLocalità) = [forms]![LocalitàDati]![IdLocalità]
    )
  );
