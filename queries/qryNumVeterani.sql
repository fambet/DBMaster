SELECT
  Count(MeetingIscritti.CodiceAtleta) AS NumVeterani
FROM
  MeetingAtleti
  INNER JOIN MeetingIscritti ON MeetingAtleti.CodiceAtleta = MeetingIscritti.CodiceAtleta
WHERE
  (
    (
      (MeetingIscritti.IdLocalità) = [forms]![ImpostaLocalitàMeeting]![CercaLocalità]
    )
    AND (
      (MeetingAtleti.Veterano) = True
    )
  );
