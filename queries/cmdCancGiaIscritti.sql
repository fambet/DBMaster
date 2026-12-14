DELETE MeetingIscritti.*,
MeetingIscritti.IdLocalità
FROM
  CodiciAtletiTemp
  INNER JOIN MeetingIscritti ON CodiciAtletiTemp.CodiceAtleta = MeetingIscritti.CodiceAtleta
WHERE
  (
    (
      (MeetingIscritti.IdLocalità) = [forms]![ImpostaLocalitàmeeting]![CercaLocalità]
    )
  );
