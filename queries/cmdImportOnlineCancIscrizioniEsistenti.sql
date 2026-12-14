DELETE MeetingIscrizioni.*,
MeetingIscrizioni.IdLocalità,
MeetingIscrizioni.OnLine,
MeetingIscrizioni.GaraModificata
FROM
  MeetingIscrizioni
  INNER JOIN CodiciAtletiTemp ON MeetingIscrizioni.CodiceAtleta = CodiciAtletiTemp.CodiceAtleta
WHERE
  (
    (
      (MeetingIscrizioni.IdLocalità) = [forms]![ImpostalocalitàMeeting]![CercaLocalità]
    )
    AND (
      (MeetingIscrizioni.OnLine) = True
    )
    AND (
      (
        MeetingIscrizioni.GaraModificata
      ) = False
    )
  );
