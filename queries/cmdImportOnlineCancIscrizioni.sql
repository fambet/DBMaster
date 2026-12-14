DELETE MeetingIscrizioni.*,
MeetingIscrizioni.IdLocalità,
MeetingIscrizioni.OnLine,
MeetingIscrizioni.EsitoGara
FROM
  MeetingIscrizioni
WHERE
  (
    (
      (MeetingIscrizioni.IdLocalità) = [forms]![ImpostalocalitàMeeting]![CercaLocalità]
    )
    AND (
      (MeetingIscrizioni.OnLine) = True
    )
    AND (
      (MeetingIscrizioni.EsitoGara) = 2
    )
  );
