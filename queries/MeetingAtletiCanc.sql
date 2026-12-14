DELETE DISTINCTROW MeetingAtleti.*,
MeetingAtleti.CodiceFin
FROM
  MeetingAtleti
WHERE
  (
    (
      MeetingAtleti.CodiceFin = [CodiceFinImp]
    )
  );
