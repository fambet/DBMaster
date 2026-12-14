DELETE MeetingIscritti.*,
MeetingIscritti.IdLocalità,
MeetingAtleti.CodSocietà
FROM
  MeetingAtleti
  INNER JOIN MeetingIscritti ON MeetingAtleti.CodiceAtleta = MeetingIscritti.CodiceAtleta
WHERE
  (
    (
      (MeetingIscritti.IdLocalità) = [Forms]![ImpostaLocalitàMeeting]![CercaLocalità]
    )
    AND (
      (MeetingAtleti.CodSocietà) = [Forms]![ImportaIscrizioni]![CodSocietà]
    )
  );
