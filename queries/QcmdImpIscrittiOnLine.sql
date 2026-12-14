INSERT INTO MeetingIscritti (CodiceAtleta, IdLocalità, OnLine)
SELECT
  MeetingAtleti.CodiceAtleta,
  [Forms]![ImpostaLocalitàMeeting]![CercaLocalità] AS IdLocalità,
  IscrittiAtletiTemp.Online
FROM
  MeetingAtleti
  INNER JOIN IscrittiAtletiTemp ON MeetingAtleti.CodiceAtleta = IscrittiAtletiTemp.CodiceAtleta;
