INSERT INTO MeetingIscritti (CodiceAtleta, IdLocalità, OnLine)
SELECT
  MeetingAtleti.CodiceAtleta,
  [Forms]![ImpostaLocalitàMeeting]![CercaLocalità] AS IdLocalità,
  IscrittiAtletiTemp.Online
FROM
  IscrittiAtletiTemp
  INNER JOIN MeetingAtleti ON (
    IscrittiAtletiTemp.Atleta = MeetingAtleti.Atleta
  )
  AND (
    IscrittiAtletiTemp.Sesso = MeetingAtleti.Sesso
  )
  AND (
    IscrittiAtletiTemp.Anno = MeetingAtleti.AnnoNascita
  )
  AND (
    MeetingAtleti.CodSocietà = IscrittiAtletiTemp.CodSocietà
  );
