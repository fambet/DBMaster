UPDATE
  MeetingAtleti
SET
  MeetingAtleti.CodiceAtleta = StrConv([CodiceAtleta], 1),
  MeetingAtleti.Atleta = StrConv([Atleta], 3),
  MeetingAtleti.Sesso = StrConv([Sesso], 1),
  MeetingAtleti.Cognome = StrConv([Cognome], 1),
  MeetingAtleti.Nome = StrConv([Nome], 1),
  MeetingAtleti.CodSocietà = StrConv([CodSocietà], 1),
  MeetingAtleti.CodiceRegione = StrConv([CodiceRegione], 1);
