UPDATE
  IscrittiAtletiTemp
  INNER JOIN MeetingIscritti ON IscrittiAtletiTemp.CodiceAtleta = MeetingIscritti.CodiceAtleta
SET
  MeetingIscritti.OnLine = -1;
