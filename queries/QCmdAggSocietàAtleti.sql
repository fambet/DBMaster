UPDATE
  IscrittiAtletiTemp
  INNER JOIN MeetingAtleti ON IscrittiAtletiTemp.CodiceAtleta = MeetingAtleti.CodiceAtleta
SET
  MeetingAtleti.CodSocietà = [IscrittiAtletiTemp]![CodSocietà]
WHERE
  (
    (
      (MeetingAtleti.CodSocietà) = [Forms]![Parametri]![Fittizio]
    )
  );
