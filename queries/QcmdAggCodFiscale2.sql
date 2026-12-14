UPDATE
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
    IscrittiAtletiTemp.CodSocietà = MeetingAtleti.CodSocietà
  )
SET
  MeetingAtleti.CodFiscale = [IscrittiAtletiTemp]![CodFiscale]
WHERE
  (
    (
      Not (IscrittiAtletiTemp.CodFiscale) Is Null
    )
  )
  OR (
    (
      (IscrittiAtletiTemp.CodFiscale) <> ""
    )
  );
