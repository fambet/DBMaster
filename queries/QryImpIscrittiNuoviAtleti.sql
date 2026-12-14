SELECT
  IscrittiAtletiTemp.Atleta,
  IscrittiAtletiTemp.Sesso,
  IscrittiAtletiTemp.Anno,
  IscrittiAtletiTemp.CodSocietà,
  Società.Società
FROM
  (
    IscrittiAtletiTemp
    INNER JOIN Società ON IscrittiAtletiTemp.CodSocietà = Società.CodSocietà
  )
  LEFT JOIN MeetingAtleti ON (
    IscrittiAtletiTemp.CodSocietà = MeetingAtleti.CodSocietà
  )
  AND (
    IscrittiAtletiTemp.Anno = MeetingAtleti.AnnoNascita
  )
  AND (
    IscrittiAtletiTemp.Sesso = MeetingAtleti.Sesso
  )
  AND (
    IscrittiAtletiTemp.Atleta = MeetingAtleti.Atleta
  )
  AND (
    IscrittiAtletiTemp.CodiceAtleta = MeetingAtleti.CodiceAtleta
  )
WHERE
  (
    (
      (MeetingAtleti.Atleta) Is Null
    )
    AND (
      (MeetingAtleti.Sesso) Is Null
    )
    AND (
      (MeetingAtleti.AnnoNascita) Is Null
    )
    AND (
      (MeetingAtleti.CodSocietà) Is Null
    )
    AND (
      (MeetingAtleti.CodiceAtleta) Is Null
    )
    AND (
      (
        IscrittiAtletiTemp.CodiceAtleta
      ) Is Not Null
    )
  );
