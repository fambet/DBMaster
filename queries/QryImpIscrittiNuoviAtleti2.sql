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
      (
        IscrittiAtletiTemp.CodiceAtleta
      ) Is Null
    )
  )
GROUP BY
  IscrittiAtletiTemp.Atleta,
  IscrittiAtletiTemp.Sesso,
  IscrittiAtletiTemp.Anno,
  IscrittiAtletiTemp.CodSocietà,
  Società.Società;
