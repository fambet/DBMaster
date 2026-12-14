INSERT INTO MeetingAtleti (
  CodiceAtleta, Atleta, Cognome, Nome,
  CodiceRegione, Sesso, AnnoNascita,
  CodSocietà, TipoAtleta, CodFiscale
)
SELECT
  "Y" & [Id] AS CodAtleta,
  IscrittiAtletiTemp.Atleta,
  IscrittiAtletiTemp.Cognome,
  IscrittiAtletiTemp.Nome,
  IscrittiAtletiTemp.CodiceRegione,
  IscrittiAtletiTemp.Sesso,
  IscrittiAtletiTemp.Anno,
  IscrittiAtletiTemp.CodSocietà,
  IIf(
    [forms]![ImportaIscrizioni]![ImportaAgonisti],
    "A", "M"
  ) AS TipoAtleta,
  IscrittiAtletiTemp.CodFiscale
FROM
  IscrittiAtletiTemp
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
WHERE
  (
    (
      (
        IscrittiAtletiTemp.CodiceAtleta
      ) Is Null
      Or (
        IscrittiAtletiTemp.CodiceAtleta
      ) Like "X*"
      Or (
        IscrittiAtletiTemp.CodiceAtleta
      ) = ""
      Or (
        IscrittiAtletiTemp.CodiceAtleta
      ) Like "?*"
    )
    AND (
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
  );
