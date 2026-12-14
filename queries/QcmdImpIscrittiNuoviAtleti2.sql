INSERT INTO MeetingAtleti (
  CodiceAtleta, Atleta, Cognome, Nome,
  CodiceRegione, Sesso, AnnoNascita,
  DataNascita, CodSocietà, TipoAtleta,
  CodFiscale
)
SELECT
  IscrittiAtletiTemp.CodiceAtleta,
  IscrittiAtletiTemp.Atleta,
  IscrittiAtletiTemp.Cognome,
  IscrittiAtletiTemp.Nome,
  IscrittiAtletiTemp.CodiceRegione,
  Format(
    [IscrittiAtletiTemp]![Sesso], ">"
  ) AS Sesso,
  IscrittiAtletiTemp.Anno,
  IscrittiAtletiTemp.DataNascita,
  IscrittiAtletiTemp.CodSocietà,
  IIf(
    [forms]![ImportaIscrizioni]![ImportaAgonisti],
    "A", "M"
  ) AS TipoAtleta,
  IscrittiAtletiTemp.CodFiscale
FROM
  IscrittiAtletiTemp
  LEFT JOIN MeetingAtleti ON IscrittiAtletiTemp.CodiceAtleta = MeetingAtleti.CodiceAtleta
WHERE
  (
    (
      Not (
        IscrittiAtletiTemp.CodiceAtleta
      ) Is Null
      And (
        IscrittiAtletiTemp.CodiceAtleta
      ) Not Like "X*"
      And (
        IscrittiAtletiTemp.CodiceAtleta
      ) <> ""
      And (
        IscrittiAtletiTemp.CodiceAtleta
      ) Not Like "?*"
    )
    AND (
      (MeetingAtleti.CodiceAtleta) Is Null
    )
  );
