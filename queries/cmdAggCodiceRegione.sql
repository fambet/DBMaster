UPDATE
  IscrittiAtletiTemp
SET
  IscrittiAtletiTemp.CodiceRegione = Left([CodiceAtleta], 3)
WHERE
  (
    (
      (
        IscrittiAtletiTemp.CodiceAtleta
      ) Not Like "x*"
      And (
        IscrittiAtletiTemp.CodiceAtleta
      ) Not Like "y*"
      And (
        IscrittiAtletiTemp.CodiceAtleta
      ) Is Not Null
    )
  );
