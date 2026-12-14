UPDATE
  IscrittiAtletiTemp
SET
  IscrittiAtletiTemp.CodiceRegione = Left(
    IscrittiAtletiTemp.CodiceAtleta,
    3
  )
WHERE
  Len(
    IscrittiAtletiTemp.CodiceAtleta
  ) = 9
  AND IsNumeric(
    Right(
      IscrittiAtletiTemp.CodiceAtleta,
      6
    )
  )
  AND UCase([Forms]![Inizio]![Comitato]) = "FIN"
  AND Nz(
    IscrittiAtletiTemp.CodiceRegione,
    ""
  ) = ""
  AND Left(
    IscrittiAtletiTemp.CodiceAtleta,
    3
  ) IN (
    SELECT
      Regioni.Codice
    FROM
      Regioni
  );
