INSERT INTO StoricoLocalità (
  Località, Descrizione, Mare, DataManifestazione
)
SELECT
  [Località].[Località],
  [Località].[Descrizione],
  [Località].[Mare],
  [Località].[DataManifestazione]
FROM
  Località
WHERE
  (
    (
      ([Località].[IdLocalità]) = [Forms]![TrasferisciDatiSuStorico]![Località]
    )
  );
