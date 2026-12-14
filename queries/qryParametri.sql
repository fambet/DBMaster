SELECT
  Parametri.*
FROM
  Parametri
WHERE
  (
    (
      ([Parametri].[Comitato]) = [Forms]![Inizio]![Comitato]
    )
  );
