SELECT
  CombinataDettaglio.IdLocalità,
  CombinataDettaglio.CodiceAtleta,
  CombinataDettaglio.IdCombinata,
  CombinataDettaglio.IdGara,
  [IdGara] & " " & Format([MinG], "00")& "." & Format([SecG], "00")& "." & Format([CentG], "00") AS ValoreGara
FROM
  CombinataDettaglio
WHERE
  (
    (
      (CombinataDettaglio.IdCombinata) > 0
    )
  );
