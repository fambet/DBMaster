SELECT
  ClassificaSocietà.TipoAtleti AS Tipo,
  Società.Società,
  Sum([Punteggio] + [base]) AS Punti,
  Sum(ClassificaSocietà.Oro) AS Ori,
  Sum(ClassificaSocietà.Argento) AS Arg,
  Sum(ClassificaSocietà.Bronzo) AS Bro
FROM
  ClassificaSocietà
  INNER JOIN Società ON ClassificaSocietà.CodSocietà = Società.CodSocietà
WHERE
  (
    (
      (ClassificaSocietà.IdLocalità) = [Forms]![LocalitàDati]![IdLocalità]
    )
  )
GROUP BY
  ClassificaSocietà.TipoAtleti,
  Società.Società
HAVING
  (
    (
      (ClassificaSocietà.TipoAtleti) = "A"
    )
  );
