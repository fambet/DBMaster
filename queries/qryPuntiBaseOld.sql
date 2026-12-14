SELECT
  Società.CodSocietà,
  Società.Società,
  PuntiBaseSocietà.PuntiBase,
  PuntiBaseSocietà.Oro,
  PuntiBaseSocietà.Arg,
  PuntiBaseSocietà.Bro,
  PuntiBaseSocietà.NumRisultati
FROM
  PuntiBaseSocietà
  INNER JOIN Società ON PuntiBaseSocietà.CodiceSocietà = Società.CodSocietà
WHERE
  (
    (
      (PuntiBaseSocietà.IdLocalità) = [Forms]![LocalitàDati]![IdLocalità]
    )
  );
