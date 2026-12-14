UPDATE
  GareLocalità
  INNER JOIN Staffette ON GareLocalità.IdgaraLocalità = Staffette.IdGaraLocalità
SET
  Staffette.Esportabile = True
WHERE
  (
    (
      (GareLocalità.IdLocalità) = [forms]![LocalitàDati]![Idlocalità]
    )
  );
