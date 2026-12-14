UPDATE
  GareLocalità
  INNER JOIN Staffette ON GareLocalità.IdGaraLocalità = Staffette.IdGaraLocalità
SET
  Staffette.Esportabile = True
WHERE
  (
    (
      (GareLocalità.IdLocalità) = [forms]![LocalitàDati]![Idlocalità]
    )
    AND (
      (Staffette.CodiceAtleta1) <> "000000"
    )
    AND (
      (Staffette.CodiceAtleta2) <> "000000"
    )
    AND (
      (Staffette.CodiceAtleta3) <> "000000"
    )
    AND (
      (Staffette.CodiceAtleta4) <> "000000"
    )
    AND (
      (Staffette.Valida) = True
    )
  );
