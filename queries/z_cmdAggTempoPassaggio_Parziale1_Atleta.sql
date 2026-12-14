UPDATE
  GareLocalità
  INNER JOIN Passaggi ON GareLocalità.IdGaraLocalità = Passaggi.IdGaraLocalità
SET
  Passaggi.Parziale = Null
WHERE
  (
    (
      (Passaggi.NumPassaggio) = 1
    )
    AND (
      (GareLocalità.IdLocalità) = [forms]![LocalitàDati]![IdLocalità]
    )
  );
