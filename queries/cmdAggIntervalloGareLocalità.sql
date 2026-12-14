UPDATE
  GareLocalità
  INNER JOIN Località ON GareLocalità.IdLocalità = Località.IdLocalità
SET
  GareLocalità.intervalloGara = [Località]![Intervallo]
WHERE
  (
    (
      (GareLocalità.IdLocalità) = [forms]![LocalitàDati]![IdLocalità]
    )
    AND (
      (GareLocalità.intervalloGara) Is Null
      Or (GareLocalità.intervalloGara) = 0
    )
  );
