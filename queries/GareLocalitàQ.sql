SELECT DISTINCTROW
  GareLocalità.IdGaraLocalità,
  GareLocalità.Sesso
FROM
  GareLocalità
WHERE
  (
    (
      (GareLocalità.IdLocalità) = [LocalitàImp]
    )
  );
