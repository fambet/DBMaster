UPDATE
  GareLocalità
SET
  GareLocalità.Stampato = No
WHERE
  (
    (
      (GareLocalità.IdGaraLocalità) = [GaraImp]
    )
  );
