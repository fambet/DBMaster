UPDATE
  GareLocalità
SET
  GareLocalità.Stampato = Yes
WHERE
  (
    (
      (GareLocalità.IdGaraLocalità) = [GaraImp]
    )
  );
