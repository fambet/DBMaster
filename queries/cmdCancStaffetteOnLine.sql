DELETE Staffette.*,
GareLocalità.IdLocalità,
Staffette.OnLine,
Staffette.EsitoGara
FROM
  GareLocalità
  INNER JOIN Staffette ON GareLocalità.IdGaraLocalità = Staffette.IdGaraLocalità
WHERE
  (
    (
      (GareLocalità.IdLocalità) = [forms]![LocalitàDati]![IdLocalità]
    )
    AND (
      (Staffette.OnLine) = True
    )
    AND (
      (Staffette.EsitoGara) > 1
    )
  );
