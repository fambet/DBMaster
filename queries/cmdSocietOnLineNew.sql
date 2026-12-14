INSERT INTO Società (
  CodSocietà, Società, DescRicevuta,
  Regione
)
SELECT
  qrySocietaOnLineNew.CodSocietà,
  qrySocietaOnLineNew.Società,
  qrySocietaOnLineNew.Società,
  Left(
    [qrySocietaOnLineNew]![CodSocietà],
    3
  ) AS Regione
FROM
  qrySocietaOnLineNew
  LEFT JOIN Società ON qrySocietaOnLineNew.CodSocietà = Società.CodSocietà
WHERE
  (
    (
      (Società.CodSocietà) Is Null
    )
  );
