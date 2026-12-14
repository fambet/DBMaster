INSERT INTO Società (
  CodSocietà, CodProgrSocietà, Società,
  DescRicevuta
)
SELECT
  ImportOnlineNew.CodiceSocieta,
  ImportOnlineNew.CodiceSocieta,
  ImportOnlineNew.Societa,
  ImportOnlineNew.Societa
FROM
  ImportOnlineNew
  LEFT JOIN Società ON ImportOnlineNew.CodiceSocieta = Società.CodSocietà
WHERE
  (
    (
      (Società.CodSocietà) Is Null
    )
  );
