SELECT DISTINCT
  QryRisultati.DescLocalità,
  QryRisultati.Società,
  IIf(
    [AtletiMaschiTot]![NumAtleti] Is Not Null,
    [AtletiMaschiTot]![NumAtleti],
    0
  ) AS IscrittiUTxt,
  IIf(
    [AtletiFemmineTot]![NumAtleti] Is Not Null,
    [AtletiFemmineTot]![NumAtleti],
    0
  ) AS IscrittidTxt,
  IIf(
    [PresentiU] Is Not Null, [PresentiU],
    0
  ) AS PresentiUTxt,
  IIf(
    [PresentiD] Is Not Null, [PresentiD],
    0
  ) AS PresentiDtxt,
  Nz([StaffetteEffettuate], 0) AS StaffettePresenti,
  Nz(
    [StaffetteIscritte!StaffetteIscritte],
    0
  ) AS StaffetteIscritte,
  QryRisultati.Vasca,
  QryRisultati.IdLocalità
FROM
  (
    (
      (
        (
          (
            QryRisultati
            LEFT JOIN PresentiDonnePerSocietà ON QryRisultati.CodSocietà = PresentiDonnePerSocietà.CodSocietà
          )
          LEFT JOIN PresentiUominiPerSocietà ON QryRisultati.CodSocietà = PresentiUominiPerSocietà.CodSocietà
        )
        LEFT JOIN AtletiFemmineTot ON QryRisultati.CodSocietà = AtletiFemmineTot.CodSocietà
      )
      LEFT JOIN AtletiMaschiTot ON QryRisultati.CodSocietà = AtletiMaschiTot.CodSocietà
    )
    LEFT JOIN StaffettePresenti ON QryRisultati.CodSocietà = StaffettePresenti.CodSocietà
  )
  LEFT JOIN StaffetteIscritte ON QryRisultati.CodSocietà = StaffetteIscritte.CodSocietà;
