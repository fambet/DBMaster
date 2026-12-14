SELECT DISTINCT
  PresentiPerSocietà.CodSocietà,
  Count(
    PresentiPerSocietà.CodiceAtleta
  ) AS PresentiD INTO PresentiDonnePerSocietà
FROM
  PresentiPerSocietà
WHERE
  (
    (
      (PresentiPerSocietà.Sesso) = "F"
    )
  )
GROUP BY
  PresentiPerSocietà.CodSocietà;
