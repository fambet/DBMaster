SELECT DISTINCT
  PresentiPerSocietà.CodSocietà,
  Count(
    PresentiPerSocietà.CodiceAtleta
  ) AS PresentiU INTO PresentiUominiPerSocietà
FROM
  PresentiPerSocietà
WHERE
  (
    (
      (PresentiPerSocietà.Sesso) = "M"
    )
  )
GROUP BY
  PresentiPerSocietà.CodSocietà;
