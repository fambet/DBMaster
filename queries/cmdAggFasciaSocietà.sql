UPDATE
  AtletiSocietàCoppaToscana
  INNER JOIN Società ON AtletiSocietàCoppaToscana.CodSocietà = Società.CodSocietà
SET
  Società.IdFascia = [FasciaImp]
WHERE
  (
    (
      (
        AtletiSocietàCoppaToscana.Atleti
      ) <= [AtletiImp]
    )
  );
