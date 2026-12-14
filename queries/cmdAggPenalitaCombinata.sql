UPDATE
  CombinataDettaglio
  INNER JOIN DefCombinata ON (
    CombinataDettaglio.IdLocalità = DefCombinata.IdLocalità
  )
  AND (
    CombinataDettaglio.IdCombinata = DefCombinata.IdCombinata
  )
SET
  CombinataDettaglio.TempoGara = [DefCombinata]![Penalita],
  CombinataDettaglio.MinG = Int([DefCombinata]![Penalita] / 60),
  CombinataDettaglio.SecG = Int([DefCombinata]![Penalita] Mod 60),
  CombinataDettaglio.CentG = Format(
    (
      [DefCombinata]![Penalita] - Int([DefCombinata]![Penalita])
    ) * 100,
    "00"
  )
WHERE
  (
    (
      (CombinataDettaglio.TempoGara) = 0
      Or (CombinataDettaglio.TempoGara) Is Null
    )
  );
