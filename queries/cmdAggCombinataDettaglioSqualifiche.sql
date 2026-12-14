UPDATE
  CombinataPenalitaSqualifiche
  INNER JOIN CombinataDettaglio ON (
    CombinataPenalitaSqualifiche.IdGaraLocalità = CombinataDettaglio.IdGaraLocalità
  )
  AND (
    CombinataPenalitaSqualifiche.Categoria = CombinataDettaglio.Categoria
  )
SET
  CombinataDettaglio.OreG = [CombinataPenalitaSqualifiche]![OreG],
  CombinataDettaglio.MinG = [CombinataPenalitaSqualifiche]![MinG],
  CombinataDettaglio.SecG = [CombinataPenalitaSqualifiche]![SecG],
  CombinataDettaglio.CentG = [CombinataPenalitaSqualifiche]![CentG],
  CombinataDettaglio.TempoGara = [CombinataPenalitaSqualifiche]![TempoGara]
WHERE
  (
    (
      (CombinataDettaglio.EsitoGara) = 3
    )
  );
