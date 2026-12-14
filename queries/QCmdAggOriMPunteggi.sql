UPDATE
  MiglioriPunteggi
  INNER JOIN MiglioriPunteggiOri ON [MiglioriPunteggi].[CodiceAtleta] = [MiglioriPunteggiOri].[CodiceAtleta]
SET
  MiglioriPunteggi.Ori = [MiglioriPunteggiOri]![Ori];
