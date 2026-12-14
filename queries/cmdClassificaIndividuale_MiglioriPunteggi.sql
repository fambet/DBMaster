INSERT INTO ClassificaIndividuale_MiglioriPunteggi (NumGara)
SELECT
  ClassificaIndividualeFiltro.*,
  [ImpNumGara] AS NumGara
FROM
  ClassificaIndividualeFiltro;
