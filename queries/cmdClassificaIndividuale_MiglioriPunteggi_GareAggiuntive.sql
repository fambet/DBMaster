INSERT INTO ClassificaIndividuale_MiglioriPunteggi_Finale (NumGara)
SELECT
  ClassificaIndividualeFiltro.*,
  [ImpNumGara] AS NumGara
FROM
  ClassificaIndividualeFiltro;
