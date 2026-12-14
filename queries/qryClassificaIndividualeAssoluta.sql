SELECT
  ClassificaIndividuale.PiazzamentoAss,
  ClassificaIndividuale.Sesso,
  ClassificaIndividuale.Punti,
  ClassificaIndividuale.Ori
FROM
  ClassificaIndividuale
ORDER BY
  ClassificaIndividuale.Sesso,
  ClassificaIndividuale.Punti DESC,
  ClassificaIndividuale.Ori DESC;
