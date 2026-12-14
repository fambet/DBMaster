SELECT
  Ricevute.Idlocalità,
  Ricevute.CodSocietà,
  Max([Ricevute]![Pagato]) AS Pagato
FROM
  Ricevute
GROUP BY
  Ricevute.Idlocalità,
  Ricevute.CodSocietà;
