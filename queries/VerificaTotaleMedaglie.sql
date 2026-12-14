SELECT DISTINCTROW
  VerificaMedagliereQ.DescLocalità,
  VerificaMedagliereQ.IdgaraLocalità,
  VerificaMedagliereQ.Turno,
  VerificaMedagliereQ.GaraNum,
  VerificaMedagliereQ.DescGara,
  VerificaMedagliereQ.Desc,
  Sum(VerificaMedagliereQ.Oro) AS [Medaglie Oro],
  Sum(VerificaMedagliereQ.Argento) AS [Medaglie Argento],
  Sum(VerificaMedagliereQ.Bronzo) AS [Medaglie Bronzo]
FROM
  VerificaMedagliereQ
GROUP BY
  VerificaMedagliereQ.DescLocalità,
  VerificaMedagliereQ.IdgaraLocalità,
  VerificaMedagliereQ.Turno,
  VerificaMedagliereQ.GaraNum,
  VerificaMedagliereQ.DescGara,
  VerificaMedagliereQ.Desc;
