SELECT
  qryClassificheIndividuale_FiltroLocalitàDiverse_PP.CodiceAtleta
FROM
  qryClassificheIndividuale_FiltroLocalitàDiverse_PP
GROUP BY
  qryClassificheIndividuale_FiltroLocalitàDiverse_PP.CodiceAtleta
HAVING
  (
    (
      (
        Count(
          qryClassificheIndividuale_FiltroLocalitàDiverse_PP.IdLocalità
        )
      ) >= [Forms]![ClassificheStagionali]![NumGareObbligatorie]
    )
  )
ORDER BY
  Count(
    qryClassificheIndividuale_FiltroLocalitàDiverse_PP.IdLocalità
  ) DESC;
