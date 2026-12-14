DELETE EsportazioneCsv.*,
EsportazioneCsv.Tipo_risultato,
EsportazioneCsv.Tempo_risultato,
EsportazioneCsv.Status,
EsportazioneCsv.Staffetta
FROM
  EsportazioneCsv
WHERE
  (
    (
      (EsportazioneCsv.Tipo_risultato) = "P"
    )
    AND (
      (
        EsportazioneCsv.Tempo_risultato
      ) = "000000"
    )
    AND (
      (EsportazioneCsv.Staffetta) = True
    )
  );
