UPDATE
  EsportazioneCsv
SET
  EsportazioneCsv.Codice_atleta = "",
  EsportazioneCsv.Cognome = "",
  EsportazioneCsv.Nome = ""
WHERE
  (
    (
      (EsportazioneCsv.Codice_atleta) Like "x*"
      Or (EsportazioneCsv.Codice_atleta) = "000000"
    )
    AND (
      (EsportazioneCsv.Staffetta) = True
    )
  );
