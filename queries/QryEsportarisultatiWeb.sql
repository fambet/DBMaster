SELECT
  "<a id=""" & [IdLink] & """></a>" AS IdLinkHtml,
  qryStampaRisultatiWeb.*,
  "Turno " & [IndiceGare]![Turno] & " --- " & [IndiceGare]![DataTurno] AS DescTurno,
  Format([indiceGare]![Turno], "00")& "-" & Format([IndiceGare]![GaraNum], "00")& "-" & [IndiceGare]![Gara] & "-" & [IndiceGare]![Sesso] & ".txt" AS NomeFileWeb
FROM
  IndiceGare
  INNER JOIN (
    DescCategorie
    INNER JOIN qryStampaRisultatiWeb ON DescCategorie.Categoria = qryStampaRisultatiWeb.Categoria
  ) ON (
    IndiceGare.IdGaraLocalità = qryStampaRisultatiWeb.IdGaraLocalità
  )
  AND (
    IndiceGare.Sesso = qryStampaRisultatiWeb.Sesso
  )
ORDER BY
  qryStampaRisultatiWeb.Turno,
  IndiceGare.GaraNum,
  IIf(
    [qryStampaRisultatiWeb]![Staffetta] = 0,
    [qryStampaRisultatiweb]![sesso],
    1
  ),
  DescCategorie.Ordinamento,
  qryStampaRisultatiWeb.EsitoGara,
  qryStampaRisultatiWeb.TempoGaraTxt,
  qryStampaRisultatiWeb.Piazzamento,
  qryStampaRisultatiWeb.AtletaTxt;
