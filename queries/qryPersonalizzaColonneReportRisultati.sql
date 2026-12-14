SELECT
  SceltaTipoPunteggio.DescTipoPunteggio AS Scelta_Punteggio,
  SceltaTipoPunteggio.DescColonnaReport AS Descriz_Colonna,
  SceltaTipoPunteggio.DescColonnaReportEN AS Descriz_Colonna_Inglese
FROM
  SceltaTipoPunteggio
ORDER BY
  SceltaTipoPunteggio.IdPunteggio;
