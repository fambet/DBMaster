INSERT INTO LimitePuntiPerformance (Punteggio)
SELECT TOP 1
  qryPrestazioneLimiteTutte.Punteggio
FROM
  qryPrestazioneLimiteTutte
ORDER BY
  qryPrestazioneLimiteTutte.Punteggio;
