INSERT INTO LimitePuntiPerformance (Punteggio)
SELECT DISTINCT TOP 1
  RisultatiSocietaAppoggio.Punteggio
FROM
  RisultatiSocietaAppoggio
ORDER BY
  RisultatiSocietaAppoggio.Punteggio;
