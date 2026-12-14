UPDATE
  ClassificaStagionale
SET
  ClassificaStagionale.PunteggioBonus = Round(
    [Punteggio] * [ClassificaStagionale]![MaggiorazionePercentoBonus] / 100,
    2
  ),
  ClassificaStagionale.Punteggio = [ClassificaStagionale]![Punteggio] + [ClassificaStagionale]![PunteggioBonus]
WHERE
  (
    (
      (ClassificaStagionale.NumProve) >= [ClassificaStagionale]![ProveBonus]
    )
  );
