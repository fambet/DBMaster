SELECT DISTINCTROW
  Località.IdLocalità,
  Località.Località,
  Località.Descrizione,
  Località.IdVasca,
  Vasca.Vasca,
  Località.Organizzazione,
  [Località] & "_" & Format([DataInizio], "dd_mm_yy") AS LocalitàTxt,
  QryDataILocalità.DataInizio
FROM
  Vasca
  INNER JOIN (
    Località
    LEFT JOIN QryDataILocalità ON Località.IdLocalità = QryDataILocalità.IdLocalità
  ) ON Vasca.IdVasca = Località.IdVasca
ORDER BY
  Località.Località;
