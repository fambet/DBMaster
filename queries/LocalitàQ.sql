SELECT DISTINCTROW
  Località.NComunicato,
  Località.Comitato,
  Località.Intervallo,
  Località.Organizzazione,
  Località.AbilitaOre,
  Località.IdLocalità,
  Località.GestioneRecord,
  Località.ClassificaVeterani,
  Località.PunteggioFasce
FROM
  Località
WHERE
  (
    (
      (Località.IdLocalità) = [LocalitàImp]
    )
  );
