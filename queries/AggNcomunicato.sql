UPDATE DISTINCTROW
  Località
SET
  Località.NComunicato = [ComunicatoImp]
WHERE
  (
    (
      (Località.IdLocalità) = [IdLocalitàImp]
    )
  );
