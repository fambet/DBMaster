UPDATE
  ClassificaSocietà
SET
  ClassificaSocietà.IdFascia = 0
WHERE
  (
    (
      (
        [ClassificaSocietà].[IdLocalità]
      ) = [forms]![ImpostaLocalitàMeeting]![CercaLocalità]
    )
  );
