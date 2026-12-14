SELECT DISTINCT
  GareLocalità.Turno,
  Distanze.Staffetta,
  GareLocalità.GaraNum,
  IIf(
    [Sesso] = "Z"
    And [staffetta], [Descrizione] & " (mista)",
    [Descrizione]
  ) AS GaraTxt,
  Distanze.Descrizione,
  GareLocalità.IdGara,
  [DescEng] & " - (" & [Descrizione] & ")" AS GaraTxtEng
FROM
  Distanze
  INNER JOIN GareLocalità ON Distanze.IdGara = GareLocalità.IdGara
WHERE
  (
    (
      (GareLocalità.IdLocalità) = [Forms]![ImpostaLocalitàMeeting]![CercaLocalità]
    )
  );
