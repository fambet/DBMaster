INSERT INTO CoefficientiStaffette (
  IdgaraLocalità, IdGara, Categoria,
  Sesso, Numero, Coefficiente, Coefficiente2
)
SELECT
  GareLocalità.IdGaraLocalità,
  GareLocalità.IdGara,
  Staffette.CategoriaStaffetta,
  GareLocalità.Sesso,
  Count(Staffette.Registrazione) AS Numero,
  Int(
    [Numero] / [Forms]![LocalitàDati]![DivisoreCoefficiente]
  ) * [Forms]![LocalitàDati]![ValoreCoefficiente] + 1 AS Coefficiente,
  Int(
    [Numero] / IIf(
      [Forms]![LocalitàDati]![DivisoreCoefficiente2] = 0,
      100, [Forms]![LocalitàDati]![DivisoreCoefficiente2]
    )
  ) * [Forms]![LocalitàDati]![ValoreCoefficiente2] + 1 AS Coefficiente2
FROM
  GareLocalità
  INNER JOIN Staffette ON GareLocalità.IdGaraLocalità = Staffette.IdGaraLocalità
WHERE
  (
    (
      (GareLocalità.IdLocalità) = [forms]![impostalocalitàMeeting]![CercaLocalità]
    )
    AND (
      (Staffette.EsitoGara) <> 2
    )
    AND (
      (Staffette.Valida) = True
    )
  )
GROUP BY
  GareLocalità.IdGaraLocalità,
  GareLocalità.IdGara,
  Staffette.CategoriaStaffetta,
  GareLocalità.Sesso;
