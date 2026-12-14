UPDATE
  ClassificaSocietà
  INNER JOIN MedaglieClassificaSocieta ON (
    ClassificaSocietà.CodSocietà = MedaglieClassificaSocieta.CodSocietà
  )
  AND (
    ClassificaSocietà.IdLocalità = MedaglieClassificaSocieta.IdLocalità
  )
SET
  ClassificaSocietà.Oro = [MedaglieClassificaSocieta]![Oro],
  ClassificaSocietà.Argento = [MedaglieClassificaSocieta]![Argento],
  ClassificaSocietà.Bronzo = [MedaglieClassificaSocieta]![Bronzo];
