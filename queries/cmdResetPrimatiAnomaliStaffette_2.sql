UPDATE
  MeetingStaffette
SET
  MeetingStaffette.Primato = 0
WHERE
  (
    (
      (MeetingStaffette.Primato) > 0
    )
    AND (
      (MeetingStaffette.TipoAtleta) = "m"
    )
    AND (
      (
        Format([CategoriaStaffetta], "000")
      ) < IIf(
        [Forms]![Inizio]![Comitato] = "Fin",
        '119', '000'
      )
    )
  );
