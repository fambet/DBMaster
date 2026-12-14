SELECT DISTINCT
  MeetingAtleti.CodiceAtleta,
  MeetingAtleti.Atleta
FROM
  MeetingAtleti
WHERE
  (
    (
      (MeetingAtleti.CodSocietà) = IIf(
        [Forms]![StaffetteIscrizioni]![Valida],
        [Forms]![StaffetteIscrizioni]![CodSocietàTxt],
        [CodSocietà]
      )
    )
    AND (
      (MeetingAtleti.Sesso) = IIf(
        [Forms]![StaffetteIscrizioni]![SessoTxt] = "Z"
        Or [Forms]![StaffetteIscrizioni]![Valida] = 0,
        [MeetingAtleti]![Sesso], [Forms]![StaffetteIscrizioni]![SessoTxt]
      )
    )
  )
ORDER BY
  MeetingAtleti.Atleta;
