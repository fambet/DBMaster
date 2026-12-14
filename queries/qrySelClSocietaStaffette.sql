INSERT INTO ClassificaSocietaTempFiltro (
  IdLocalità, CodSocietà, CodiceAtleta,
  IdGara, IdGaraLocalità, Punteggio,
  IdFascia, Piazzamento, Turno, Categoria,
  Sesso, Registrazione
)
SELECT
  MeetingStaffette.IdLocalità,
  MeetingStaffette.CodSocietà,
  MeetingStaffette.CodSocietà AS CodiceAtleta,
  MeetingStaffette.IdGara,
  MeetingStaffette.IdGaraLocalità,
  MeetingStaffette.Punteggio,
  Società.IdFascia,
  MeetingStaffette.Piazzamento,
  MeetingStaffette.Turno,
  MeetingStaffette.CategoriaStaffetta,
  MeetingStaffette.Sesso,
  MeetingStaffette.Registrazione
FROM
  (
    Società
    INNER JOIN MeetingStaffette ON Società.CodSocietà = MeetingStaffette.CodSocietà
  )
  LEFT JOIN ClassificaSocietaTemp ON MeetingStaffette.Registrazione = ClassificaSocietaTemp.Registrazione
WHERE
  (
    (
      (MeetingStaffette.Punteggio) > 0
    )
    AND (
      (MeetingStaffette.Turno) <= [turnoImp]
    )
    AND (
      (MeetingStaffette.Sesso) = IIf(
        [SessoImp] = "Z", [MeetingStaffette]![Sesso],
        [SessoImp]
      )
    )
    AND (
      (MeetingStaffette.EsitoGara) = 1
    )
    AND (
      (
        ClassificaSocietaTemp.Registrazione
      ) Is Null
    )
  )
ORDER BY
  MeetingStaffette.Punteggio DESC;
