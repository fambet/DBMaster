INSERT INTO ClassificaSocietaTempFiltroMP (
  IdLocalità, CodSocietà, CodiceAtleta,
  IdGara, IdGaraLocalità, Punteggio,
  IdFascia, Piazzamento, Turno, Sesso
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
  MeetingStaffette.Sesso
FROM
  Società
  INNER JOIN (
    MeetingStaffette
    LEFT JOIN ClassificaSocietaTemp ON (
      MeetingStaffette.IdGara = ClassificaSocietaTemp.IdGara
    )
    AND (
      MeetingStaffette.CodSocietà = ClassificaSocietaTemp.CodiceAtleta
    )
    AND (
      MeetingStaffette.Sesso = ClassificaSocietaTemp.Sesso
    )
  ) ON Società.CodSocietà = MeetingStaffette.CodSocietà
WHERE
  (
    (
      (MeetingStaffette.Punteggio) > 0
    )
    AND (
      (MeetingStaffette.Turno) <= [turnoImp]
    )
    AND (
      (MeetingStaffette.EsitoGara) = 1
    )
    AND (
      (MeetingStaffette.Sesso) = IIf(
        [SessoImp] = "Z", [MeetingStaffette]![Sesso],
        [SessoImp]
      )
    )
    AND (
      (ClassificaSocietaTemp.IdGara) Is Null
    )
    AND (
      (
        ClassificaSocietaTemp.CodiceAtleta
      ) Is Null
    )
    AND (
      (ClassificaSocietaTemp.Sesso) Is Null
    )
  )
ORDER BY
  MeetingStaffette.Punteggio DESC;
