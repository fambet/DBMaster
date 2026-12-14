SELECT
  GareLocalità.IdGaraLocalità,
  IIf(
    [DescCategorie]![DescCategoria] <> "-----",
    [Distanze]![IdGara] & "-" & [DescCategorie]![DescCategoria],
    [Distanze]![IdGara]
  ) AS IdGara,
  DescCategorie.DescCategoria2,
  DescCategorie.DescCategoria,
  "Turno " & [Turno] AS TurnoTxt
FROM
  Distanze
  INNER JOIN (
    DescCategorie
    INNER JOIN GareLocalità ON DescCategorie.Categoria = GareLocalità.Categoria
  ) ON Distanze.IdGara = GareLocalità.IdGara
WHERE
  (
    (
      (GareLocalità.Turno) = IIf(
        IsNull(
          [Forms]![MeetingIscrizioni]![ImpostaTurno]
        ),
        [GareLocalità]![Turno],
        [Forms]![MeetingIscrizioni]![ImpostaTurno]
      )
    )
    AND (
      (GareLocalità.Categoria) = IIf(
        [Forms]![QryMeetingGareIscrizioni]![GaraValida] = No,
        [GareLocalità]![Categoria], [Forms]![MeetingIscrizioni]![Categoria]
      )
    )
    AND (
      (GareLocalità.IdLocalità) = [Forms]![ImpostaLocalitàMeeting]![CercaLocalità]
    )
    AND (
      (GareLocalità.Sesso) = [Forms]![MeetingIscrizioni]![Sesso]
      Or (GareLocalità.Sesso) = "Z"
    )
    AND (
      (Distanze.Staffetta) = No
    )
  )
  OR (
    (
      (GareLocalità.Turno) = IIf(
        IsNull(
          [Forms]![MeetingIscrizioni]![ImpostaTurno]
        ),
        [GareLocalità]![Turno],
        [Forms]![MeetingIscrizioni]![ImpostaTurno]
      )
    )
    AND (
      (GareLocalità.Categoria) = "D"
    )
    AND (
      (GareLocalità.IdLocalità) = [Forms]![ImpostaLocalitàMeeting]![CercaLocalità]
    )
    AND (
      (GareLocalità.Sesso) = [Forms]![MeetingIscrizioni]![Sesso]
      Or (GareLocalità.Sesso) = "Z"
    )
    AND (
      (Distanze.Staffetta) = No
    )
  )
  OR (
    (
      (GareLocalità.Turno) = IIf(
        IsNull(
          [Forms]![MeetingIscrizioni]![ImpostaTurno]
        ),
        [GareLocalità]![Turno],
        [Forms]![MeetingIscrizioni]![ImpostaTurno]
      )
    )
    AND (
      (GareLocalità.Categoria) = "A"
    )
    AND (
      (GareLocalità.IdLocalità) = [Forms]![ImpostaLocalitàMeeting]![CercaLocalità]
    )
    AND (
      (GareLocalità.Sesso) = [Forms]![MeetingIscrizioni]![Sesso]
      Or (GareLocalità.Sesso) = "Z"
    )
    AND (
      (Distanze.Staffetta) = No
    )
  )
ORDER BY
  DescCategorie.Ordinamento,
  GareLocalità.Turno,
  GareLocalità.GaraNum;
