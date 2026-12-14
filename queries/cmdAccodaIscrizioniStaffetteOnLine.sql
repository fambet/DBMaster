INSERT INTO Staffette (
  Sesso, CategoriaStaffetta, Min, Sec,
  Cent, CodSocietà, IdGaraLocalità,
  CodiceAtleta1, CodiceAtleta2, CodiceAtleta3,
  CodiceAtleta4, OnLine
)
SELECT
  GareLocalità.Sesso,
  ImportaIscrizioni.Categoria,
  ImportaIscrizioni.Min,
  ImportaIscrizioni.Sec,
  ImportaIscrizioni.Cent,
  ImportaIscrizioni.CodSocietà,
  GareLocalità.IdGaraLocalità,
  ImportaIscrizioni.CodiceAtleta1,
  ImportaIscrizioni.CodiceAtleta2,
  ImportaIscrizioni.CodiceAtleta3,
  ImportaIscrizioni.CodiceAtleta4,
  ImportaIscrizioni.Online
FROM
  (
    GareLocalità
    INNER JOIN ImportaIscrizioni ON (
      GareLocalità.IdGara = ImportaIscrizioni.Gara
    )
    AND (
      GareLocalità.Sesso = ImportaIscrizioni.Sesso
    )
  )
  LEFT JOIN MeetingStaffette ON (
    ImportaIscrizioni.CodSocietà = MeetingStaffette.CodSocietà
  )
  AND (
    ImportaIscrizioni.Gara = MeetingStaffette.IdGara
  )
  AND (
    ImportaIscrizioni.Sesso = MeetingStaffette.Sesso
  )
  AND (
    ImportaIscrizioni.Categoria = MeetingStaffette.CategoriaStaffetta
  )
WHERE
  (
    (
      (GareLocalità.Sesso) <> ""
    )
    AND (
      (ImportaIscrizioni.Categoria) <> ""
    )
    AND (
      (GareLocalità.Turno) = IIf(
        [forms]![ImportaIscrizioni]![Turno] > 0,
        [Forms]![ImportaIscrizioniTurno],
        [GareLocalità]![Turno]
      )
    )
    AND (
      (GareLocalità.IdLocalità) = [forms]![ImpostaLocalitàmeeting]![CercaLocalità]
    )
    AND (
      (ImportaIscrizioni.Staffetta) = True
    )
    AND (
      (MeetingStaffette.IdGara) Is Null
    )
    AND (
      (
        MeetingStaffette.CategoriaStaffetta
      ) Is Null
    )
    AND (
      (MeetingStaffette.Sesso) Is Null
    )
    AND (
      (MeetingStaffette.CodSocietà) Is Null
    )
  );
