INSERT INTO Staffette (
  Sesso, CategoriaStaffetta, Min, Sec,
  Cent, CodSocietà, IdGaraLocalità,
  CodiceAtleta1, CodiceAtleta2, CodiceAtleta3,
  CodiceAtleta4
)
SELECT
  GareLocalità.Sesso,
  ImportaIscrizioni.Categoria,
  ImportaIscrizioni.Min,
  ImportaIscrizioni.Sec,
  ImportaIscrizioni.Cent,
  ImportaIscrizioni.CodSocietà,
  GareLocalità.IdGaraLocalità,
  "000000" AS CodiceAtleta1,
  "000000" AS CodiceAtleta2,
  "000000" AS CodiceAtleta3,
  "000000" AS CodiceAtleta4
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
