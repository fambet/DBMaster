INSERT INTO Errori_Impiscrizioni (
  Atleta, Sesso, Gara, Categoria, Min,
  Sec, Cent, Errore, CodSocietà, Società,
  AtletiStaffetta
)
SELECT
  [Società]![Società] AS Atleta,
  ImportaIscrizioni.Sesso,
  ImportaIscrizioni.Gara,
  ImportaIscrizioni.Categoria,
  ImportaIscrizioni.Min,
  ImportaIscrizioni.Sec,
  ImportaIscrizioni.Cent,
  "Gara scartata" AS Errore,
  ImportaIscrizioni.CodSocietà,
  Società.Società,
  [Importaiscrizioni]![Atleta1] & "-" & [Importaiscrizioni]![Atleta2] & "-" & [Importaiscrizioni]![Atleta3] & "-" & [Importaiscrizioni]![Atleta4] AS AtletiStaffetta
FROM
  (
    ImportaIscrizioni
    LEFT JOIN Società ON ImportaIscrizioni.CodSocietà = Società.CodSocietà
  )
  LEFT JOIN MeetingStaffette ON (
    ImportaIscrizioni.Gara = MeetingStaffette.IdGara
  )
  AND (
    ImportaIscrizioni.Sesso = MeetingStaffette.Sesso
  )
  AND (
    ImportaIscrizioni.Categoria = MeetingStaffette.CategoriaStaffetta
  )
  AND (
    ImportaIscrizioni.CodSocietà = MeetingStaffette.CodSocietà
  )
WHERE
  (
    (
      (MeetingStaffette.Sesso) Is Null
    )
    AND (
      (
        MeetingStaffette.CategoriaStaffetta
      ) Is Null
    )
    AND (
      (MeetingStaffette.IdGara) Is Null
    )
    AND (
      (MeetingStaffette.CodSocietà) Is Null
    )
    AND (
      (ImportaIscrizioni.Staffetta) = True
    )
  );
