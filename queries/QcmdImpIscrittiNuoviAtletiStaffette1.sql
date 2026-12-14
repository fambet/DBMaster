INSERT INTO MeetingAtleti (
  CodiceAtleta, Atleta, Sesso, AnnoNascita,
  CodSocietà, TipoAtleta
)
SELECT
  "Y" & [IdAtletaImpIscrizioni] & "1" AS CodAtleta,
  ImportaIscrizioni.Atleta1,
  ImportaIscrizioni.Sesso1,
  ImportaIscrizioni.Anno1,
  ImportaIscrizioni.CodSocietà,
  ImportaIscrizioni.TipoAtleta
FROM
  ImportaIscrizioni
  LEFT JOIN MeetingAtleti ON (
    ImportaIscrizioni.Atleta1 = MeetingAtleti.Atleta
  )
  AND (
    ImportaIscrizioni.Sesso1 = MeetingAtleti.Sesso
  )
  AND (
    ImportaIscrizioni.Anno1 = MeetingAtleti.AnnoNascita
  )
  AND (
    ImportaIscrizioni.CodSocietà = MeetingAtleti.CodSocietà
  )
WHERE
  (
    (
      (ImportaIscrizioni.Sesso1) <> ""
    )
    AND (
      (ImportaIscrizioni.Anno1) > 0
    )
    AND (
      (MeetingAtleti.Atleta) Is Null
    )
    AND (
      (MeetingAtleti.Sesso) Is Null
    )
    AND (
      (MeetingAtleti.AnnoNascita) Is Null
    )
    AND (
      (MeetingAtleti.CodSocietà) Is Null
    )
  );
