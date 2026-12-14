INSERT INTO MeetingAtleti (
  CodiceAtleta, Atleta, Sesso, AnnoNascita,
  CodSocietà, TipoAtleta
)
SELECT
  "Y" & [IdAtletaImpIscrizioni] & "2" AS CodAtleta,
  ImportaIscrizioni.Atleta2,
  ImportaIscrizioni.Sesso2,
  ImportaIscrizioni.Anno2,
  ImportaIscrizioni.CodSocietà,
  ImportaIscrizioni.TipoAtleta
FROM
  ImportaIscrizioni
  LEFT JOIN MeetingAtleti ON (
    ImportaIscrizioni.CodSocietà = MeetingAtleti.CodSocietà
  )
  AND (
    ImportaIscrizioni.Atleta2 = MeetingAtleti.Atleta
  )
  AND (
    ImportaIscrizioni.Sesso2 = MeetingAtleti.Sesso
  )
  AND (
    ImportaIscrizioni.Anno2 = MeetingAtleti.AnnoNascita
  )
WHERE
  (
    (
      (ImportaIscrizioni.Sesso2) <> ""
    )
    AND (
      (ImportaIscrizioni.Anno2) > 0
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
