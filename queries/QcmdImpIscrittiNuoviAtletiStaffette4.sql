INSERT INTO MeetingAtleti (
  CodiceAtleta, Atleta, Sesso, AnnoNascita,
  CodSocietà, TipoAtleta
)
SELECT
  "Y" & [IdAtletaImpIscrizioni] & "4" AS CodAtleta,
  ImportaIscrizioni.Atleta4,
  ImportaIscrizioni.Sesso4,
  ImportaIscrizioni.Anno4,
  ImportaIscrizioni.CodSocietà,
  ImportaIscrizioni.TipoAtleta
FROM
  ImportaIscrizioni
  LEFT JOIN MeetingAtleti ON (
    ImportaIscrizioni.CodSocietà = MeetingAtleti.CodSocietà
  )
  AND (
    ImportaIscrizioni.Atleta4 = MeetingAtleti.Atleta
  )
  AND (
    ImportaIscrizioni.Sesso4 = MeetingAtleti.Sesso
  )
  AND (
    ImportaIscrizioni.Anno4 = MeetingAtleti.AnnoNascita
  )
WHERE
  (
    (
      (ImportaIscrizioni.Sesso4) <> ""
    )
    AND (
      (ImportaIscrizioni.Anno4) > 0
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
