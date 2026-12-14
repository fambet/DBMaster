INSERT INTO MeetingAtleti (
  CodiceAtleta, Atleta, Sesso, AnnoNascita,
  CodSocietà, TipoAtleta
)
SELECT
  "Y" & [IdAtletaImpIscrizioni] & "3" AS CodAtleta,
  ImportaIscrizioni.Atleta3,
  ImportaIscrizioni.Sesso3,
  ImportaIscrizioni.Anno3,
  ImportaIscrizioni.CodSocietà,
  ImportaIscrizioni.TipoAtleta
FROM
  ImportaIscrizioni
  LEFT JOIN MeetingAtleti ON (
    ImportaIscrizioni.CodSocietà = MeetingAtleti.CodSocietà
  )
  AND (
    ImportaIscrizioni.Atleta3 = MeetingAtleti.Atleta
  )
  AND (
    ImportaIscrizioni.Sesso3 = MeetingAtleti.Sesso
  )
  AND (
    ImportaIscrizioni.Anno3 = MeetingAtleti.AnnoNascita
  )
WHERE
  (
    (
      (ImportaIscrizioni.Sesso3) <> ""
    )
    AND (
      (ImportaIscrizioni.Anno3) > 0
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
