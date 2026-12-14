INSERT INTO Errori_Impiscrizioni (
  Atleta, Sesso, Anno, Gara, Min, Sec,
  Cent, Errore, CodSocietà, Società
)
SELECT
  ImportaIscrizioni.Atleta,
  ImportaIscrizioni.Sesso,
  ImportaIscrizioni.Anno,
  ImportaIscrizioni.Gara,
  ImportaIscrizioni.Min,
  ImportaIscrizioni.Sec,
  ImportaIscrizioni.Cent,
  "Gara scartata" AS Errore,
  Società.CodSocietà,
  Società.Società
FROM
  (
    Società
    INNER JOIN ImportaIscrizioni ON Società.CodSocietà = ImportaIscrizioni.CodSocietà
  )
  LEFT JOIN QryMeetingGareIscrizioni ON (
    ImportaIscrizioni.CodSocietà = QryMeetingGareIscrizioni.CodSocietà
  )
  AND (
    ImportaIscrizioni.Anno = QryMeetingGareIscrizioni.AnnoNascita
  )
  AND (
    ImportaIscrizioni.Gara = QryMeetingGareIscrizioni.IdGara
  )
  AND (
    ImportaIscrizioni.Sesso = QryMeetingGareIscrizioni.Sesso
  )
  AND (
    ImportaIscrizioni.Atleta = QryMeetingGareIscrizioni.Atleta
  )
WHERE
  (
    (
      (
        QryMeetingGareIscrizioni.Atleta
      ) Is Null
    )
    AND (
      (QryMeetingGareIscrizioni.Sesso) Is Null
    )
    AND (
      (
        QryMeetingGareIscrizioni.AnnoNascita
      ) Is Null
    )
    AND (
      (
        QryMeetingGareIscrizioni.IdGara
      ) Is Null
    )
    AND (
      (
        QryMeetingGareIscrizioni.CodSocietà
      ) Is Null
    )
    AND (
      (ImportaIscrizioni.Staffetta) = False
    )
  );
