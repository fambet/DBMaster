INSERT INTO MeetingAtleti (
  CodiceAtleta, Atleta, Sesso, AnnoNascita,
  CodSocietà, DataNascita, DataVisita,
  Aggiornato, CodFiscale, Veterano,
  Cognome, Nome, CodiceAtletaOld, CodiceRegione,
  TipoAtleta
)
SELECT
  MeetingAtletiImp.CodiceAtleta,
  MeetingAtletiImp.Atleta,
  MeetingAtletiImp.Sesso,
  MeetingAtletiImp.AnnoNascita,
  MeetingAtletiImp.CodSocietà,
  MeetingAtletiImp.DataNascita,
  MeetingAtletiImp.DataVisita,
  MeetingAtletiImp.Aggiornato,
  MeetingAtletiImp.CodFiscale,
  MeetingAtletiImp.Veterano,
  MeetingAtletiImp.Cognome,
  MeetingAtletiImp.Nome,
  MeetingAtletiImp.CodiceAtletaOld,
  MeetingAtletiImp.CodiceRegione,
  MeetingAtletiImp.TipoAtleta
FROM
  MeetingAtletiImp
  LEFT JOIN MeetingAtleti ON (
    MeetingAtletiImp.Atleta = MeetingAtleti.Atleta
  )
  AND (
    MeetingAtletiImp.Sesso = MeetingAtleti.Sesso
  )
  AND (
    MeetingAtletiImp.AnnoNascita = MeetingAtleti.AnnoNascita
  )
WHERE
  (
    (
      (MeetingAtleti.Atleta) Is Null
    )
    AND (
      (MeetingAtleti.Sesso) Is Null
    )
    AND (
      (MeetingAtleti.AnnoNascita) Is Null
    )
  );
