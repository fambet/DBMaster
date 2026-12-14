DELETE MeetingIscritti.*
FROM
  MeetingIscritti
  INNER JOIN IscrizioniNulle ON (
    MeetingIscritti.CodiceAtleta = IscrizioniNulle.CodiceAtleta
  )
  AND (
    MeetingIscritti.IdLocalità = IscrizioniNulle.IdLocalità
  );
