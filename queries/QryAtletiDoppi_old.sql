SELECT DISTINCTROW
  First(MeetingAtleti.Atleta) AS AtletaCampo,
  First(MeetingAtleti.Sesso) AS SessoCampo,
  First(MeetingAtleti.AnnoNascita) AS AnnoNascitaCampo,
  Count(MeetingAtleti.Atleta) AS NumDuplicati
FROM
  MeetingAtleti
WHERE
  (
    (
      (MeetingAtleti.CodSocietà) = [forms]![Parametri]![Fittizio]
    )
  )
GROUP BY
  MeetingAtleti.Atleta,
  MeetingAtleti.Sesso,
  MeetingAtleti.AnnoNascita
HAVING
  (
    (
      (
        Count(MeetingAtleti.Atleta)
      ) > 1
    )
    AND (
      (
        Count(MeetingAtleti.AnnoNascita)
      ) > 1
    )
  );
