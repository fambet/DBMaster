INSERT INTO AtletiIscrivibili (CodiceAtleta)
SELECT
  MeetingIscritti.CodiceAtleta
FROM
  MeetingIscritti
WHERE
  (
    (
      (MeetingIscritti.OnLine) = True
    )
    AND (
      (MeetingIscritti.IdLocalità) = [forms]![LocalitàDati]![IdLocalità]
    )
  );
