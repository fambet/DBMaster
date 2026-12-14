UPDATE
  Società
  INNER JOIN MeetingAtleti ON [Società].[CodSocietà] = [MeetingAtleti].[CodSocietà]
SET
  MeetingAtleti.CodiceAtleta = 'X' & [IdAtleta]
WHERE
  (
    (
      ([MeetingAtleti].[CodiceAtleta]) Like 'y*'
    )
  );
