SELECT
  MeetingIscrizioni.IdGaraLocalità,
  MeetingIscrizioni.CodiceAtleta,
  0 as Categoria,
  MeetingIscrizioni.Min,
  MeetingIscrizioni.Sec,
  MeetingIscrizioni.Cent
FROM
  MeetingIscrizioni;
UNION
SELECT
  Staffette.IdGaraLocalità,
  Staffette.CodSocietà AS CodiceAtleta,
  Staffette.CategoriaStaffetta AS Categoria,
  Staffette.Min,
  Staffette.Sec,
  Staffette.Cent
FROM
  Staffette;
