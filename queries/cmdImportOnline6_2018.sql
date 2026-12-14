INSERT INTO ImportaIscrizioni (
  CodiceAtleta, Gara, Sesso, Atleta,
  Anno, DataNascita, Sec, Min, Cent,
  IdLocalità, CodSocietà, Cognome,
  Nome, OnLine, Categoria, IscrOnLineRisu
)
SELECT
  ImportOnlineNew.CodiceAtleta,
  ImportOnlineNew.Gara,
  IIf(
    ImportOnLineNew!SessoAtleta = "X",
    "Z", ImportOnlinenew!SessoAtleta
  ) AS Sesso,
  [Cognome] & " " & [Nome] AS Atleta,
  ImportOnlineNew.AnnoNascita,
  ImportOnlineNew.DataNascita,
  ImportOnlineNew.Sec,
  ImportOnlineNew.Min,
  ImportOnlineNew.Cent,
  Forms!ImpostaLocalitàMeeting!CercaLocalità AS IdLocalita,
  Società.CodSocietà,
  ImportOnlineNew.Cognome,
  ImportOnlineNew.Nome,
  -1 AS OnLine,
  ImportOnlineNew.CategoriaAtleta,
  ImportOnlineNew.IscrOnLineRisu
FROM
  Società
  INNER JOIN ImportOnlineNew ON Società.CodSocietà = ImportOnlineNew.CodiceSocieta;
