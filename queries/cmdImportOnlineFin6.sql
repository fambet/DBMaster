INSERT INTO ImportaIscrizioni (
  TipoAtleta, CodiceAtleta, Gara, Sesso,
  Atleta, Anno, DataNascita, Min, Sec,
  Cent, IdLocalità, CodSocietà, Cognome,
  Nome, OnLine, Categoria, IscrOnLineRisu,
  CodiceAtleta1, CodiceAtleta2, CodiceAtleta3,
  CodiceAtleta4, SessoGaraPFin, NumeroCartellino
)
SELECT
  ImportOnlineNew.TipoAtleta,
  ImportOnlineNew.CodiceAtleta,
  ImportOnlineNew.Gara,
  IIf(
    [ImportOnLineNew]![DataNascitaTxt] = "",
    IIf(
      [ImportOnLineNew]![SessoGara] = "X",
      "Z", [ImportOnlineNew]![SessoGara]
    ),
    [ImportOnLineNew]![SessoAtleta]
  ) AS Sesso,
  [Cognome] & " " & [Nome] AS Atleta,
  DatePart(
    "yyyy", [ImportOnlineNew]![DataNascita]
  ) AS Anno,
  ImportOnlineNew.DataNascita,
  ImportOnlineNew.Min,
  ImportOnlineNew.Sec,
  ImportOnlineNew.Cent,
  Forms!ImpostaLocalitàMeeting!CercaLocalità AS IdLocalita,
  ImportOnlineNew.CodiceSocieta,
  ImportOnlineNew.Cognome,
  ImportOnlineNew.Nome,
  -1 AS OnLine,
  ImportOnlineNew.CategoriaGara,
  ImportOnlineNew.IscrOnLineRisu,
  ImportOnlineNew.CodiceAtleta1,
  ImportOnlineNew.CodiceAtleta2,
  ImportOnlineNew.CodiceAtleta3,
  ImportOnlineNew.CodiceAtleta4,
  ImportOnlineNew.SessoGara,
  ImportOnlineNew.NumeroCartellino
FROM
  Società
  INNER JOIN ImportOnlineNew ON Società.CodSocietà = ImportOnlineNew.CodiceSocieta;
