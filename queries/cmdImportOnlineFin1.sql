UPDATE
  ImportOnlineNew
SET
  ImportOnlineNew.Cognome = StrConv([Cognome], 3),
  ImportOnlineNew.Nome = StrConv([nome], 3),
  ImportOnlineNew.Societa = StrConv([Societa], 1),
  ImportOnlineNew.SocietaOrigine = StrConv([SocietaOrigine], 1),
  ImportOnlineNew.CognomeAtleta1 = StrConv([CognomeAtleta1], 3),
  ImportOnlineNew.NomeAtleta1 = StrConv([nomeAtleta1], 3),
  ImportOnlineNew.CognomeAtleta2 = StrConv([CognomeAtleta2], 3),
  ImportOnlineNew.NomeAtleta2 = StrConv([nomeAtleta2], 3),
  ImportOnlineNew.CognomeAtleta3 = StrConv([CognomeAtleta3], 3),
  ImportOnlineNew.NomeAtleta3 = StrConv([nomeAtleta3], 3),
  ImportOnlineNew.CognomeAtleta4 = StrConv([CognomeAtleta4], 3),
  ImportOnlineNew.NomeAtleta4 = StrConv([nomeAtleta4], 3),
  ImportOnlineNew.Regione = Left([Regione], 3);
