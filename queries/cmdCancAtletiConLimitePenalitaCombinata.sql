DELETE CombinataDettaglio.*
FROM
  CombinataDettaglio
  INNER JOIN CodiciAtletaDaCancTemp ON CombinataDettaglio.CodiceAtleta = CodiciAtletaDaCancTemp.CodiceAtleta;
