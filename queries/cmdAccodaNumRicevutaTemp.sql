INSERT INTO NumRicevutaTemp (
  Idlocalità, CodSocieta, NumRicevuta
)
SELECT
  Ricevute.Idlocalità,
  Ricevute.CodSocietà,
  Max(Ricevute.Progressivo) AS NumRicevuta
FROM
  Ricevute
GROUP BY
  Ricevute.Idlocalità,
  Ricevute.CodSocietà
HAVING
  (
    (
      (Ricevute.Idlocalità) = [forms]![ImpostaLocalitàMeeting]![CercaLocalità]
    )
  );
