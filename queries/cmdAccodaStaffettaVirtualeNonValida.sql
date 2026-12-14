INSERT INTO staffettaVirtualeNonValide (
  TipoAtleta, CodSocietà, Sesso, Categoria
)
SELECT
  qryStaffettaVirtualeConteggio.TipoAtleta,
  qryStaffettaVirtualeConteggio.CodSocietà,
  qryStaffettaVirtualeConteggio.Sesso,
  qryStaffettaVirtualeConteggio.Categoria
FROM
  qryStaffettaVirtualeConteggio
WHERE
  (
    (
      (
        qryStaffettaVirtualeConteggio.NumPunteggi
      ) < 4
    )
  );
