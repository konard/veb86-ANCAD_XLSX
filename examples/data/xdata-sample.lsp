;;; Load in a blank drawing and run ANCADXLSXSAMPLE once in Model space.
(defun ancadxlsx:sample-line (start power name include)
  (entmake
    (list '(0 . "LINE")
          (cons 10 (list start 0.0 0.0))
          (cons 11 (list start 5.0 0.0))
          (list -3
                (list "BobrovXDATA" '(1070 . 2)
                      '(1000 . "Power") (cons 1040 power)
                      '(1000 . "NMO_Name") (cons 1000 name)
                      '(1000 . "InSpec") (cons 1070 include))))))

(defun c:ANCADXLSXSAMPLE ()
  (regapp "BobrovXDATA")
  (ancadxlsx:sample-line 0.0 7.5 "Socket" 1)
  (ancadxlsx:sample-line 5.0 2.5 "Panel" 1)
  (ancadxlsx:sample-line 10.0 9.0 "Switch" 0)
  (princ))
