;;; In a blank drawing, import issue7-schema.json with VELEC_SCHEMA_IMPORT first.
;;; APPLOAD this file, then run ANCADXLSXDEFAULTS in Model space.
;;; Values inherited from the schema are deliberately absent from entity XDATA.
(defun ancadxlsx:default-line (start template overrides)
  (entmake
    (list '(0 . "LINE")
          (cons 10 (list start 0.0 0.0))
          (cons 11 (list start 5.0 0.0))
          (list -3
                (append (list "BobrovXDATA" '(1070 . 2)
                              '(1000 . "TEMPLATE") (cons 1000 template))
                        overrides)))))

(defun c:ANCADXLSXDEFAULTS ()
  (regapp "BobrovXDATA")
  (ancadxlsx:default-line 0.0 "VCAM" nil)
  (ancadxlsx:default-line 5.0 "Electrical" nil)
  (ancadxlsx:default-line 10.0 "Cable" nil)
  (ancadxlsx:default-line 15.0 "SuperLine" nil)
  (ancadxlsx:default-line 20.0 "Cable"
    '((1000 . "CABLE_Add") (1040 . 0.0) (1000 . "CABLE_AutoGen") (1070 . 0)))
  (princ))
