;; ============================================================================
;; SECVIZ.lsp — Cable Tray Sections Visualizer + Paste-Link AutoCAD Tables
;; Update Modes:
;;   All     -> Processes all Print_Areas in a 7-per-column grid (saves exact
;;              relative grid map inside the DWG for future Auto-locate updates)
;;   Specify -> Single or Batch Print_Area update with:
;;                Manual      : Click an insertion point (single or 7-per-col)
;;                Auto-locate : Select existing sections & tables to snap each
;;                              updated Print_Area straight into its exact slot
;; ============================================================================

(vl-load-com)

(defun _sv_find_asset (fname cache_sym filter_ext prompt_title / found lsp_file lsp_dir dwg_dir cand)
  (setq found (eval cache_sym))
  (if (and found (findfile found))
    found
    (progn
      (setq lsp_file (findfile "SECVIZ.lsp"))
      (if lsp_file
        (progn
          (setq lsp_dir (vl-filename-directory lsp_file))
          (setq cand (strcat lsp_dir "\\" fname))
          (if (findfile cand) (set cache_sym cand))
        )
      )
      (if (not (eval cache_sym))
        (progn
          (setq dwg_dir (vl-string-right-trim "\\" (getvar "DWGPREFIX")))
          (setq cand (strcat dwg_dir "\\" fname))
          (if (findfile cand) (set cache_sym cand))
        )
      )
      (if (not (eval cache_sym))
        (set cache_sym (getfiled prompt_title "" filter_ext 0))
      )
      (eval cache_sym)
    )
  )
)

(defun _sv_read_err (err_file / f line msg)
  (setq msg "")
  (if (findfile err_file)
    (progn
      (setq f (open err_file "r"))
      (while (setq line (read-line f))
        (setq msg (strcat msg line "\n"))
      )
      (close f)
    )
  )
  msg
)

(defun _sv_split (str delim / pos lst)
  (while (setq pos (vl-string-search delim str))
    (setq lst (append lst (list (substr str 1 pos))))
    (setq str (substr str (+ pos 1 (strlen delim))))
  )
  (append lst (list str))
)

(defun _sv_join (lst delim / out)
  (setq out "")
  (foreach x lst
    (if (= out "") (setq out x) (setq out (strcat out delim x)))
  )
  out
)

(defun _sv_norm_area (s / t_s)
  (setq t_s (vl-string-trim " \t" s))
  (cond
    ((= t_s "") "")
    ((wcmatch t_s "*[~0-9]*") t_s)
    (T (strcat "Print_Area" t_s))
  )
)

(defun _sv_prompt_areas (preset_mode / mode spec area_num picked areas_list next_opt done n_from n_to tmp_n parity_opt k keep)
  (cond
    ((= preset_mode "All")    (setq mode "All" spec nil))
    ((= preset_mode "Single") (setq mode "Specify" spec "Single"))
    ((= preset_mode "Batch")  (setq mode "Specify" spec "Batch"))
    ((= preset_mode "Range")  (setq mode "Specify" spec "Range"))
    (T
      (initget "All Specify")
      (setq mode (getkword "\nUpdate mode [All/Specify] <All>: "))
      (if (not mode) (setq mode "All"))
      (if (= mode "Specify")
        (progn
          (initget "Single Batch Range")
          (setq spec (getkword "\nSpecify mode [Single/Batch/Range] <Single>: "))
          (if (not spec) (setq spec "Single"))
        )
      )
    )
  )
  (if (= mode "All")
    nil
    (progn
      (cond
        ((= spec "Single")
          (setq area_num (getint "\nPrint_Area number <1>: "))
          (if (or (not area_num) (< area_num 1)) (setq area_num 1))
          (list (strcat "Print_Area" (itoa area_num)))
        )
        ((= spec "Range")
          (setq n_from (getint "\nFrom Print_Area number <1>: "))
          (if (or (not n_from) (< n_from 1)) (setq n_from 1))
          (setq n_to (getint (strcat "\nTo Print_Area number <" (itoa n_from) ">: ")))
          (if (or (not n_to) (< n_to 1)) (setq n_to n_from))
          (if (> n_from n_to)
            (progn (setq tmp_n n_from) (setq n_from n_to) (setq n_to tmp_n))
          )
          (initget "All Even Odd")
          (setq parity_opt (getkword "\nFilter [All/Even/Odd] <All>: "))
          (if (not parity_opt) (setq parity_opt "All"))
          (setq areas_list nil k n_from)
          (while (<= k n_to)
            (setq keep
              (cond
                ((= parity_opt "Even") (= (rem k 2) 0))
                ((= parity_opt "Odd")  (= (rem k 2) 1))
                (T T)
              )
            )
            (if keep
              (setq areas_list (append areas_list (list (strcat "Print_Area" (itoa k)))))
            )
            (setq k (1+ k))
          )
          areas_list
        )
        (T
          (setq areas_list nil done nil)
          (while (not done)
            (setq area_num (getint "\nPrint_Area number <1>: "))
            (if (or (not area_num) (< area_num 1)) (setq area_num 1))
            (setq picked (strcat "Print_Area" (itoa area_num)))
            (if (member picked areas_list)
              (princ (strcat "\n" picked " is already added - skipped."))
              (setq areas_list (append areas_list (list picked)))
            )
            (if areas_list
              (progn
                (initget "Add Proceed")
                (setq next_opt (getkword "\n[Add more/Proceed] <Proceed>: "))
                (if (/= next_opt "Add") (setq done T))
              )
              (setq done T)
            )
          )
          areas_list
        )
      )
    )
  )
)

(defun _sv_run_py_parts (py_script xlsx_file parts_dir areas_arg / temp_dir bat_file err_file f wsh rc msg extra_args)
  (setq temp_dir (vl-string-right-trim "\\" (getenv "TEMP")))
  (setq bat_file (strcat temp_dir "\\secviz_run.bat"))
  (setq err_file (strcat temp_dir "\\secviz_err.txt"))

  (setq f (open bat_file "w"))
  (write-line "@echo off" f)
  (write-line "setlocal" f)
  (write-line "set PY_CMD=" f)
  (write-line "python --version >nul 2>&1 && set PY_CMD=python" f)
  (write-line "if not defined PY_CMD (py -3 --version >nul 2>&1 && set PY_CMD=py -3)" f)
  (write-line (strcat "if not defined PY_CMD (echo Python was not found in PATH. Please install Python 3. > \"" err_file "\" & exit /b 1)") f)
  (write-line (strcat "%PY_CMD% -c \"import openpyxl\" >nul 2>&1 || %PY_CMD% -m pip install openpyxl > \"" err_file "\" 2>&1") f)
  (setq extra_args (if (and areas_arg (/= areas_arg "")) (strcat " --areas \"" areas_arg "\"") ""))
  (write-line (strcat "%PY_CMD% \"" py_script "\" \"" xlsx_file "\" --per-section-dir \"" parts_dir "\"" extra_args " > \"" err_file "\" 2>&1") f)
  (close f)

  (setq wsh (vlax-create-object "WScript.Shell"))
  (setq rc (vlax-invoke wsh 'Run (strcat "\"" bat_file "\"") 0 :vlax-true))
  (vlax-release-object wsh)

  (if (/= rc 0)
    (progn
      (setq msg (_sv_read_err err_file))
      (if (= msg "") (setq msg (strcat "Command failed with exit code " (itoa rc))))
      (princ (strcat "\n--- SECVIZ Error ---\n" msg "\n--------------------"))
      (alert (strcat "SECVIZ failed to generate sections:\n\n" msg))
      nil
    )
    T
  )
)

(defun _sv_read_manifest (mfile / f line items parts)
  (setq items nil)
  (if (findfile mfile)
    (progn
      (setq f (open mfile "r"))
      (while (setq line (read-line f))
        (if (/= line "")
          (progn
            (setq parts (_sv_split line "|"))
            (if (>= (length parts) 4)
              (setq items (append items (list parts)))
            )
          )
        )
      )
      (close f)
    )
  )
  items
)

(defun _sv_ent_bounds_after (prev_ent / e obj minp maxp pmin pmax minx miny maxx maxy)
  (setq minx 1e99 miny 1e99 maxx -1e99 maxy -1e99)
  (setq e (if prev_ent (entnext prev_ent) (entnext)))
  (while e
    (setq obj (vlax-ename->vla-object e))
    (if (not (vl-catch-all-error-p (vl-catch-all-apply 'vla-GetBoundingBox (list obj 'minp 'maxp))))
      (progn
        (setq pmin (vlax-safearray->list minp))
        (setq pmax (vlax-safearray->list maxp))
        (if (< (car pmin) minx)  (setq minx (car pmin)))
        (if (< (cadr pmin) miny) (setq miny (cadr pmin)))
        (if (> (car pmax) maxx)  (setq maxx (car pmax)))
        (if (> (cadr pmax) maxy) (setq maxy (cadr pmax)))
      )
    )
    (setq e (entnext e))
  )
  (list minx miny maxx maxy)
)

(defun _sv_ss_bounds (ss / i len e obj minp maxp pmin pmax minx miny maxx maxy)
  (setq minx 1e99 miny 1e99 maxx -1e99 maxy -1e99)
  (if ss
    (progn
      (setq len (sslength ss) i 0)
      (while (< i len)
        (setq e (ssname ss i))
        (setq obj (vlax-ename->vla-object e))
        (if (not (vl-catch-all-error-p (vl-catch-all-apply 'vla-GetBoundingBox (list obj 'minp 'maxp))))
          (progn
            (setq pmin (vlax-safearray->list minp))
            (setq pmax (vlax-safearray->list maxp))
            (if (< (car pmin) minx)  (setq minx (car pmin)))
            (if (< (cadr pmin) miny) (setq miny (cadr pmin)))
            (if (> (car pmax) maxx)  (setq maxx (car pmax)))
            (if (> (cadr pmax) maxy) (setq maxy (cadr pmax)))
          )
        )
        (setq i (1+ i))
      )
    )
  )
  (list minx miny maxx maxy)
)

(defun _sv_save_grid_map (orig_x orig_y placed_abs / rel_list entry nm x y ty)
  (setq rel_list nil)
  (foreach entry placed_abs
    (setq nm (strcase (nth 0 entry)))
    (setq x  (- (nth 1 entry) orig_x))
    (setq y  (- (nth 2 entry) orig_y))
    (setq ty (- (nth 3 entry) orig_y))
    (setq rel_list (append rel_list (list (list nm x y ty))))
  )
  (vlax-ldata-put "SECVIZ" "GRID_MAP" rel_list)
)

(defun _sv_find_slot (saved_map area_name / key hit)
  (setq key (strcase (vl-string-trim " \t" area_name)))
  (setq hit nil)
  (foreach entry saved_map
    (if (and (not hit) (= (strcase (nth 0 entry)) key))
      (setq hit entry)
    )
  )
  hit
)

(defun _sv_unique_sorted (vals tol asc / out found v)
  (setq out nil)
  (foreach v vals
    (setq found nil)
    (foreach existing out
      (if (<= (abs (- v existing)) tol)
        (setq found T)
      )
    )
    (if (not found) (setq out (append out (list v))))
  )
  (if asc
    (vl-sort out '<)
    (vl-sort out '>)
  )
)

(defun _sv_ss_table_axes (ss / i len e obj minp maxp pmin pmax xs ys)
  (setq xs nil ys nil)
  (if ss
    (progn
      (setq len (sslength ss) i 0)
      (while (< i len)
        (setq e (ssname ss i))
        (if (= (cdr (assoc 0 (entget e))) "ACAD_TABLE")
          (progn
            (setq obj (vlax-ename->vla-object e))
            (if (not (vl-catch-all-error-p (vl-catch-all-apply 'vla-GetBoundingBox (list obj 'minp 'maxp))))
              (progn
                (setq pmin (vlax-safearray->list minp))
                (setq pmax (vlax-safearray->list maxp))
                (setq xs (append xs (list (* 0.5 (+ (car pmin) (car pmax))))))
                (setq ys (append ys (list (cadr pmax))))
              )
            )
          )
        )
        (setq i (1+ i))
      )
    )
  )
  (list (_sv_unique_sorted xs 5.0 T) (_sv_unique_sorted ys 1.5 nil))
)

(defun _sv_extract_num (s / i ch out started)
  (setq out "" started nil i 1)
  (while (<= i (strlen s))
    (setq ch (substr s i 1))
    (if (and (>= ch "0") (<= ch "9"))
      (progn (setq out (strcat out ch)) (setq started T))
      (if started (setq i (strlen s)))
    )
    (setq i (1+ i))
  )
  (if (/= out "") (atoi out) nil)
)

;; --- Invisible XDATA Tagging (exact tracking even after dragging/splitting) ---
(defun _sv_tag_ent (e sec_key dy_tray / ed etype xdata)
  (setq ed (entget e '("SECVIZ")))
  (if ed
    (progn
      (setq etype (cdr (assoc 0 ed)))
      (if (not (member etype '("VERTEX" "ATTRIB" "SEQEND")))
        (progn
          (setq ed (vl-remove-if '(lambda (x) (= (car x) -3)) ed))
          (setq xdata
            (list -3
              (list "SECVIZ"
                (cons 1000 sec_key)
                (cons 1040 (float dy_tray))
              )
            )
          )
          (entmod (append ed (list xdata)))
        )
      )
    )
  )
)

(defun _sv_tag_after (prev_ent sec_name dy_tray / key e)
  (if (not (tblsearch "APPID" "SECVIZ")) (regapp "SECVIZ"))
  (setq key (strcase (vl-string-trim " \t" sec_name)))
  (setq e (if prev_ent (entnext prev_ent) (entnext)))
  (while e
    (_sv_tag_ent e key dy_tray)
    (setq e (entnext e))
  )
)

(defun _sv_find_xdata_in_ss (ss sec_name / key i len e ed xd app_data tag_val dy_val obj minp maxp pmin pmax col_x tbl_top_y curr_y old_ents found_tbl)
  (setq key (strcase (vl-string-trim " \t" sec_name)))
  (setq old_ents nil found_tbl nil col_x nil tbl_top_y nil curr_y nil)
  (if ss
    (progn
      (setq i 0 len (sslength ss))
      (while (< i len)
        (setq e (ssname ss i))
        (setq ed (entget e '("SECVIZ")))
        (setq xd (assoc -3 ed))
        (if xd
          (progn
            (setq app_data (cdr (assoc "SECVIZ" (cdr xd))))
            (if app_data
              (progn
                (setq tag_val (cdr (assoc 1000 app_data)))
                (if (and tag_val (= (strcase tag_val) key))
                  (progn
                    (setq old_ents (cons e old_ents))
                    (if (and (not found_tbl) (= (cdr (assoc 0 ed)) "ACAD_TABLE"))
                      (progn
                        (setq dy_val (cdr (assoc 1040 app_data)))
                        (setq obj (vlax-ename->vla-object e))
                        (if (not (vl-catch-all-error-p (vl-catch-all-apply 'vla-GetBoundingBox (list obj 'minp 'maxp))))
                          (progn
                            (setq pmin (vlax-safearray->list minp))
                            (setq pmax (vlax-safearray->list maxp))
                            (setq col_x     (* 0.5 (+ (car pmin) (car pmax))))
                            (setq tbl_top_y (cadr pmax))
                            (setq curr_y    (+ tbl_top_y (if dy_val dy_val 0.0)))
                            (setq found_tbl T)
                          )
                        )
                      )
                    )
                  )
                )
              )
            )
          )
        )
        (setq i (1+ i))
      )
    )
  )
  (if found_tbl
    (list col_x curr_y tbl_top_y old_ents)
    nil
  )
)

(defun _sv_erase_ents (ent_list / e)
  (foreach e ent_list
    (if (and e (entget e))
      (entdel e)
    )
  )
)

(defun _sv_all_xdata_found (ss items / ok it nm)
  (setq ok T)
  (foreach it items
    (setq nm (if (>= (length it) 5) (nth 4 it) (nth 1 it)))
    (if (not (_sv_find_xdata_in_ss ss nm))
      (setq ok nil)
    )
  )
  ok
)

;; --- Tallest-Row-Wins Helpers ---
(defun _sv_ents_after (prev_ent / e lst)
  (setq e (if prev_ent (entnext prev_ent) (entnext)))
  (setq lst nil)
  (while e
    (setq lst (cons e lst))
    (setq e (entnext e))
  )
  lst
)

(defun _sv_move_list_dy (ent_list dy / p1 p2 e obj)
  (if (and ent_list (/= dy 0.0))
    (progn
      (setq p1 (vlax-3d-point (list 0.0 0.0 0.0)))
      (setq p2 (vlax-3d-point (list 0.0 (float dy) 0.0)))
      (foreach e ent_list
        (if (and e (entget e))
          (progn
            (setq obj (vlax-ename->vla-object e))
            (vl-catch-all-apply 'vla-Move (list obj p1 p2))
          )
        )
      )
    )
  )
)

(defun _sv_shift_list_after (lst start_idx dy / i out)
  (setq i 0 out nil)
  (foreach v lst
    (setq out (append out (list (if (>= i start_idx) (+ v dy) v))))
    (setq i (1+ i))
  )
  out
)

;; --- Isolated Silent Auto-locate Pair-Nudge Helpers (v1.0.1) ---
(defun _sv_move_list_dxdy (ent_list dx dy / p1 p2 e obj)
  (if (and ent_list (or (> (abs dx) 1e-4) (> (abs dy) 1e-4)))
    (progn
      (setq p1 (vlax-3d-point (list 0.0 0.0 0.0)))
      (setq p2 (vlax-3d-point (list (float dx) (float dy) 0.0)))
      (foreach e ent_list
        (if (and e (entget e))
          (progn
            (setq obj (vlax-ename->vla-object e))
            (vl-catch-all-apply 'vla-Move (list obj p1 p2))
          )
        )
      )
    )
  )
)

(defun _sv_make_zeros (n / out)
  (setq out nil)
  (while (> n 0)
    (setq out (cons 0.0 out))
    (setq n (1- n))
  )
  out
)

(defun _sv_list_set_max (lst idx val / i out)
  (setq i 0 out nil)
  (foreach cur lst
    (setq out (append out (list (if (and (= i idx) (> val cur)) val cur))))
    (setq i (1+ i))
  )
  out
)

(defun _sv_collect_xdata_groups (ss / i len e ed xd app_data tag_val sec_key buckets hit
                                     b ents anum found_tbl col_x tbl_top_y curr_y dy_val
                                     minx miny maxx maxy obj minp maxp pmin pmax groups all_ok)
  (setq buckets nil)
  (if ss
    (progn
      (setq i 0 len (sslength ss))
      (while (< i len)
        (setq e (ssname ss i))
        (setq ed (entget e '("SECVIZ")))
        (setq xd (assoc -3 ed))
        (if xd
          (progn
            (setq app_data (cdr (assoc "SECVIZ" (cdr xd))))
            (if app_data
              (progn
                (setq tag_val (cdr (assoc 1000 app_data)))
                (if tag_val
                  (progn
                    (setq sec_key (strcase (vl-string-trim " 	" tag_val)))
                    (if (/= sec_key "")
                      (progn
                        (setq hit (assoc sec_key buckets))
                        (if hit
                          (setq buckets (subst (cons sec_key (cons e (cdr hit))) hit buckets))
                          (setq buckets (cons (cons sec_key (list e)) buckets))
                        )
                      )
                    )
                  )
                )
              )
            )
          )
        )
        (setq i (1+ i))
      )
    )
  )
  (if (not buckets)
    (cons nil nil)
    (progn
      (setq groups nil all_ok T)
      (foreach b buckets
        (setq sec_key (car b) ents (cdr b))
        (setq anum (_sv_extract_num sec_key))
        (setq found_tbl nil col_x nil tbl_top_y nil curr_y nil)
        (setq minx 1e99 miny 1e99 maxx -1e99 maxy -1e99)
        (foreach e ents
          (setq ed (entget e '("SECVIZ")))
          (setq obj (vlax-ename->vla-object e))
          (if (not (vl-catch-all-error-p (vl-catch-all-apply 'vla-GetBoundingBox (list obj 'minp 'maxp))))
            (progn
              (setq pmin (vlax-safearray->list minp))
              (setq pmax (vlax-safearray->list maxp))
              (if (< (car pmin) minx)  (setq minx (car pmin)))
              (if (< (cadr pmin) miny) (setq miny (cadr pmin)))
              (if (> (car pmax) maxx)  (setq maxx (car pmax)))
              (if (> (cadr pmax) maxy) (setq maxy (cadr pmax)))
              (if (and (not found_tbl) (= (cdr (assoc 0 ed)) "ACAD_TABLE"))
                (progn
                  (setq xd (assoc -3 ed))
                  (setq app_data (if xd (cdr (assoc "SECVIZ" (cdr xd))) nil))
                  (setq dy_val (if app_data (cdr (assoc 1040 app_data)) 0.0))
                  (setq col_x     (* 0.5 (+ (car pmin) (car pmax))))
                  (setq tbl_top_y (cadr pmax))
                  (setq curr_y    (+ tbl_top_y (if dy_val dy_val 0.0)))
                  (setq found_tbl T)
                )
              )
            )
          )
        )
        (if (or (not anum) (<= anum 0) (not found_tbl) (>= minx 1e90))
          (setq all_ok nil)
          (setq groups (cons (list sec_key anum col_x curr_y tbl_top_y minx miny maxx maxy ents) groups))
        )
      )
      (if (and all_ok groups)
        (cons T (vl-sort groups '(lambda (a b) (< (nth 1 a) (nth 1 b)))))
        (cons nil nil)
      )
    )
  )
)

(defun _sv_relayout_groups (groups orig_x orig_y per_col / sorted n_items n_cols n_rows
                                                           col_max_ws row_max_drops k g ci ri
                                                           grp_w bot_below viz_h_est step_gap drop_y
                                                           col_xs row_ys cx ry tgt_x tgt_y dx dy
                                                           g_minx g_maxy n_minx n_maxy n_tbl_top_y placed_abs)
  (setq sorted (vl-sort groups '(lambda (a b) (< (nth 1 a) (nth 1 b)))))
  (setq n_items (length sorted))
  (if (or (not per_col) (< per_col 1)) (setq per_col 7))
  (if (= n_items 0)
    0
    (progn
      (setq n_cols (1+ (fix (/ (1- n_items) per_col))))
      (setq n_rows (if (< n_items per_col) n_items per_col))
      (setq col_max_ws (_sv_make_zeros n_cols))
      (setq row_max_drops (_sv_make_zeros n_rows))
      (setq k 0)
      (foreach g sorted
        (setq ci (fix (/ k per_col)))
        (setq ri (rem k per_col))
        (setq grp_w     (- (nth 7 g) (nth 5 g)))
        (setq bot_below (- (nth 3 g) (nth 6 g)))
        (setq viz_h_est (/ (max 0.0 (- (nth 8 g) (nth 4 g))) 1.2))
        (setq step_gap  (max (* viz_h_est 1.1) (* 0.15 (max 0.0 (- (nth 8 g) (nth 6 g))))))
        (setq drop_y    (+ bot_below step_gap))
        (setq col_max_ws    (_sv_list_set_max col_max_ws    ci grp_w))
        (setq row_max_drops (_sv_list_set_max row_max_drops ri drop_y))
        (setq k (1+ k))
      )
      (setq col_xs nil cx orig_x ci 0)
      (while (< ci n_cols)
        (setq col_xs (append col_xs (list cx)))
        (setq cx (+ cx (* (nth ci col_max_ws) 1.15)))
        (setq ci (1+ ci))
      )
      (setq row_ys nil ry orig_y ri 0)
      (while (< ri n_rows)
        (setq row_ys (append row_ys (list ry)))
        (setq ry (- ry (nth ri row_max_drops)))
        (setq ri (1+ ri))
      )
      (setq g_minx 1e99 g_maxy -1e99 placed_abs nil k 0)
      (foreach g sorted
        (setq ci (fix (/ k per_col)))
        (setq ri (rem k per_col))
        (setq tgt_x (nth ci col_xs))
        (setq tgt_y (nth ri row_ys))
        (setq dx (- tgt_x (nth 2 g)))
        (setq dy (- tgt_y (nth 3 g)))
        (_sv_move_list_dxdy (nth 9 g) dx dy)
        (setq n_minx      (+ (nth 5 g) dx))
        (setq n_maxy      (+ (nth 8 g) dy))
        (setq n_tbl_top_y (+ (nth 4 g) dy))
        (if (< n_minx g_minx) (setq g_minx n_minx))
        (if (> n_maxy g_maxy) (setq g_maxy n_maxy))
        (setq placed_abs (append placed_abs (list (list (nth 0 g) tgt_x tgt_y n_tbl_top_y ri))))
        (setq k (1+ k))
      )
      (if (and placed_abs (< g_minx 1e90) (> g_maxy -1e90))
        (progn
          (_sv_save_grid_map g_minx g_maxy placed_abs)
          (vlax-ldata-put "SECVIZ" "PER_COL" per_col)
        )
      )
      n_items
    )
  )
)

(defun _sv_run_main (preset_mode / *error* acad_doc undo_open old_cmd old_os py_script dll_path xlsx_file temp_dir parts_dir manifest_file bounds_file
                    areas_list areas_arg place_mode ref_ss ref_bnd anchor_x anchor_y saved_map fallback_axes fb_cols fb_rows first_num rel_idx unit_code fb_unit_scale xdata_hit all_xd
                    ins_pt items per_col idx row_idx row_ys row_tbl_ys row_next_ys placed_rows req_next_y shift_dy pr_entry tbl_top_y col_x curr_y max_col_w
                    grid_minx grid_maxy placed_abs item dxf_file srange sec_name slot_hit area_num ci ri
                    prev_last new_last bnd viz_w viz_h gap_y top_mid f b_line b_parts tbl_w tbl_h tbl_bot used_auto
                    do_nudge nudge_res nudge_groups nudge_orig_x nudge_orig_y nudge_per_col has_brand_new items_num_ok
                    it_check it_nm it_num sec_key_u exist_grp full_bnd new_grp_ents)
  (setq acad_doc (vla-get-ActiveDocument (vlax-get-acad-object)))
  (setq undo_open nil)
  (setq old_cmd (getvar "CMDECHO"))
  (setq old_os  (getvar "OSMODE"))
  (setvar "CMDECHO" 0)

  (defun *error* (msg)
    (if undo_open
      (progn
        (vl-catch-all-apply 'vla-EndUndoMark (list acad_doc))
        (setq undo_open nil)
      )
    )
    (if old_os  (setvar "OSMODE" old_os))
    (setvar "CMDECHO" old_cmd)
    (if (and msg (not (wcmatch (strcase msg) "*CANCEL*,*EXIT*,*QUIT*")))
      (princ (strcat "\nSECVIZ error: " msg))
    )
    (princ)
  )

  (setq py_script (_sv_find_asset "cable_tray_visualizer.py" '*SECVIZ_PY* "py" "Locate cable_tray_visualizer.py"))
  (if (or (not py_script) (not (findfile py_script)))
    (progn
      (setq *SECVIZ_PY* nil)
      (princ "\nCancelled: cable_tray_visualizer.py was not found.")
      (if old_os (setvar "OSMODE" old_os))
      (setvar "CMDECHO" old_cmd)
      (exit)
    )
  )

  (if (not *SECVIZ_DLL_LOADED*)
    (progn
      (setq dll_path (_sv_find_asset "SecVizTables.dll" '*SECVIZ_DLL* "dll" "Locate SecVizTables.dll"))
      (if (and dll_path (findfile dll_path))
        (progn
          (vl-cmdf "._NETLOAD" dll_path)
          (setq *SECVIZ_DLL_LOADED* T)
        )
        (progn
          (princ "\nCancelled: SecVizTables.dll was not found.")
          (if old_os (setvar "OSMODE" old_os))
          (setvar "CMDECHO" old_cmd)
          (exit)
        )
      )
    )
  )

  (setq xlsx_file (getfiled "Select Cable Tray Excel File" "" "xlsx;xlsm" 0))
  (if (not xlsx_file)
    (progn (princ "\nCancelled.") (if old_os (setvar "OSMODE" old_os)) (setvar "CMDECHO" old_cmd) (exit))
  )

  (setq areas_list (_sv_prompt_areas preset_mode))
  (setq areas_arg (if areas_list (_sv_join areas_list ",") ""))

  (setq temp_dir      (vl-string-right-trim "\\" (getenv "TEMP")))
  (setq parts_dir     (strcat temp_dir "\\secviz_parts"))
  (setq manifest_file (strcat parts_dir "\\manifest.txt"))
  (setq bounds_file   (strcat temp_dir "\\secviz_tbl_bounds.txt"))

  (if (findfile manifest_file) (vl-file-delete manifest_file))
  (princ (if areas_list
           (strcat "\nGenerating selected Print_Area(s): " areas_arg "...")
           "\nReading Excel Print_Areas and generating cable tray sections..."
         ))
  (if (not (and (_sv_run_py_parts py_script xlsx_file parts_dir areas_arg) (findfile manifest_file)))
    (progn
      (princ "\nFailed to parse Excel sections.")
      (if old_os (setvar "OSMODE" old_os))
      (setvar "CMDECHO" old_cmd)
      (exit)
    )
  )

  (setq items (_sv_read_manifest manifest_file))
  (setq place_mode "Manual")
  (setq saved_map nil fallback_axes nil fb_cols nil fb_rows nil first_num 1 per_col 7)
  (setq do_nudge nil nudge_groups nil nudge_orig_x 0.0 nudge_orig_y 0.0 nudge_per_col 7)
  (setq anchor_x 0.0 anchor_y 0.0)
  (setq ins_pt '(0.0 0.0 0.0))

  (if areas_list
    (progn
      (initget "Manual Auto-locate")
      (setq place_mode (getkword "\nPlacement [Manual/Auto-locate] <Manual>: "))
      (if (not place_mode) (setq place_mode "Manual"))
      (if (= place_mode "Auto-locate")
        (progn
          (princ "\nSelect all previously printed sections and tables: ")
          (setq ref_ss (ssget))
          (if (not ref_ss)
            (progn
              (princ "\nCancelled: no reference grid selected.")
              (if old_os (setvar "OSMODE" old_os))
              (setvar "CMDECHO" old_cmd)
              (exit)
            )
          )
          (setq ref_bnd (_sv_ss_bounds ref_ss))
          (setq anchor_x (nth 0 ref_bnd))
          (setq anchor_y (nth 3 ref_bnd))
          (setq all_xd (_sv_all_xdata_found ref_ss items))
          (if all_xd
            (princ "\nFound exact XDATA tags for all selected Print_Area(s) (ready for in-place replace).")
            (progn
              (setq saved_map (vlax-ldata-get "SECVIZ" "GRID_MAP"))
              (setq has_brand_new nil items_num_ok T)
              (foreach it_check items
                (setq it_nm (if (>= (length it_check) 5) (nth 4 it_check) (nth 1 it_check)))
                (setq it_num (_sv_extract_num it_nm))
                (if (or (not it_num) (<= it_num 0)) (setq items_num_ok nil))
                (if (and (not (_sv_find_xdata_in_ss ref_ss it_nm))
                         (not (if saved_map (_sv_find_slot saved_map it_nm) nil)))
                  (setq has_brand_new T)
                )
              )
              (if (and has_brand_new items_num_ok)
                (progn
                  (setq nudge_res (_sv_collect_xdata_groups ref_ss))
                  (if (car nudge_res)
                    (progn
                      (setq do_nudge T)
                      (setq nudge_groups (cdr nudge_res))
                      (setq nudge_orig_x (nth 2 (car nudge_groups)))
                      (setq nudge_orig_y (nth 3 (car nudge_groups)))
                      (setq nudge_per_col (vlax-ldata-get "SECVIZ" "PER_COL"))
                      (if (or (not nudge_per_col) (< nudge_per_col 1)) (setq nudge_per_col 7))
                      (princ "\nNew Print_Area detected in XDATA grid: inserting in numeric order and nudging existing pairs.")
                    )
                  )
                )
              )
              (if (not do_nudge)
                (if (not saved_map)
                  (progn
                    (setq fallback_axes (_sv_ss_table_axes ref_ss))
                    (setq fb_cols (nth 0 fallback_axes))
                    (setq fb_rows (nth 1 fallback_axes))
                    (if (or (not fb_cols) (not fb_rows))
                      (progn
                        (princ "\nNo XDATA tags, saved grid map, or existing tables found in selection; switching to Manual placement.")
                        (setq place_mode "Manual")
                      )
                      (progn
                        (princ "\nNo saved grid map in this DWG; estimating slot positions from selected tables.")
                        (setq first_num (getint "\nFirst Print_Area number on this sheet <1>: "))
                        (if (or (not first_num) (< first_num 1)) (setq first_num 1))
                        (setq per_col (getint "\nSections per column <7>: "))
                        (if (or (not per_col) (< per_col 1)) (setq per_col 7))
                      )
                    )
                  )
                  (princ "\nLoaded exact saved grid map from this DWG.")
                )
              )
            )
          )
        )
      )
      (if (= place_mode "Manual")
        (progn
          (setq ins_pt nil)
          (while (not ins_pt)
            (setq ins_pt (getpoint "\nClick insertion point for updated section(s): "))
          )
        )
      )
    )
    (progn
      (setq ins_pt (getpoint "\nClick insertion point in drawing (or press Enter for 0,0): "))
      (if (not ins_pt) (setq ins_pt '(0.0 0.0 0.0)))
    )
  )

  (setvar "OSMODE" 0)
  (vla-StartUndoMark acad_doc)
  (setq undo_open T)

  (if (and (not (= place_mode "Auto-locate")) (> (length items) 1))
    (progn
      (setq per_col (getint "\nSections per column <7>: "))
      (if (or (not per_col) (< per_col 1)) (setq per_col 7))
    )
  )
  (setq idx 0)
  (setq col_x (car ins_pt))
  (setq curr_y (cadr ins_pt))
  (setq max_col_w 0.0)
  (setq row_ys nil)
  (setq row_tbl_ys nil row_next_ys nil placed_rows nil)
  (setq grid_minx 1e99 grid_maxy -1e99)
  (setq placed_abs nil)

  (foreach item items
    (setq dxf_file (nth 0 item))
    (setq srange   (nth 1 item))
    (setq sec_name (if (>= (length item) 5) (nth 4 item) srange))
    (setq used_auto nil)

    (if (and areas_list (= place_mode "Auto-locate"))
      (if do_nudge
        (progn
          (setq sec_key_u (strcase (vl-string-trim " \t" sec_name)))
          (setq exist_grp (assoc sec_key_u nudge_groups))
          (if exist_grp
            (progn
              (_sv_erase_ents (nth 9 exist_grp))
              (setq nudge_groups (vl-remove exist_grp nudge_groups))
            )
          )
          (setq col_x nudge_orig_x)
          (setq curr_y nudge_orig_y)
          (setq used_auto nil)
        )
        (progn
          (setq xdata_hit (_sv_find_xdata_in_ss ref_ss sec_name))
        (if xdata_hit
          (progn
            (setq col_x     (nth 0 xdata_hit))
            (setq curr_y    (nth 1 xdata_hit))
            (setq tbl_top_y (nth 2 xdata_hit))
            (_sv_erase_ents (nth 3 xdata_hit))
            (setq used_auto T)
            (princ (strcat "\nReplacing tagged " sec_name " in place..."))
          )
          (progn
            (setq slot_hit (if saved_map (_sv_find_slot saved_map sec_name) nil))
            (if slot_hit
          (progn
            (setq col_x     (+ anchor_x (nth 1 slot_hit)))
            (setq curr_y    (+ anchor_y (nth 2 slot_hit)))
            (setq tbl_top_y (+ anchor_y (nth 3 slot_hit)))
            (setq used_auto T)
          )
          (if (and fb_cols fb_rows)
            (progn
              (setq area_num (_sv_extract_num sec_name))
              (if (and area_num (> area_num 0))
                (progn
                  (setq rel_idx (- area_num first_num))
                  (if (>= rel_idx 0)
                    (progn
                      (setq ci (fix (/ rel_idx per_col)))
                      (setq ri (rem rel_idx per_col))
                      (if (and (< ci (length fb_cols)) (< ri (length fb_rows)))
                        (progn
                          (setq unit_code (getvar "INSUNITS"))
                          (setq fb_unit_scale
                            (cond
                              ((= unit_code 4) 25.4)
                              ((= unit_code 5) 2.54)
                              ((= unit_code 6) 0.0254)
                              (T 1.0)
                            )
                          )
                          (setq col_x     (nth ci fb_cols))
                          (setq tbl_top_y (nth ri fb_rows))
                          (setq curr_y    (+ tbl_top_y (* 5.5 fb_unit_scale)))
                          (setq used_auto T)
                        )
                      )
                    )
                  )
                )
              )
            )
          )
        )
          )
        )
        (if (not used_auto)
          (progn
            (princ (strcat "\nCould not auto-locate " sec_name "."))
            (setq ins_pt (getpoint (strcat "\nClick insertion point for " sec_name ": ")))
            (if (not ins_pt) (setq ins_pt (list col_x curr_y 0.0)))
            (setq col_x (car ins_pt))
            (setq curr_y (cadr ins_pt))
          )
        )
        )
      )
      (progn
        (setq row_idx (rem idx per_col))
        ;; Start new column after per_col sections
        (if (and (> idx 0) (= row_idx 0))
          (progn
            (setq col_x (+ col_x (* max_col_w 1.15)))
            (setq curr_y (cadr ins_pt))
            (setq max_col_w 0.0)
          )
        )
        ;; Lock row Y to match Column 1 so every row across all columns aligns horizontally
        (if (< row_idx (length row_ys))
          (setq curr_y (nth row_idx row_ys))
          (setq row_ys (append row_ys (list curr_y)))
        )
      )
    )

    (princ (strcat "\nInserting " sec_name " (" (itoa (1+ idx)) " of " (itoa (length items)) ", " srange ") [X=" (rtos col_x 2 2) ", Y=" (rtos curr_y 2 2) "]..."))

    ;; 1. Insert & explode section visualization centered at col_x
    (setq prev_last (entlast))
    (vl-cmdf "._-INSERT" dxf_file (list col_x curr_y 0.0) 1 1 0)
    (setq new_last (entlast))
    (if (and new_last (not (equal new_last prev_last)))
      (vl-cmdf "._EXPLODE" new_last)
    )

    ;; Measure actual inserted visualization bounds
    (setq bnd (_sv_ent_bounds_after prev_last))
    (setq viz_w (- (nth 2 bnd) (nth 0 bnd)))
    (setq viz_h (- (nth 3 bnd) (nth 1 bnd)))
    (if (> viz_w max_col_w) (setq max_col_w viz_w))
    (if (< (nth 0 bnd) grid_minx) (setq grid_minx (nth 0 bnd)))
    (if (> (nth 3 bnd) grid_maxy) (setq grid_maxy (nth 3 bnd)))

    ;; Compute table top Y
    (setq gap_y (* viz_h 0.20))
    (if (not used_auto)
      (progn
        (setq tbl_top_y (- (nth 1 bnd) gap_y))
        (if (not (and areas_list (= place_mode "Auto-locate")))
          (if (< row_idx (length row_tbl_ys))
            (setq tbl_top_y (nth row_idx row_tbl_ys))
            (setq row_tbl_ys (append row_tbl_ys (list tbl_top_y)))
          )
        )
      )
    )
    (setq top_mid (list col_x tbl_top_y 0.0))

    ;; 2. Insert linked DataLink ACAD_TABLE directly beneath this section
    (vl-cmdf "._SECVIZ_TABLE_ONE" xlsx_file srange top_mid bounds_file)

    (setq tbl_w 0.0 tbl_h 0.0 tbl_bot (cadr top_mid))
    (if (findfile bounds_file)
      (progn
        (setq f (open bounds_file "r"))
        (setq b_line (read-line f))
        (close f)
        (if b_line
          (progn
            (setq b_parts (_sv_split b_line ","))
            (setq tbl_w   (atof (nth 0 b_parts)))
            (setq tbl_h   (atof (nth 1 b_parts)))
            (setq tbl_bot (atof (nth 2 b_parts)))
          )
        )
        (vl-file-delete bounds_file)
      )
      (if (= idx 0)
        (alert (strcat
          "SECVIZ could not create the linked Excel table.\n\n"
          "Quick checklist:\n"
          "1. Close AutoCAD and double-click Build_SECVIZ_DLL.bat on this PC (required for AutoCAD 2025+ or a new PC).\n"
          "2. Right-click SecVizTables.dll > Properties > check Unblock (if downloaded).\n"
          "3. Confirm desktop Microsoft Excel is installed."
        ))
      )
    )
    (if (> tbl_w max_col_w) (setq max_col_w tbl_w))
    (if (< (- col_x (* 0.5 tbl_w)) grid_minx) (setq grid_minx (- col_x (* 0.5 tbl_w))))
    (if (> tbl_top_y grid_maxy) (setq grid_maxy tbl_top_y))

    ;; Stamp invisible XDATA tag on this section's tray & table for future in-place Auto-locate
    (_sv_tag_after prev_last sec_name (- curr_y tbl_top_y))
    (if do_nudge
      (progn
        (setq new_grp_ents (_sv_ents_after prev_last))
        (setq full_bnd (_sv_ent_bounds_after prev_last))
        (setq nudge_groups
          (cons
            (list
              (strcase (vl-string-trim " \t" sec_name))
              (_sv_extract_num sec_name)
              col_x curr_y tbl_top_y
              (nth 0 full_bnd) (nth 1 full_bnd) (nth 2 full_bnd) (nth 3 full_bnd)
              new_grp_ents
            )
            nudge_groups
          )
        )
      )
    )

    ;; Track exact placed coordinates when running All mode
    (if (not areas_list)
      (setq placed_abs (append placed_abs (list (list sec_name col_x curr_y tbl_top_y row_idx))))
    )

    ;; Tallest-row-wins Y advance for grid modes (nudges lower rows down if Col 2+ is taller)
    (if (not (and areas_list (= place_mode "Auto-locate")))
      (progn
        (setq req_next_y (- tbl_bot (* viz_h 1.1)))
        (if (< row_idx (length row_next_ys))
          (if (< req_next_y (nth row_idx row_next_ys))
            (progn
              (setq shift_dy (- req_next_y (nth row_idx row_next_ys)))
              (setq row_next_ys (_sv_shift_list_after row_next_ys row_idx shift_dy))
              (setq row_ys      (_sv_shift_list_after row_ys      (1+ row_idx) shift_dy))
              (setq row_tbl_ys  (_sv_shift_list_after row_tbl_ys  (1+ row_idx) shift_dy))
              (foreach pr_entry placed_rows
                (if (> (car pr_entry) row_idx)
                  (_sv_move_list_dy (cdr pr_entry) shift_dy)
                )
              )
              (if placed_abs
                (setq placed_abs
                  (mapcar
                    '(lambda (pa)
                       (if (and (>= (length pa) 5) (> (nth 4 pa) row_idx))
                         (list (nth 0 pa) (nth 1 pa) (+ (nth 2 pa) shift_dy) (+ (nth 3 pa) shift_dy) (nth 4 pa))
                         pa
                       )
                     )
                    placed_abs
                  )
                )
              )
              (setq curr_y req_next_y)
            )
            (setq curr_y (nth row_idx row_next_ys))
          )
          (progn
            (setq row_next_ys (append row_next_ys (list req_next_y)))
            (setq curr_y req_next_y)
          )
        )
        (setq placed_rows (append placed_rows (list (cons row_idx (_sv_ents_after prev_last)))))
      )
    )

    (if (findfile dxf_file) (vl-file-delete dxf_file))
    (setq idx (1+ idx))
  )

  ;; Isolated Silent Pair-Nudge re-layout (ONLY when new Print_Area inserted into XDATA grid)
  (if (and do_nudge nudge_groups)
    (progn
      (_sv_relayout_groups nudge_groups nudge_orig_x nudge_orig_y nudge_per_col)
      (princ (strcat "\nNudged and aligned " (itoa (length nudge_groups)) " Print_Area(s) into updated grid order."))
    )
  )

  ;; Persist exact relative grid map inside the DWG after running All
  (if (and (not areas_list) placed_abs (< grid_minx 1e90) (> grid_maxy -1e90))
    (progn
      (_sv_save_grid_map grid_minx grid_maxy placed_abs)
      (vlax-ldata-put "SECVIZ" "PER_COL" per_col)
      (princ (strcat "\nSaved exact grid map for " (itoa (length placed_abs)) " Print_Area(s) in this DWG (ready for Auto-locate)."))
    )
  )

  (if (findfile manifest_file) (vl-file-delete manifest_file))
  (princ (strcat "\nDone! Inserted " (itoa (length items)) " section(s) with linked tables."))

  (if undo_open
    (progn
      (vl-catch-all-apply 'vla-EndUndoMark (list acad_doc))
      (setq undo_open nil)
    )
  )
  (if old_os (setvar "OSMODE" old_os))
  (setvar "CMDECHO" old_cmd)
  (princ)
)

(defun c:SECVIZ    () (_sv_run_main nil))
(defun c:VIZALL    () (_sv_run_main "All"))
(defun c:VIZSINGLE () (_sv_run_main "Single"))
(defun c:VIZBATCH  () (_sv_run_main "Batch"))
(defun c:VIZRANGE  () (_sv_run_main "Range"))

(princ "\nSECVIZ loaded. Commands: SECVIZ | VIZALL | VIZSINGLE | VIZBATCH | VIZRANGE")
(princ)
