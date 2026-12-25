btn_recalc = ttk.Button(left_btns, text="Neuberechnung öffnen…", command=self._open_recalc)
        btn_recalc.pack(side=tk.LEFT, padx=(0, 6))
        self._register_write(btn_recalc)

        btn_prod_db = ttk.Button(
            left_btns,
            text="Produkt-DB",
            command=lambda: self._open_recalc("catalog"),
        )
        btn_prod_db.pack(side=tk.LEFT, padx=(0, 6))
        self._register_write(btn_prod_db)

        actions_btn = ttk.Menubutton(left_btns, text="Aktionen")
        actions_menu = tk.Menu(actions_btn, tearoff=False)
        actions_menu.add_command(label="Geänderte vormerken", command=self._stage_changed)
        actions_menu.add_command(label="Markierte vormerken", command=self._stage_selected)
        actions_menu.add_command(label="Auswahl leeren", command=self._clear_buffer)
        actions_menu.add_separator()
        actions_menu.add_command(label="Produkt-DB…", command=lambda: self._open_recalc("catalog"))
        actions_menu.add_command(label="PG / DG-Gruppen verwalten…", command=lambda: self._open_recalc("groups"))
        actions_menu.add_command(label="MwSt.-Sätze verwalten…", command=lambda: self._open_recalc("vat"))
        actions_menu.add_separator()
        actions_menu.add_command(label="Neu laden", command=self.reload_data)
        actions_btn["menu"] = actions_menu
        actions_btn.pack(side=tk.LEFT)
        self._register_write(actions_btn)
