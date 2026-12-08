

# ---------------------------------------------------------------------------
# 2. Required Fields, Duplicate Detection & Stage E-F Splitter
# ---------------------------------------------------------------------------

def _build_duplicate_key(row: Dict[str, str], preset_name: str) -> str:
    """Build a normalized fingerprint to detect repeated lines or records."""
    name = (row.get("full_name") or "").strip().lower()
    email = (row.get("email") or "").strip().lower()
    phone = re.sub(r"\D", "", row.get("phone") or "")
    contact = (row.get("contact_value") or "").strip().lower()
    order_id = (row.get("order_id") or "").strip().lower()
    inv_no = (row.get("invoice_number") or "").strip().lower()
    amount = (row.get("amount") or "").strip().lower()
    date_val = (row.get("date") or "").strip().lower()
    title = (row.get("record_title") or "").strip().lower()
    notes = (row.get("notes") or "").strip().lower()

    if preset_name == "Customer & Lead List":
        key_parts = [name, email or phone or contact]
    elif preset_name == "Orders & Bills":
        key_parts = [order_id, amount, date_val]
    elif preset_name == "Invoices & Payments":
        key_parts = [inv_no, amount, date_val]
    else:
        key_parts = [title or name or order_id or inv_no, contact or amount or notes]

    joined = "|".join(p for p in key_parts if p)
    return joined


class RecordValidator:
    """Stages E & F: Checks rules and separates items into Clean & Ready vs. Needs Checking."""

    def __init__(
        self,
        preset_name: str = "General Records",
        check_amounts: bool = True,
        check_dates: bool = True,
        check_contacts: bool = True,
        flag_duplicates: bool = True,
    ) -> None:
        self.preset_name = preset_name
        self.ruleset: PresetRuleSet = get_preset_ruleset(preset_name)
        self.check_amounts = bool(check_amounts)
        self.check_dates = bool(check_dates)
        self.check_contacts = bool(check_contacts)
        self.flag_duplicates = bool(flag_duplicates)

    def evaluate_record(
        self,
        record: ExtractedRecord,
        seen_keys: Set[str],
    ) -> EvaluatedRecord:
        """Evaluate one normalized ExtractedRecord and assign its bucket."""
        row: Dict[str, str] = {col: "" for col in OUTPUT_COLUMNS}
        for col in OUTPUT_COLUMNS:
            row[col] = scrub_text((record.canonical_fields or {}).get(col, "")).strip()
        row["source_file"] = scrub_text(record.source_file or row["source_file"])
        row["source_row"] = scrub_text(record.source_row or row["source_row"])

        findings: List[ValidationFinding] = []

        # 1. Check preset required fields
        for req_field in self.ruleset.required_fields:
            if req_field == "contact_value":
                if not self.check_contacts:
                    continue
                if not (row.get("contact_value") or row.get("email") or row.get("phone")):
                    findings.append(
                        ValidationFinding(
                            rule_code="MISSING_REQUIRED_FIELD",
                            plain_reason="Missing contact details (phone or email).",
                            field_name="contact_value",
                        )
                    )
            else:
                val = (row.get(req_field) or "").strip()
                if not val:
                    findings.append(
                        ValidationFinding(
                            rule_code="MISSING_REQUIRED_FIELD",
                            plain_reason=f"Missing {_field_label(req_field)}.",
                            field_name=req_field,
                        )
                    )

        # 2. Check contact/email/phone format
        findings.extend(_check_contact_and_email(row, check_contacts=self.check_contacts))

        # 3. Check amount rules
        findings.extend(
            _check_amount(
                raw_amount=row.get("amount", ""),
                ruleset=self.ruleset,
                check_amounts=self.check_amounts,
            )
        )

        # 4. Check date rules
        findings.extend(
            _check_date(
                raw_date=row.get("date", ""),
                ruleset=self.ruleset,
                check_dates=self.check_dates,
            )
        )

        # 5. Check low-confidence extraction warning
        if record.low_confidence and not findings:
            findings.append(
                ValidationFinding(
                    rule_code="UNCLEAR_TEXT_LINE",
                    plain_reason="Text line could not be matched cleanly to standard fields.",
                    severity="warning",
                )
            )

        # 6. Check duplicate entries
        if self.flag_duplicates:
            dup_key = _build_duplicate_key(row, self.preset_name)
            if dup_key:
                if dup_key in seen_keys:
                    findings.append(
                        ValidationFinding(
                            rule_code="DUPLICATE_ENTRY",
                            plain_reason="Looks like a duplicate of an earlier item in this batch.",
                        )
                    )
                else:
                    seen_keys.add(dup_key)

        bucket = "needs_checking" if findings else "clean_ready"
        evaluated = EvaluatedRecord(
            record_id=record.record_id,
            source_file=row["source_file"],
            source_row=row["source_row"],
            bucket=bucket,
            data=row,
            findings=findings,
        )
        evaluated.compute_why_flagged()
        return evaluated

    def evaluate_all(
        self,
        records: List[ExtractedRecord],
        failed_sources: Optional[List[Tuple[str, str]]] = None,
        cancel_callback: Optional[Callable[[], bool]] = None,
    ) -> Tuple[List[Dict[str, str]], List[Dict[str, str]], Dict[str, int]]:
        """Evaluate all records and isolated failed sources into clean_rows, problem_rows, and reason_counts."""
        clean_rows: List[Dict[str, str]] = []
        problem_rows: List[Dict[str, str]] = []
        reason_counts: Dict[str, int] = {}
        seen_keys: Set[str] = set()

        # First isolate any unreadable/corrupted/empty sources directly into Needs Checking
        for src_name, err_reason in (failed_sources or []):
            if cancel_callback and cancel_callback():
                break
            clean_src = scrub_text(src_name) or "Uploaded File"
            clean_reason = scrub_text(err_reason) or "Could not read this file cleanly."
            prob_item: Dict[str, str] = {col: "" for col in OUTPUT_COLUMNS}
            prob_item["source_file"] = clean_src
            prob_item["source_row"] = "file_level"
            prob_item["record_title"] = clean_src
            prob_item["notes"] = clean_reason
            prob_item["Why It Was Flagged"] = clean_reason
            problem_rows.append(prob_item)
            reason_counts[clean_reason] = reason_counts.get(clean_reason, 0) + 1

        for rec in records or []:
            if cancel_callback and cancel_callback():
                break
            ev = self.evaluate_record(rec, seen_keys=seen_keys)
            if ev.bucket == "clean_ready":
                clean_rows.append(dict(ev.data))
            else:
                item_with_reason = dict(ev.data)
                why_text = ev.why_flagged or "Flagged for checking."
                item_with_reason["Why It Was Flagged"] = why_text
                problem_rows.append(item_with_reason)

                unique_reasons: List[str] = []
                for f in ev.findings:
                    r_txt = (f.plain_reason or "").strip()
                    if r_txt and r_txt not in unique_reasons:
                        unique_reasons.append(r_txt)
                if not unique_reasons:
                    unique_reasons = [why_text]

                for r_txt in unique_reasons:
                    reason_counts[r_txt] = reason_counts.get(r_txt, 0) + 1

        return clean_rows, problem_rows, reason_counts

  

# ---------------------------------------------------------------------------
# Stage G Router Class
# ---------------------------------------------------------------------------

class ActionRouter:
    """Stage G router that decides next-step handling for clean vs. flagged items."""

    def __init__(self, preset_name: str = "General Records") -> None:
        self.preset_name = preset_name

    def route_batch(
        self,
        clean_count: int,
        problem_count: int,
        stopped_early: bool = False,
        reason_counts: Optional[Dict[str, int]] = None,
    ) -> RoutingOutcome:
        """Compute and return the RoutingOutcome for the current batch."""
        return build_routing_outcome(
            preset_name=self.preset_name,
            clean_count=clean_count,
            problem_count=problem_count,
            stopped_early=stopped_early,
            reason_counts=reason_counts,
        )
