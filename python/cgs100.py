"""
CGS100 - Service Examen DR (Benefit Examination Service)
Converted from COBOL: Batch/CGS100.COB

Entry-point service that:
  1. Receives a benefit calculation request for a claimant (dossier)
  2. Handles period splitting across the 2001/2002 boundary (Euro changeover)
  3. Dispatches to CGS101 (the benefit-type dispatcher)

COBOL call signature:
    CALL 'CGS100' USING DFHCOMMAREA (= S100-CGS100R) WAZIS

External dependencies stubbed here (convert separately):
  - CGS101  : benefit-type dispatcher
  - CQOMCM  : performance monitoring module
  - CDZZ0   : TP/IO interface (not used in CGS100's active code)
"""

from __future__ import annotations

import logging
from dataclasses import dataclass, field
from enum import Enum
from typing import Optional

logger = logging.getLogger(__name__)

# ---------------------------------------------------------------------------
# Constants
# ---------------------------------------------------------------------------

# Date boundary for Euro changeover (France, 1 Jan 2002), stored as YYYYMMDD
EURO_BOUNDARY_DATE = 20020101
PRE_EURO_END_DATE  = 20011231

# Maximum entries in the PMVT-2 month table (LT-IX-AZIS-PMVT-2-MAX)
MAX_PMVT2_ENTRIES = 25


# ---------------------------------------------------------------------------
# Enumerations
# ---------------------------------------------------------------------------

class TraitementType(str, Enum):
    """
    S100-CORGTR: treatment (calculation) type.
    These drive which calculation path CGS101 will select.
    """
    DRT_POTENTIEL  = 'DP'  # Droit potentiel
    ECHEANCE       = 'EC'  # Échéance
    DRT_REEL       = 'DR'  # Droit réel
    PRELUDE        = 'PR'  # Prélude
    SIMULATION     = 'SI'  # Simulation
    RENOUVELLEMENT = 'RA'  # Renouvellement APL
    EF             = 'EF'
    DRT_EF         = 'RE'  # Droit EF


class AppProcStatus(int, Enum):
    """AS-APPL-PROC-STATUS: application processing status."""
    OK        = 0
    FLD_ERROR = 1  # Field validation error
    REL_ERROR = 2  # Relational validation error
    INF_ERROR = 3  # Info error


# ---------------------------------------------------------------------------
# Data structures (LINKAGE SECTION)
# ---------------------------------------------------------------------------

@dataclass
class ServiceEntrance:
    """
    S100-C1ENTSRV — service identification block.
    Identifies the calling service and its context.
    """
    lgserv:  str = ''   # PIC X(5)  — service code length
    pisrvc:  str = ''   # PIC X(12) — service ID
    crtsrv:  str = ''   # PIC X(2)  — service return code
    pintrv:  str = ''   # PIC X(1)  — intervention indicator
    lgpfix:  str = ''   # PIC X(3)  — fixed-part length
    loccur:  str = ''   # PIC X(4)  — occurrence count
    nocuti:  str = ''   # PIC X(3)  — current occurrence number
    nttocu:  str = ''   # PIC X(3)  — total occurrences
    idorga:  str = ''   # PIC X(5)  — organisation ID
    applext: str = ''   # PIC X(1)  — external application flag
    ind32k:  str = ''   # PIC X(1)  — 32K indicator
    pvrser:  str = ''   # PIC X(2)  — service version


@dataclass
class TechApp:
    """
    S100-CQTECAPP — technical application block.
    Carries cross-cutting technical metadata and output error codes.
    """
    piocde: str = ''   # PIC X(28) — IO operation code
    ztypap: str = ''   # PIC X(1)  — app type: 'B'=batch, 'T'=TP, 'A'=both
    zdsvcm: str = ''   # PIC X(1)  — DSV mode: 'V'=DSV, 'C'=DSC, 'M'=DSM
    zfonct: str = ''   # PIC X(3)  — function code (e.g. 'DEU' for split period)
    crtsrv: str = ''   # PIC X(2)  — service return code (output)
    cabend: str = ''   # PIC X(4)  — abend code (output)
    tabend: str = ''   # PIC X(1)  — abend type (output)
    zapplt: str = ''   # PIC X(8)  — application name
    ndomat: int = 0    # PIC S9(7) COMP-3 — dossier (claimant file) number

    @property
    def is_batch(self) -> bool:
        return self.ztypap == 'B'

    @property
    def has_error(self) -> bool:
        """True when CGS101 (or a sub-module) returned an error."""
        return bool(self.cabend.strip()) or bool(self.tabend.strip())


@dataclass
class CGS100UserData:
    """
    S100-CGS100U — calculation-specific user data for CGS100.

    Dates are stored as YYYYMMDD integers (PIC S9(9) COMP-3 in COBOL),
    matching the original numeric comparison semantics exactly.
    """
    corgtr:  str = ''  # PIC X(2)  — treatment type (see TraitementType)
    esessi:  int = 0   # PIC S9(9) COMP-3 — session start date (YYYYMMDD)
    hsessi:  int = 0   # PIC S9(7) COMP-3 — session start time (HHMMSSH)
    eliqui:  int = 0   # PIC S9(9) COMP-3 — liquidation start date (YYYYMMDD)
    hliqui:  int = 0   # PIC S9(7) COMP-3 — liquidation start time (HHMMSSH)
    eptaex:  int = 0   # PIC S9(9) COMP-3 — mouvement period start (YYYYMMDD)
    fptaex:  int = 0   # PIC S9(9) COMP-3 — mouvement period end   (YYYYMMDD)

    @property
    def traitement_type(self) -> Optional[TraitementType]:
        try:
            return TraitementType(self.corgtr)
        except ValueError:
            return None


@dataclass
class CGS100Request:
    """
    DFHCOMMAREA / S100-CGS100R — full service request message.
    This is the primary in/out buffer passed between CGS100 and CGS101.
    """
    service:  ServiceEntrance = field(default_factory=ServiceEntrance)
    tech_app: TechApp         = field(default_factory=TechApp)
    user:     CGS100UserData  = field(default_factory=CGS100UserData)


@dataclass
class Pmvt2Entry:
    """
    One entry in the AZIS PMVT-2 month table (AZIS-TAB-PMVT-2).

    COBOL flags:
      AZIS-FL-PMVT-2-PAS-A-FAIRE → a_faire = False
      AZIS-FL-PMVT-2-A-FAIRE     → a_faire = True
    """
    mois:    int  = 0      # YYYYMMDD — first day of this month
    a_faire: bool = False  # True = this month still needs processing


@dataclass
class Wazis:
    """
    WAZIS — supplementary information zone (500 bytes in COBOL).

    Passed alongside the main request to carry error details and
    the PMVT-2 month table used to track multi-month recalculations.

    Only the fields actively used by CGS100 are represented here;
    the full AZIS structure will grow as other modules are converted.
    """
    d4a2mj:    int  = 0    # PIC S9(9) COMP-3 — reference date
    erreur:    str  = ''   # PIC X(93) — error information blob

    # AZIS regulation flags
    rg_pmvt_1: bool = False  # AZIS-FL-RG-PMVT-1: processing first PMVT
    rg_pmvt_2: bool = False  # AZIS-FL-RG-PMVT-2: processing second PMVT

    # PMVT-2 month table (up to MAX_PMVT2_ENTRIES entries)
    pmvt_2: list[Pmvt2Entry] = field(default_factory=list)


# ---------------------------------------------------------------------------
# External service interfaces (stubs — replace as each module is converted)
# ---------------------------------------------------------------------------

class PerformanceMonitor:
    """
    Stub for CQOMCM — performance/consumption measurement module.
    Called on entry ('A'), on IO ('I'/'J'), and on exit ('X'/'E').
    """
    def record(self, phase: str, program: str) -> None:
        logger.debug("PERF [%s] %s", phase, program)


class CGS101Service:
    """Stub for CGS101 — benefit-type dispatcher (not yet converted)."""
    def call(self, request: CGS100Request, wazis: Wazis) -> None:
        raise NotImplementedError(
            "CGS101 has not been converted yet. "
            "Implement CGS101Service.call() once cgs101.py is ready."
        )


# ---------------------------------------------------------------------------
# Date helpers (COBOL YYYYMMDD integer arithmetic)
# ---------------------------------------------------------------------------

def _to_yyyymm(yyyymmdd: int) -> int:
    """Extract YYYYMM from a YYYYMMDD integer."""
    return yyyymmdd // 100


def _add_month(yyyymm: int) -> int:
    """Increment a YYYYMM integer by one calendar month."""
    year, month = divmod(yyyymm, 100)
    month += 1
    if month > 12:
        month = 1
        year += 1
    return year * 100 + month


def _first_of_month(yyyymm: int) -> int:
    """Return YYYYMM01 (first day of the given month)."""
    return yyyymm * 100 + 1


# ---------------------------------------------------------------------------
# CGS100 service
# ---------------------------------------------------------------------------

class CGS100:
    """
    CGS100 — Benefit Examination Service shell.

    Paragraph mapping (COBOL → Python):
      S0000-MAINLINE              → run()
      S0500-HOUSEKEEPING          → _housekeeping()
      A0600-HOUSEKEEPING          → _init_application()
      S1000-PROCESS-REQUEST-ID    → (delegated inside run)
      S3000-PROCESS-ROUTINE       → (delegated inside run)
      A5000-PROCESS-DATA          → (driven by _init_application)
      A9900-TRT-PMVT              → _process_pmvt()
      A9900-APPEL-CGS100          → _call_cgs101()
      A9900-TRAIT-PMVT-A-CHEVAL   → _process_straddling_period()
      A9600-WRAP-UP               → _wrap_up()  [no-op]
      S9800-EXIT-PROGRAM          → (return from run())
      AA001-APPEL-PERF            → _perf.record()
      A5500-CALL-CGS101           → _cgs101.call()

    Usage:
        service = CGS100(cgs101=MyCGS101(), perf=MyPerfMonitor())
        service.run(request, wazis)
    """

    PROGRAM_NAME = 'CGS100'

    def __init__(
        self,
        cgs101: CGS101Service,
        perf: Optional[PerformanceMonitor] = None,
    ) -> None:
        self._cgs101 = cgs101
        self._perf   = perf or PerformanceMonitor()
        self._status = AppProcStatus.OK

    # ------------------------------------------------------------------
    # S0000-MAINLINE
    # ------------------------------------------------------------------

    def run(self, request: CGS100Request, wazis: Wazis) -> None:
        """
        S0000-MAINLINE — top-level entry point.

        Flow:
          housekeeping → (if OK) process → wrap-up → exit
        """
        self._perf.record('A', self.PROGRAM_NAME)  # entry phase

        self._housekeeping(request, wazis)

        if self._status == AppProcStatus.OK:
            # S1000 → S3000 → A4000/A4500/A5000 are all pass-through
            # in CGS100; the real work happens inside _housekeeping via
            # _init_application → _process_pmvt.
            pass

        self._wrap_up()
        self._perf.record('X', self.PROGRAM_NAME)  # exit phase

    # ------------------------------------------------------------------
    # S0500-HOUSEKEEPING / A0600-HOUSEKEEPING
    # ------------------------------------------------------------------

    def _housekeeping(self, request: CGS100Request, wazis: Wazis) -> None:
        """S0500-HOUSEKEEPING: reset status, then run application init."""
        self._status = AppProcStatus.OK
        self._perf.record('A', self.PROGRAM_NAME)
        self._init_application(request, wazis)

    def _init_application(self, request: CGS100Request, wazis: Wazis) -> None:
        """
        A0600-HOUSEKEEPING: initialise application data and drive processing.

        Steps:
          1. Set AZIS PMVT-1 regulation flag.
          2. Build the PMVT-2 month table (one entry per month in the
             movement period [eptaex .. fptaex]).
          3. First pass: process the movement period.
          4. If a second-pass month exists (a_faire=True) and the first
             pass succeeded, do a second pass.
          5. Restore original dates and return to caller.
        """
        user = request.user

        wazis.rg_pmvt_1 = True

        # Initialise PMVT-2 table: entry 1 = eptaex itself, flag=PAS_A_FAIRE
        wazis.pmvt_2 = self._build_pmvt2_table(user.eptaex, user.fptaex)

        # First PMVT pass
        self._process_pmvt(request, wazis)

        # Second PMVT pass: only if there is a month still marked
        # a_faire=True and the first pass returned without error.
        second_entry = next(
            (e for e in wazis.pmvt_2 if e.a_faire),
            None,
        )
        if second_entry is not None and not request.tech_app.has_error:
            logger.debug(
                "CGS100: second PMVT pass for month %d (dossier %d)",
                second_entry.mois,
                request.tech_app.ndomat,
            )
            wazis.rg_pmvt_2 = True
            self._process_pmvt(request, wazis)

    @staticmethod
    def _build_pmvt2_table(eptaex: int, fptaex: int) -> list[Pmvt2Entry]:
        """
        Build the AZIS PMVT-2 month table.

        Produces one entry per calendar month from eptaex to fptaex
        (up to MAX_PMVT2_ENTRIES).  All entries start as a_faire=False
        (AZIS-FL-PMVT-2-PAS-A-FAIRE).

        COBOL loop equivalent (A0600-HOUSEKEEPING lines ~2090-2115):
          MOVE S100-EPTAEX TO AZIS-PMVT-2-MOIS(1) / SET PAS-A-FAIRE(1)
          PERFORM ... UNTIL current_month = end_month OR table full
              ADD 1 month; store next entry; SET PAS-A-FAIRE
          END-PERFORM
        """
        table: list[Pmvt2Entry] = []

        current_yyyymm = _to_yyyymm(eptaex)
        end_yyyymm     = _to_yyyymm(fptaex)

        # First entry is eptaex itself
        table.append(Pmvt2Entry(mois=eptaex, a_faire=False))

        while current_yyyymm != end_yyyymm and len(table) < MAX_PMVT2_ENTRIES:
            current_yyyymm = _add_month(current_yyyymm)
            table.append(Pmvt2Entry(
                mois=_first_of_month(current_yyyymm),
                a_faire=False,
            ))

        return table

    # ------------------------------------------------------------------
    # A9900-TRT-PMVT
    # ------------------------------------------------------------------

    def _process_pmvt(self, request: CGS100Request, wazis: Wazis) -> None:
        """
        A9900-TRT-PMVT — process the movement period (PMVT).

        The original COBOL condition (lines 2150-2155):

            IF S100-EPTAEX >= 20020101
            OR S100-FPTAEX <= 20011231
                PERFORM A9900-APPEL-CGS100        ← single call
            ELSE
                PERFORM A9900-TRAIT-PMVT-A-CHEVAL ← split call
            END-IF

        In other words: if the whole period is on ONE side of the
        Euro boundary, make a single call.  If it straddles the
        boundary, split into two sub-calls.
        """
        user = request.user

        if (
            user.eptaex >= EURO_BOUNDARY_DATE
            or user.fptaex <= PRE_EURO_END_DATE
        ):
            self._call_cgs101(request, wazis)
        else:
            self._process_straddling_period(request, wazis)

    # ------------------------------------------------------------------
    # A9900-APPEL-CGS100 → A5500-CALL-CGS101
    # ------------------------------------------------------------------

    def _call_cgs101(self, request: CGS100Request, wazis: Wazis) -> None:
        """
        A9900-APPEL-CGS100 / A5500-CALL-CGS101:
        Delegate the (possibly adjusted) request to CGS101.

        COBOL equivalent (line 2623):
            CALL 'CGS101' USING S100-CGS100R WAZIS.
        """
        logger.debug(
            "CGS100 → CGS101: dossier=%d period=%d-%d type=%s",
            request.tech_app.ndomat,
            request.user.eptaex,
            request.user.fptaex,
            request.user.corgtr,
        )
        self._perf.record('I', self.PROGRAM_NAME)   # before IO
        self._cgs101.call(request, wazis)
        self._perf.record('J', self.PROGRAM_NAME)   # after IO

    # ------------------------------------------------------------------
    # A9900-TRAIT-PMVT-A-CHEVAL
    # ------------------------------------------------------------------

    def _process_straddling_period(
        self,
        request: CGS100Request,
        wazis: Wazis,
    ) -> None:
        """
        A9900-TRAIT-PMVT-A-CHEVAL — handle a movement period that
        straddles the 2001-12-31 / 2002-01-01 boundary.

        The original period [eptaex_orig .. fptaex_orig] is split:
          Pass 1: [eptaex_orig    .. 20011231]
          Pass 2: [20020101       .. fptaex_orig]  (only if pass 1 ok)

        After both passes the original dates are restored.

        COBOL equivalent (lines 2225-2262).
        """
        user = request.user
        orig_eptaex = user.eptaex
        orig_fptaex = user.fptaex

        # Pass 1: pre-Euro sub-period
        user.eptaex = orig_eptaex
        user.fptaex = PRE_EURO_END_DATE
        request.tech_app.zfonct = 'DEU'
        logger.debug(
            "CGS100: straddling split pass 1 — period %d-%d",
            user.eptaex, user.fptaex,
        )
        self._call_cgs101(request, wazis)

        # Pass 2: post-Euro sub-period (only if pass 1 returned cleanly)
        if not request.tech_app.has_error:
            user.eptaex = EURO_BOUNDARY_DATE
            user.fptaex = orig_fptaex
            request.tech_app.zfonct = 'DEU'
            logger.debug(
                "CGS100: straddling split pass 2 — period %d-%d",
                user.eptaex, user.fptaex,
            )
            self._call_cgs101(request, wazis)

        # Restore original dates regardless of outcome
        user.eptaex = orig_eptaex
        user.fptaex = orig_fptaex

    # ------------------------------------------------------------------
    # A9600-WRAP-UP / S9500-WRAP-UP
    # ------------------------------------------------------------------

    def _wrap_up(self) -> None:
        """A9600-WRAP-UP: no cleanup needed in CGS100 (empty in COBOL)."""
        pass
