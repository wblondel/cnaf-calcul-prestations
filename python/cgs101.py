"""
CGS101 - GESDRO: Gestion des Droits (Benefit Rights Calculation Engine)
Converted from COBOL: Batch/CGS101.COB (212,200 lines)

CGS101 is the core calculation engine. It:
  1. Maps the incoming request into its internal LKMO working record
  2. Runs a month-by-month loop over the study period
  3. Each month: loads parameters, analyses situation (CGSITMAK),
     initialises monthly tables, processes the benefit canvas (CGZZZAK),
     calls the appropriate CGM* worker module (CGMOPEAK dispatcher),
     and writes results back to the database (CGM130)
  4. Returns updated S100-CGS100R / WAZIS to the caller (CGS100)

COBOL call signature:
    CALL 'CGS101' USING DFHCOMMAREA (= S100-CGS100R) WAZIS

Inlined copybooks translated here:
  CGS101A   - application paragraphs (housekeeping, main loop, canvas)
  CGMOPEAK  - CGM* module dispatcher (EVALUATE WS-PNMODU)
  CGM110AK  - dedicated wrapper for CGM110
  CGM129AK  - dedicated wrapper for CGM129
  CGM130AK  - dedicated wrapper for CGM130
  CGSITMAK  - monthly situation analysis (stubbed)
  CGZZZAK   - benefit canvas engine (stubbed)
  CMM010AK  - date calculation utilities (stubbed)
  CQRDATAK  - date service wrapper (stubbed)

Stubs are marked with NotImplementedError and a reference to the
originating copybook so they can be filled in progressively.
"""

from __future__ import annotations

import logging
from abc import ABC, abstractmethod
from dataclasses import dataclass, field
from typing import Optional

from cgs100 import (
    AppProcStatus,
    CGS100Request,
    PerformanceMonitor,
    TraitementType,
    Wazis,
)

logger = logging.getLogger(__name__)

# ---------------------------------------------------------------------------
# Constants (from WORKING-STORAGE SECTION literals / LT-* values)
# ---------------------------------------------------------------------------

LT_CONVERSION = 'CONVERSION'   # application name that signals a conversion run
LT_TYPE_TRANS = 'A'            # LKMO-ZTYPAP value for batch-TP combined type
LT_DSM        = 'M'            # LKMO-ZDSVCM default (DSM mode)
LT_NON_100    = ' '            # LKMO-CMETRA initial value
LT_RAPL       = 'RA'           # renouvellement APL treatment code

# CORGTR mapping: when S100-CORGTR is DRT-EF or anything else,
# LKMO-CORGTR is forced to DRT-REEL (COBOL lines 73264-73267).
_CORGTR_PASS_THROUGH = {
    TraitementType.RENOUVELLEMENT,
    TraitementType.DRT_REEL,
    TraitementType.EF,
}


# ---------------------------------------------------------------------------
# LKMO internal working record
# ---------------------------------------------------------------------------

@dataclass
class LkmoService:
    """
    LKMO-SERVICE — internal copy of the service identification / tech fields.
    Populated from S100-CGS100R in A0620-MESSAGE-ENTREE.
    """
    idorga:  str = ''   # PIC X(5)  — organisation ID
    zapplt:  str = ''   # PIC X(8)  — application name
    corgtr:  str = ''   # PIC X(2)  — treatment type (internal, may differ from S100)
    ztypap:  str = ''   # PIC X(1)  — application type
    zdsvcm:  str = ''   # PIC X(1)  — DSV mode
    zfonct:  str = ''   # PIC X(3)  — function code
    crtsrv:  str = ''   # PIC X(2)  — service return code
    cabend:  str = ''   # PIC X(4)  — abend code
    tabend:  str = ''   # PIC X(1)  — abend type
    cmetra:  str = ''   # PIC X(1)  — trace indicator
    pcdret:  int = 0    # service occurrence return code

    @property
    def has_error(self) -> bool:
        return bool(self.cabend.strip()) or bool(self.tabend.strip())

    @property
    def is_batch(self) -> bool:
        return self.ztypap == 'B'

    @property
    def is_ef(self) -> bool:
        return self.corgtr == TraitementType.EF

    @property
    def is_drt_reel(self) -> bool:
        return self.corgtr == TraitementType.DRT_REEL


@dataclass
class LkmoRecord:
    """
    LKMO-RECORD — the master internal working record.

    In COBOL this is a large 01-level group populated from multiple
    inlined copybooks (CGLKMO, CGDOSS1, CGCNVA1, CGSERV1, etc.).
    Only the fields directly referenced in CGS101A are listed here;
    the full structure will be expanded as CGM* modules are converted.
    """
    # From LKMO-SERVICE (copy of request tech fields)
    service: LkmoService = field(default_factory=LkmoService)

    # Key calculation fields (from CGLKMO / CGDOSS1)
    ndomat:  int = 0    # PIC S9(7) COMP-3 — dossier number
    esessi:  int = 0    # PIC S9(9) COMP-3 — session start date (YYYYMMDD)
    hsessi:  int = 0    # PIC S9(7) COMP-3 — session start time
    eliqui:  int = 0    # PIC S9(9) COMP-3 — liquidation start date
    hliqui:  int = 0    # PIC S9(7) COMP-3 — liquidation start time
    eptaex:  int = 0    # PIC S9(9) COMP-3 — study period start (YYYYMMDD)
    fptaex:  int = 0    # PIC S9(9) COMP-3 — study period end   (YYYYMMDD)

    # Internal date of study (changes as the month loop advances)
    db4a2m1: int = 0    # PIC S9(9) COMP-3 — study period start (month loop)
    db4a2m:  int = 0    # PIC S9(9) COMP-3 — study period end   (month loop)

    # Flags
    is_conversion: bool = False   # LS-FL-CONVERSION


@dataclass
class PiloteOperat:
    """
    LS-PILOTE-OPERAT — the large communication buffer passed to every CGM* module.

    In COBOL (CGLAPNT2 copybook) this is an 01-level group containing:
      - CGLBAL0W  : AL0 table management block
      - LKMO-RECORD sub-structures (dossier, canvas, service data)
      - LS-T1 … LS-T22, LS-P2: monthly calculation result tables
      - Many other working areas

    The full content is defined by the individual CGM* modules.
    This class acts as a typed container; add fields as each module is converted.
    """
    lkmo: LkmoRecord = field(default_factory=LkmoRecord)
    # TODO: add LS-T1 … LS-T22, LS-P2, LS-PAC-DONNEES-TAB, etc.
    #       as CGM* modules are converted (each module declares what it reads/writes)


# ---------------------------------------------------------------------------
# CGM* module interface
# ---------------------------------------------------------------------------

class CgmModule(ABC):
    """
    Abstract base for every CGM* worker module.

    COBOL call signature (CGMOPEAK / CGMxxxAK):
        CALL 'CGMxxx' USING LS-PILOTE-OPERAT WAZIS
    """

    @abstractmethod
    def call(self, pilote: PiloteOperat, wazis: Wazis) -> None: ...


# ---------------------------------------------------------------------------
# External service stubs
# ---------------------------------------------------------------------------

class DateService:
    """Stub for CQRDATEB — date calculation service."""
    def get_today(self) -> int:
        raise NotImplementedError("CQRDATEB not yet converted (CQRDATAK)")


class CanvasEngine:
    """
    Stub for CGZZZAK — benefit canvas engine.
    Drives which benefit rule (PELEM/PEGEN) to apply each month
    and returns the next canvas function code.
    """
    def premiere_prestation_debut(self, pilote: PiloteOperat) -> int:
        raise NotImplementedError("CGZZZAK AA000-APPEL-CGZZZAK not yet converted")

    def prestation_generique_suivante(self, pilote: PiloteOperat) -> int:
        raise NotImplementedError("CGZZZAK prestation suivante not yet converted")

    def prestation_elementaire_suivante(self, pilote: PiloteOperat) -> int:
        raise NotImplementedError("CGZZZAK prestation elementaire suivante not yet converted")


class SituationAnalyser:
    """
    Stub for CGSITMAK — monthly situation analysis.
    Reads the claimant's situation for the current month from the database.
    """
    def analyse(self, pilote: PiloteOperat, wazis: Wazis) -> None:
        raise NotImplementedError("CGSITMAK AA000-SIT-PILOTE not yet converted")


class ParameterAccessor:
    """Stub for A8110-ACCES-PARAMETRE — benefit parameter table lookup."""
    def load(self, pilote: PiloteOperat) -> None:
        raise NotImplementedError("A8110-ACCES-PARAMETRE not yet converted")


# ---------------------------------------------------------------------------
# CGS101 engine
# ---------------------------------------------------------------------------

class CGS101:
    """
    CGS101 — GESDRO benefit rights calculation engine.

    Paragraph mapping (COBOL → Python):
      S0000-MAINLINE              → run()
      S0500-HOUSEKEEPING          → _housekeeping()
      A0600-HOUSEKEEPING          → _init_application()
      A0620-MESSAGE-ENTREE        → _map_input_message()
      A7110-PRINCIPAL             → _principal_loop()
      A7110-DATE-DU-JOUR          → _get_today()
      A7112-INIT-MENSUELLES       → _init_monthly()
      A7120-TRAIT-CANEVAS         → _process_canvas()
      A7120-TRAIT-STANDARD-CANEVAS→ _process_standard_canvas()
      A7120-CANEVAS-FN-EXDROIT    → _canvas_fn_exdroit()
      A7200-PROCESS-MAJ-BASE      → _process_db_update()  [calls CGM130, CGM129]
      A7300-CANEVAS-PD            → _canvas_premiere_prestation()
      A7310-CANEVAS-GS            → _canvas_prestation_generique_suivante()
      A7320-CANEVAS-PS            → _canvas_prestation_elementaire_suivante()
      A7500-FN-GENERALE           → _fn_generale()
      A7510-FN-EXAMDROIT          → _fn_examen_droit()
      A7520-FN-VALORISATION       → _fn_valorisation()
      A7525/A7526-PRE-HIERARCHISA → _pre_hierarchisation()
      A7530-FN-HIERARCHISATION    → _fn_hierarchisation()
      A7600-FN-PRESTATIONFICTIVE  → _fn_prestation_fictive()
      A7900-APPEL-DATE            → _appel_date()
      AA000-APPEL-CGMOPE          → _dispatch_cgm_module()  [CGMOPEAK]
      AA000-APPEL-CGM110          → _call_cgm110()  [CGM110AK]
      AA000-APPEL-CGM129          → _call_cgm129()  [CGM129AK]
      AA000-APPEL-CGM130          → _call_cgm130()  [CGM130AK]
      AA000-SIT-PILOTE-CGSITMAK   → _situation_analyser.analyse()
      A8000-ERREUR-*              → _handle_error()
      A8110-ACCES-PARAMETRE       → _parameter_accessor.load()
      A9600-WRAP-UP               → _wrap_up()
      S9800-EXIT-PROGRAM          → (return from run())
      AA001-APPEL-PERF            → _perf.record()
      AA001-APPEL-CQRDATE         → _date_service.get_today()

    Usage:
        engine = CGS101(
            cgm_modules={
                'CGM110': MyCGM110(), 'CGM129': MyCGM129(), ...
            },
            canvas=CanvasEngine(),
            situation=SituationAnalyser(),
            parameters=ParameterAccessor(),
            date_service=DateService(),
            perf=PerformanceMonitor(),
        )
        engine.run(request, wazis)
    """

    PROGRAM_NAME = 'CGS101'

    def __init__(
        self,
        cgm_modules: dict[str, CgmModule],
        canvas: CanvasEngine,
        situation: SituationAnalyser,
        parameters: ParameterAccessor,
        date_service: Optional[DateService] = None,
        perf: Optional[PerformanceMonitor] = None,
    ) -> None:
        self._cgm    = cgm_modules        # CGMOPEAK dispatch registry
        self._canvas = canvas             # CGZZZAK
        self._sit    = situation          # CGSITMAK
        self._params = parameters         # A8110
        self._dates  = date_service or DateService()
        self._perf   = perf or PerformanceMonitor()
        self._status = AppProcStatus.OK
        self._pilote = PiloteOperat()     # shared state for the full calculation run

    # ------------------------------------------------------------------
    # S0000-MAINLINE
    # ------------------------------------------------------------------

    def run(self, request: CGS100Request, wazis: Wazis) -> None:
        """S0000-MAINLINE — top-level entry point."""
        self._perf.record('A', self.PROGRAM_NAME)

        self._housekeeping(request, wazis)

        if self._status == AppProcStatus.OK:
            self._process_request_id(request, wazis)

        self._wrap_up()
        self._perf.record('X', self.PROGRAM_NAME)

    # ------------------------------------------------------------------
    # S0500-HOUSEKEEPING
    # ------------------------------------------------------------------

    def _housekeeping(self, request: CGS100Request, wazis: Wazis) -> None:
        """S0500-HOUSEKEEPING"""
        self._status = AppProcStatus.OK
        self._perf.record('A', self.PROGRAM_NAME)
        self._init_application(request, wazis)

    def _init_application(self, request: CGS100Request, wazis: Wazis) -> None:
        """
        A0600-HOUSEKEEPING: initialise all working-storage tables and
        copy the input message into the LKMO internal record.

        The massive INITIALIZE blocks in the COBOL (LS-T1 … LS-T22, LS-P2,
        LS-PAC-DONNEES-TAB, etc.) translate to resetting self._pilote to a
        fresh PiloteOperat instance.  Specific table initialisations will be
        added here as CGM* modules are converted and their table fields
        are added to PiloteOperat.
        """
        # Reset the pilot operation buffer
        self._pilote = PiloteOperat()

        # Initialise error zone
        wazis.erreur = ''

        # Handle VAPREDUC → C2B008 application name remapping
        if request.tech_app.zapplt == 'VAPREDUC':
            request.tech_app.zapplt = 'C2B008'

        # Detect conversion run (LT-CONVERSION)
        if request.tech_app.zapplt == LT_CONVERSION:
            self._pilote.lkmo.is_conversion = True
            request.tech_app.zapplt = 'CSM200'
        else:
            self._pilote.lkmo.is_conversion = False

        # Map input message to LKMO internal record
        self._map_input_message(request)

        # If EF treatment: override study period to next calendar year
        if self._pilote.lkmo.service.is_ef:
            today = self._get_today()
            year = today // 10000 + 1
            self._pilote.lkmo.db4a2m1 = year * 10000 + 101    # YYYY0101
            self._pilote.lkmo.db4a2m  = year * 10000 + 1231   # YYYY1231
        else:
            self._pilote.lkmo.db4a2m1 = self._pilote.lkmo.eptaex
            self._pilote.lkmo.db4a2m  = self._pilote.lkmo.fptaex

        # Set AZIS exploration flag for known special cases
        if request.tech_app.zfonct in ('DEU', 'DEX'):
            # Period split across Euro boundary: inhibit AZIS explosion
            pass  # AZIS-DRV-EXPLO handling (stubbed until AZIS is converted)

        if request.service.idorga in ('9706', '976 '):
            # Mayotte treatment: inhibit AZIS
            pass

        request.tech_app.zfonct = '100'

    def _map_input_message(self, request: CGS100Request) -> None:
        """
        A0620-MESSAGE-ENTREE: copy S100-CGS100R fields into LKMO internal record.

        Key CORGTR mapping (COBOL lines 73257-73268):
          - RA, DR, EF → LKMO-CORGTR = S100-CORGTR (pass through)
          - RE (DRT-EF) → LKMO-CORGTR forced to DR (DRT-REEL)
          - anything else → LKMO-CORGTR forced to DR (DRT-REEL)
        """
        lkmo = self._pilote.lkmo
        svc  = lkmo.service

        svc.idorga = request.service.idorga
        svc.zapplt = request.tech_app.zapplt
        svc.cmetra = LT_NON_100
        svc.zdsvcm = LT_DSM
        svc.zfonct = '100'

        # CORGTR mapping
        try:
            corgtr = TraitementType(request.user.corgtr)
        except ValueError:
            corgtr = None

        if corgtr in _CORGTR_PASS_THROUGH:
            svc.corgtr = request.user.corgtr
        else:
            # RE (DRT-EF) and everything else → force to DR
            svc.corgtr = TraitementType.DRT_REEL.value

        svc.ztypap = request.tech_app.ztypap

        # Scalar fields
        lkmo.ndomat = request.tech_app.ndomat
        lkmo.eliqui = request.user.eliqui
        lkmo.hliqui = request.user.hliqui
        lkmo.esessi = request.user.esessi
        lkmo.hsessi = request.user.hsessi
        lkmo.eptaex = request.user.eptaex
        lkmo.fptaex = request.user.fptaex

        if request.service.crtsrv > '1':
            svc.pcdret = int(request.service.crtsrv)

        logger.debug(
            "CGS101 mapped: dossier=%d corgtr=%s period=%d-%d",
            lkmo.ndomat, svc.corgtr, lkmo.eptaex, lkmo.fptaex,
        )

    # ------------------------------------------------------------------
    # S1000 / S3000 → A5000-PROCESS-DATA
    # ------------------------------------------------------------------

    def _process_request_id(self, request: CGS100Request, wazis: Wazis) -> None:
        """S1000-PROCESS-REQUEST-ID → S3000 → A5000-PROCESS-DATA"""
        # A4000-DATA-VALIDATION: no rules in CGS101
        # A4500-RELATIONAL-VALIDATION: no rules in CGS101
        self._process_data(request, wazis)

    def _process_data(self, request: CGS100Request, wazis: Wazis) -> None:
        """
        A5000-PROCESS-DATA: top-level processing.

        Calls A5100-PROCESS-PFIXE → A7100-PREALABLES → A7110-PRINCIPAL.
        For RA (Renouvellement APL) there is an additional special-case
        treatment (A7120-TRAIT-SPECIF-RA) that can restart the main loop.
        """
        self._process_pfixe(request, wazis)

        if self._status == AppProcStatus.OK:
            self._prealables(request, wazis)

        if self._status == AppProcStatus.OK:
            self._principal_loop(request, wazis)

        if self._status == AppProcStatus.OK:
            self._trait_specif_ra(request, wazis)

        if self._status == AppProcStatus.OK:
            self._declenchement_echanges(request, wazis)

    # ------------------------------------------------------------------
    # A5100 / A7100 — pre-processing stubs
    # ------------------------------------------------------------------

    def _process_pfixe(self, request: CGS100Request, wazis: Wazis) -> None:
        """
        A5100-PROCESS-PFIXE: fixed-part pre-processing.
        Loads the LKMO record from the database (dossier data, PIMO table).
        Stub — requires AZDRV0AK (DRV access layer) to be converted.
        """
        raise NotImplementedError(
            "A5100-PROCESS-PFIXE not yet converted "
            "(needs AZDRV0AK / IGAD database access layer)"
        )

    def _prealables(self, request: CGS100Request, wazis: Wazis) -> None:
        """
        A7100-PREALABLES: preparatory steps before the month loop.
        Loads the TABLEM (month table) and sets up loop indices.
        Stub — requires LKMO/TABLEM structure to be converted.
        """
        raise NotImplementedError(
            "A7100-PREALABLES not yet converted "
            "(needs LKMO-RECORD / TABLEM full structure)"
        )

    # ------------------------------------------------------------------
    # A7110-PRINCIPAL — month loop
    # ------------------------------------------------------------------

    def _principal_loop(self, request: CGS100Request, wazis: Wazis) -> None:
        """
        A7110-PRINCIPAL: the core month-by-month calculation loop.

        COBOL structure (lines 73877-74015):
          1. Compute number of months in study period
          2. PERFORM VARYING IN-MOIS FROM 1 BY 1 UNTIL done OR error:
               3-10  AZIS explosion check
               3-20  A8110-ACCES-PARAMETRE (load benefit parameters)
               3-30  AA000-SIT-PILOTE-CGSITMAK (monthly situation)
               3-40  A7112-INIT-MENSUELLES (reset monthly tables)
               3-45  A7115-SAVE-PE0NAA
               3-50  A7120-TRAIT-CANEVAS (canvas/rule processing)
                     A7200-PROCESS-MAJ-BASE (write results — CGM130)
          4. (Hierarchisation — disabled in current version)

        Stub — the loop body requires TABLEM (month table) and the full
        LKMO-RECORD structure.  Skeleton is correct; internals need the
        database access layer.
        """
        raise NotImplementedError(
            "A7110-PRINCIPAL not yet converted "
            "(needs full LKMO-RECORD + TABLEM month table structure)"
        )

        # Skeleton (unreachable until stubs above are resolved):
        #
        # n_months = self._compute_month_count()
        # for month_idx in range(1, n_months + 1):
        #     if self._status == AppProcStatus.ERROR:
        #         break
        #     if month_idx > 1:
        #         self._advance_to_next_month()
        #     self._params.load(self._pilote)
        #     self._sit.analyse(self._pilote, wazis)
        #     self._init_monthly()
        #     self._save_pe0naa()
        #     self._verify_paffx_cdacm()
        #     self._process_canvas(wazis)
        #     if not self._pilote.lkmo.service.is_ef:
        #         self._process_db_update(wazis)

    def _init_monthly(self) -> None:
        """
        A7112-INIT-MENSUELLES: reset per-month calculation tables.
        In Python this resets the monthly sub-fields of self._pilote.
        Stub — fields not yet added to PiloteOperat.
        """
        raise NotImplementedError(
            "A7112-INIT-MENSUELLES not yet converted "
            "(needs LS-T1…LS-T22 fields in PiloteOperat)"
        )

    # ------------------------------------------------------------------
    # A7120-TRAIT-CANEVAS — canvas processing
    # ------------------------------------------------------------------

    def _process_canvas(self, wazis: Wazis) -> None:
        """
        A7120-TRAIT-CANEVAS: drive the benefit canvas for the current month.

        Flow:
          A7300-CANEVAS-PD  (première prestation début)
          A7500-FN-GENERALE
          if not EF:
              A7120-TRAIT-STANDARD-CANEVAS  (or A7122-TRT-C6B004)
        """
        self._canvas_premiere_prestation()
        self._fn_generale(wazis)
        if not self._pilote.lkmo.service.is_ef:
            if self._pilote.lkmo.service.zapplt != 'C6B004 E':
                self._process_standard_canvas(wazis)
            else:
                self._canvas_trt_c6b004()

    def _process_standard_canvas(self, wazis: Wazis) -> None:
        """
        A7120-TRAIT-STANDARD-CANEVAS: process all canvas functions for
        normal (non-EF) treatments (lines 74527-74563).
        """
        if self._pilote.lkmo.service.corgtr == TraitementType.DRT_REEL.value:
            self._canvas_fn_exdroit(wazis)

        # Pre-hierarchisation (forcings / Mayotte)
        self._pre_hierarchisation()

        # Hierarchisation (skip for NH/NF treatments)
        if self._pilote.lkmo.service.corgtr not in ('NH', 'NF'):
            self._fn_hierarchisation()

        # Prestation fictive — only for true DR
        if (
            self._pilote.lkmo.service.is_drt_reel
            and self._pilote.lkmo.service.corgtr not in ('NH', 'NF')
        ):
            self._fn_prestation_fictive()

    def _canvas_fn_exdroit(self, wazis: Wazis) -> None:
        """
        A7120-CANEVAS-FN-EXDROIT: loop over all EXDROIT canvas functions
        (code function = LT-FN-EXDROIT = 2), alternating between
        FN-EXAMDROIT and FN-VALORISATION per element (lines 74571-74594).
        """
        raise NotImplementedError(
            "A7120-CANEVAS-FN-EXDROIT not yet converted "
            "(needs canvas function-code constants + CGZZZAK)"
        )

    def _canvas_trt_c6b004(self) -> None:
        """
        A7122-TRT-C6B004: special case for C6B004 application.
        Copies LS-MT-RN-GLOB-MEN into S100-PIOCDE (lines 74602-74603).
        """
        raise NotImplementedError("A7122-TRT-C6B004 not yet converted")

    # ------------------------------------------------------------------
    # Canvas navigation stubs (CGZZZAK)
    # ------------------------------------------------------------------

    def _canvas_premiere_prestation(self) -> None:
        """A7300-CANEVAS-PD: load first benefit element from CGZZZAK."""
        self._canvas.premiere_prestation_debut(self._pilote)

    def _canvas_prestation_generique_suivante(self) -> None:
        """A7310-CANEVAS-GS: advance to next generic benefit (CGZZZAK)."""
        self._canvas.prestation_generique_suivante(self._pilote)

    def _canvas_prestation_elementaire_suivante(self) -> None:
        """A7320-CANEVAS-PS: advance to next benefit element (CGZZZAK)."""
        self._canvas.prestation_elementaire_suivante(self._pilote)

    # ------------------------------------------------------------------
    # Calculation function stubs
    # ------------------------------------------------------------------

    def _fn_generale(self, wazis: Wazis) -> None:
        """A7500-FN-GENERALE: general function processing."""
        raise NotImplementedError("A7500-FN-GENERALE not yet converted")

    def _fn_examen_droit(self) -> None:
        """A7510-FN-EXAMDROIT: rights examination for one benefit element."""
        raise NotImplementedError(
            "A7510-FN-EXAMDROIT not yet converted "
            "(calls CGM* modules via CGMOPEAK)"
        )

    def _fn_valorisation(self) -> None:
        """A7520-FN-VALORISATION: benefit amount calculation."""
        raise NotImplementedError("A7520-FN-VALORISATION not yet converted")

    def _pre_hierarchisation(self) -> None:
        """A7525/A7526-PRE-HIERARCHISATION: apply benefit forcings."""
        raise NotImplementedError("A7525/A7526-PRE-HIERARCHISATION not yet converted")

    def _fn_hierarchisation(self) -> None:
        """A7530-FN-HIERARCHISATION: rank and select benefit amounts."""
        raise NotImplementedError("A7530-FN-HIERARCHISATION not yet converted")

    def _fn_prestation_fictive(self) -> None:
        """A7600-FN-PRESTATIONFICTIVE: fictitious benefit calculation (DR5)."""
        raise NotImplementedError("A7600-FN-PRESTATIONFICTIVE not yet converted")

    # ------------------------------------------------------------------
    # A7200-PROCESS-MAJ-BASE — database write (calls CGM130 + CGM129)
    # ------------------------------------------------------------------

    def _process_db_update(self, wazis: Wazis) -> None:
        """
        A7200-PROCESS-MAJ-BASE: write monthly calculation results.

        COBOL sequence (lines 74730-74747):
          1. Set AZIS chain path entry for CGM130
          2. CALL CGM130 (AA000-APPEL-CGM130)
          3. Clear chain path entry
          4. Error handling (A9500-GES-COD-RET)

        CGM129 is only called in debug mode (D-prefixed lines) — not translated.
        """
        self._call_cgm130(wazis)
        self._handle_return_code()

    # ------------------------------------------------------------------
    # CGMOPEAK dispatcher
    # ------------------------------------------------------------------

    def _dispatch_cgm_module(self, module_name: str, wazis: Wazis) -> None:
        """
        AA001-APPEL-CGMOPE (CGMOPEAK copybook, lines 160352-160427):
        Dispatch to the named CGM* worker module.

        COBOL EVALUATE WS-PNMODU:
          WHEN 'CGMxxx' CALL 'CGMxxx' USING LS-PILOTE-OPERAT WAZIS
          WHEN OTHER    CALL WS-PNMODU USING LS-PILOTE-OPERAT WAZIS

        In Python this becomes a simple dict lookup.  An unknown module
        name raises KeyError rather than causing an abend.
        """
        logger.debug("CGMOPEAK dispatch → %s (dossier=%d)", module_name, self._pilote.lkmo.ndomat)
        module = self._cgm.get(module_name)
        if module is None:
            raise KeyError(
                f"CGM module '{module_name}' not registered. "
                f"Known modules: {sorted(self._cgm)}"
            )
        module.call(self._pilote, wazis)

        # Post-call: reset function code to '100' (line 160429)
        self._pilote.lkmo.service.zfonct = '100'

    # ------------------------------------------------------------------
    # CGM110AK — dedicated CGM110 wrapper
    # ------------------------------------------------------------------

    def _call_cgm110(self, wazis: Wazis) -> None:
        """
        AA000-APPEL-CGM110 (CGM110AK copybook, lines 160477-160492):
        Set function code to '110' and call CGM110.
        """
        self._pilote.lkmo.service.zfonct = '110'
        logger.debug("CGM110AK: calling CGM110 (dossier=%d)", self._pilote.lkmo.ndomat)
        module = self._cgm.get('CGM110')
        if module is None:
            raise KeyError("CGM110 not registered")
        module.call(self._pilote, wazis)
        self._pilote.lkmo.service.zfonct = '100'

    # ------------------------------------------------------------------
    # CGM129AK — dedicated CGM129 wrapper
    # ------------------------------------------------------------------

    def _call_cgm129(self, wazis: Wazis) -> None:
        """
        AA000-APPEL-CGM129 (CGM129AK copybook, lines 160541-160558):
        Set function code to '129' and call CGM129.
        CGM129 is a display/debug module only called in debug mode in COBOL.
        """
        self._pilote.lkmo.service.zfonct = '129'
        logger.debug("CGM129AK: calling CGM129 (dossier=%d)", self._pilote.lkmo.ndomat)
        module = self._cgm.get('CGM129')
        if module is None:
            raise KeyError("CGM129 not registered")
        module.call(self._pilote, wazis)
        self._pilote.lkmo.service.zfonct = '100'

    # ------------------------------------------------------------------
    # CGM130AK — dedicated CGM130 wrapper
    # ------------------------------------------------------------------

    def _call_cgm130(self, wazis: Wazis) -> None:
        """
        AA000-APPEL-CGM130 (CGM130AK copybook, lines 160571-160587):
        Set function code to '130' and call CGM130 (database writer).
        """
        self._pilote.lkmo.service.zfonct = '130'
        logger.debug("CGM130AK: calling CGM130 (dossier=%d)", self._pilote.lkmo.ndomat)
        module = self._cgm.get('CGM130')
        if module is None:
            raise KeyError("CGM130 not registered")
        module.call(self._pilote, wazis)
        self._pilote.lkmo.service.zfonct = '100'

    # ------------------------------------------------------------------
    # A7120-TRAIT-SPECIF-RA — RA special-case treatment
    # ------------------------------------------------------------------

    def _trait_specif_ra(self, request: CGS100Request, wazis: Wazis) -> None:
        """
        A7120-TRAIT-SPECIF-RA (lines 73526-73624):
        For RA (Renouvellement APL) or batch-TP combined type, check
        whether a second calculation pass is needed for the following
        January (M+2 rule).  If so, reinitialise tables and re-run
        the principal loop with adjusted dates.
        Stub — requires CDSEX (couloir) table and month arithmetic.
        """
        raise NotImplementedError(
            "A7120-TRAIT-SPECIF-RA not yet converted "
            "(needs CDSEX couloir table + LSBA date arithmetic)"
        )

    # ------------------------------------------------------------------
    # A5200-DECLENCHEMENT-ECHANGES
    # ------------------------------------------------------------------

    def _declenchement_echanges(self, request: CGS100Request, wazis: Wazis) -> None:
        """
        A5200-DECLENCHEMENT-ECHANGES (lines 73490-73524):
        Trigger data exchanges with external systems:
          CGRX95P (CMG exchanges / NT3), CGRX85P (PE exchanges),
          CGRX19P (AAH Pôle Emploi exchanges).
        Stub — requires CGRX95P/X85P/X19P copybooks.
        """
        raise NotImplementedError(
            "A5200-DECLENCHEMENT-ECHANGES not yet converted "
            "(needs CGRX95P, CGRX85P, CGRX19P)"
        )

    # ------------------------------------------------------------------
    # Error handling
    # ------------------------------------------------------------------

    def _handle_return_code(self) -> None:
        """
        A9500-GES-COD-RET: interpret LKMO return code and set status.
        Stub — full error code table not yet mapped.
        """
        if self._pilote.lkmo.service.has_error:
            self._status = AppProcStatus.FLD_ERROR

    def _handle_error(self, error_type: str) -> None:
        """
        A8000-ERREUR-*: set application error status.
        Corresponds to A8000-ERREUR-APPLI / ERREUR-SYNTAX /
        ERREUR-SQL / ERREUR-TRAIT.
        """
        logger.error(
            "CGS101 error [%s]: dossier=%d cabend=%s",
            error_type,
            self._pilote.lkmo.ndomat,
            self._pilote.lkmo.service.cabend,
        )
        self._status = AppProcStatus.FLD_ERROR

    # ------------------------------------------------------------------
    # Date service
    # ------------------------------------------------------------------

    def _get_today(self) -> int:
        """A7110-DATE-DU-JOUR / AA001-APPEL-CQRDATE: get today as YYYYMMDD."""
        return self._dates.get_today()

    # ------------------------------------------------------------------
    # Stubs for save / verify paragraphs
    # ------------------------------------------------------------------

    def _save_pe0naa(self) -> None:
        """A7115-SAVE-PE0NAA: save PE0NAA indicator. Stub."""
        raise NotImplementedError("A7115-SAVE-PE0NAA not yet converted")

    def _verify_paffx_cdacm(self) -> None:
        """A7117-VERIF-PAFFX-CDACM: verify PAFF3/PAFFC CDACM. Stub."""
        raise NotImplementedError("A7117-VERIF-PAFFX-CDACM not yet converted")

    # ------------------------------------------------------------------
    # A9600-WRAP-UP
    # ------------------------------------------------------------------

    def _wrap_up(self) -> None:
        """A9600-WRAP-UP: copy internal LKMO results back to S100 message."""
        # In the COBOL this is mostly empty for CGS101;
        # the output is already written to the database by CGM130.
        pass
