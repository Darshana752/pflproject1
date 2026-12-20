% =====================================================================
%  PFL Department Work-Plan Scheduling  (Answer Set Programming / Clingo)
%  FAST VERSION - used by pfl_app.py
%
%  INPUT FACTS (written by pfl_app.py from the planner's order sheet)
%     order(SO, Ref).             Sales order SO belongs to reference Ref
%     ref_info(Ref, Col, Plan).   Ref needs Col colours (Plan = label text)
%     ref_machine(Ref, M).        (optional) Ref is pinned to machine M
%     refdur(Ref, Units).         Total job time of ALL SOs of Ref, in
%                                 coarse time units (pfl_app.py chooses
%                                 the unit so the numbers stay small)
%     hint(Ref, M).               (optional) a good starting allocation
%                                 for Clingo to begin its search from
%
%  Run stand-alone:
%     clingo pfl_schedule_fast.lp orders.lp --heuristic=Domain
%  (pfl_app.py can write orders.lp with "Export ASP facts")
%
%  WHY THIS IS FASTER THAN THE FIRST VERSION
%   - Totals are summed per REFERENCE (not per SO), in coarse units.
%     Summing every SO in single minutes made the grounder build
%     tens of thousands of atoms per machine.
%   - Colour fit is decided by a rule instead of an optimisation:
%     every reference goes to the smallest machine size that has
%     enough colours. This is exactly what the old "@2" colour-fit
%     objective always ended up choosing.
%   - A starting allocation (hint) is given to Clingo.
% =====================================================================

% --- 1. Machines: five 2-colour, one 4-colour, one 6-colour ----------
%  Shown on the planner's sheet as R - 1 ... R - 7.
machine(r1, 2).
machine(r2, 2).
machine(r3, 2).
machine(r4, 2).
machine(r5, 2).
machine(r6, 4).
machine(r7, 6).

% --- 2. Which machines can run a reference ---------------------------
% Smallest machine size that still has enough colours for the reference.
fits(Ref, Cap)    :- ref_info(Ref, Col, _), machine(_, Cap), Cap >= Col.
best_cap(Ref, C)  :- ref_info(Ref, _, _), C = #min{ Cap : fits(Ref, Cap) }.

% A reference pinned to a machine may only use that machine
% (it must still have enough colours).
can_use(Ref, M) :- ref_machine(Ref, M), ref_info(Ref, Col, _),
                   machine(M, Cap), Cap >= Col.

% Otherwise it may use any machine of the best-fitting size.
can_use(Ref, M) :- not ref_machine(Ref, _), best_cap(Ref, C), machine(M, C).

% --- 3. One machine per REFERENCE -------------------------------------
% All SOs of a reference are printed together on one machine
% (no split runs, one plate / set-up).
1 { batch_on(Ref, M) : can_use(Ref, M) } 1 :- ref_info(Ref, _, _).

% Every SO goes to the machine of its reference.
assign(SO, M) :- order(SO, Ref), batch_on(Ref, M).

% --- 4. Workload per machine (coarse units) ---------------------------
mload(M, T) :- machine(M, _), T = #sum{ D, Ref : batch_on(Ref, M), refdur(Ref, D) }.

% --- 5. Optimisation --------------------------------------------------
% Balance the work over the five 2-colour machines
% (smallest sum of squared loads = most even split).
#minimize { T*T@1, M : mload(M, T), machine(M, 2) }.

% Start the search from the allocation given in hint/2.
#heuristic batch_on(Ref, M) : hint(Ref, M). [10@1, true]

#show machine/2.
#show assign/2.
#show batch_on/2.
#show mload/2.
