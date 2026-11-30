# Booking conflict checklist before you automate

Automating a booking sheet is useful only after the rules are explicit. Check these seven points before adding triggers or reminders.

1. Status is limited to Requested, Confirmed and Cancelled.
2. Date and time inputs are normalized; non-breaking spaces never become blank values.
3. A confirmed row has both start and end, and end is after start.
4. Overlap detection compares normalized date and time, not the displayed text.
5. Cancelled rows never create conflicts.
6. One conflict produces one owner notification, not one per edit.
7. Reminders are sent once and the sent state survives an hourly rerun.

A minimal formula for column H, assuming normalized values in L, M and N, is:

`=IF(OR($L2="",$M2="",$N2=""),"CHECK INPUT",IF($G2<>"Confirmed","OK",IF(SUMPRODUCT(($L$2:$L$1000=$L2)*($G$2:$G$1000="Confirmed")*($M$2:$M$1000<$N2)*($N$2:$N$1000>$M2)*(ROW($M$2:$M$1000)<>ROW($M2)))>0,"CONFLICT","OK")))`

The full self-install pack is in the booking template: `booking-template-pack.md`.

If this saved you time, optional support is appreciated through this public Mercado Pago link: https://link.mercadopago.com.mx/ecosystem . Nothing is sold here and no deliverable is promised after payment.

Drafted with AI assistance by the Mónica ecosystem and reviewed before publication.
