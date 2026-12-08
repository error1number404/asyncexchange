import datetime as dt
import xml.etree.ElementTree as ET
from collections.abc import Iterable

import httpx

from asyncexchange.models.calendar import CalendarMeeting
from asyncexchange.services.exchange.base import AsyncExchangeBaseService
from asyncexchange.services.xml.calendar import CalendarXmlHelper
from asyncexchange.services.xml.email import EWS_NS


class BusyTimeService(AsyncExchangeBaseService):
    """
    Async calendar service that uses the EWS SOAP API to fetch meetings
    (busy time) from the authenticated user's calendar, or another
    mailbox's calendar / free-busy view.
    """

    def __init__(
        self,
        username: str,
        password: str,
        server_url: str,
        tz: dt.tzinfo | None = None,
    ) -> None:
        super().__init__(
            username=username,
            password=password,
            server_url=server_url,
            tz=tz,
        )

    async def get_meetings(
        self,
        *,
        start: dt.datetime,
        end: dt.datetime,
        max_entries: int = 1000,
        email: str | None = None,
    ) -> list[CalendarMeeting]:
        """
        Fetch calendar meetings that fall within ``[start, end)``.

        Without ``email``, reads the authenticated user's calendar via
        ``FindItem`` + ``GetItem`` (full details).

        With ``email``, first tries that mailbox's calendar folder for
        full meeting details. If calendar access is denied, falls back to
        ``GetUserAvailability`` (free/busy): busy blocks are returned, but
        subject/body/location/attendees are empty unless free/busy
        permissions grant limited details.
        """
        start = self._to_service_tz(start)
        end = self._to_service_tz(end)

        if email:
            detailed = await self._try_get_calendar_meetings(
                start=start,
                end=end,
                max_entries=max_entries,
                email=email,
            )
            if detailed is not None:
                return detailed
            return await self.get_free_busy_meetings(
                start=start,
                end=end,
                email=email,
            )

        return await self._get_calendar_meetings(
            start=start,
            end=end,
            max_entries=max_entries,
            email=None,
        )

    async def _try_get_calendar_meetings(
        self,
        *,
        start: dt.datetime,
        end: dt.datetime,
        max_entries: int,
        email: str,
    ) -> list[CalendarMeeting] | None:
        """
        Attempt a calendar-folder read. Returns ``None`` when the caller
        lacks permission so the free/busy fallback can run.
        """
        try:
            body = CalendarXmlHelper.build_finditem_body(
                start=start,
                end=end,
                max_entries=max_entries,
                email=email,
            )
            root = await self._post_ews(
                soap_action="http://schemas.microsoft.com/exchange/services/2006/messages/FindItem",
                body=body,
            )
        except httpx.HTTPStatusError:
            return None

        if CalendarXmlHelper.finditem_access_denied(root):
            return None

        return await self._finish_calendar_meetings(root)

    async def _get_calendar_meetings(
        self,
        *,
        start: dt.datetime,
        end: dt.datetime,
        max_entries: int,
        email: str | None,
    ) -> list[CalendarMeeting]:
        body = CalendarXmlHelper.build_finditem_body(
            start=start,
            end=end,
            max_entries=max_entries,
            email=email,
        )
        root = await self._post_ews(
            soap_action="http://schemas.microsoft.com/exchange/services/2006/messages/FindItem",
            body=body,
        )
        return await self._finish_calendar_meetings(root)

    async def _finish_calendar_meetings(
        self,
        finditem_root: ET.Element,
    ) -> list[CalendarMeeting]:
        basic_items = CalendarXmlHelper.parse_finditem_response(finditem_root)

        if not basic_items:
            return []

        getitem_body = CalendarXmlHelper.build_getitem_body(basic_items)
        root = await self._post_ews(
            soap_action="http://schemas.microsoft.com/exchange/services/2006/messages/GetItem",
            body=getitem_body,
        )
        result = CalendarXmlHelper.parse_getitem_response(root)

        resolved_addresses: dict[str, str | None] = {}
        for item in result:
            item.start = item.start.astimezone(self.tz)
            item.end = item.end.astimezone(self.tz)

            for mailbox in (item.organizer, *item.required_attendees, *item.optional_attendees):
                if mailbox is None or not mailbox.email_address:
                    continue
                address = mailbox.email_address
                if "@" in address and not address.startswith("/"):
                    continue
                if address not in resolved_addresses:
                    resolved_addresses[address] = await self.resolve_email_address(address)
                resolved = resolved_addresses[address]
                if resolved:
                    mailbox.email_address = resolved

        return result

    def _to_service_tz(self, value: dt.datetime) -> dt.datetime:
        if value.tzinfo is None:
            value = value.replace(tzinfo=self.tz)
        return value.astimezone(self.tz)

    async def get_free_busy_meetings(
        self, *, email: str, start: dt.datetime, end: dt.datetime
    ) -> list[CalendarMeeting]:
        """Fetch one mailbox's busy intervals directly. Raise on mailbox errors."""
        results = await self.get_free_busy_meetings_batch(emails=[email], start=start, end=end)
        result = results[email]
        if isinstance(result, RuntimeError):
            raise result
        return result

    async def get_free_busy_meetings_batch(
        self, *, emails: Iterable[str], start: dt.datetime, end: dt.datetime
    ) -> dict[str, list[CalendarMeeting] | RuntimeError]:
        """Map each address to its busy intervals or its EWS mailbox error.

        Empty input makes no requests. Transport and batch-level failures raise.
        Naive start and end times use the service timezone.
        """
        addresses = list(dict.fromkeys([emails] if isinstance(emails, str) else emails))
        start = self._to_service_tz(start)
        end = self._to_service_tz(end)
        results: dict[str, list[CalendarMeeting] | RuntimeError] = {}
        # EWS accepts up to 100 identities per availability request.
        batch_size = 100
        for offset in range(0, len(addresses), batch_size):
            batch = addresses[offset:offset + batch_size]
            body = CalendarXmlHelper.build_getuseravailability_body(email=batch, start=start, end=end)
            root = await self._post_ews(
                soap_action="http://schemas.microsoft.com/exchange/services/2006/messages/GetUserAvailability",
                body=body,
            )
            responses = root.findall(".//m:FreeBusyResponseArray/m:FreeBusyResponse", EWS_NS)
            if len(responses) != len(batch):
                raise RuntimeError(f"Expected {len(batch)} mailbox responses, received {len(responses)}")
            for email, response in zip(batch, responses, strict=True):
                message = response.find("m:ResponseMessage", EWS_NS)
                if message is None:
                    raise RuntimeError(f"Missing availability response message for {email}")
                if message.get("ResponseClass") != "Success":
                    code = message.findtext("m:ResponseCode", "UnknownError", EWS_NS)
                    results[email] = RuntimeError(f"{email}: {code}")
                    continue
                meetings = CalendarXmlHelper.parse_getuseravailability_response(response)
                for meeting in meetings:
                    meeting.start = meeting.start.astimezone(self.tz)
                    meeting.end = meeting.end.astimezone(self.tz)
                results[email] = meetings
        return results
