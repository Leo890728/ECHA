import asyncio
import unittest

import httpx

from api import ECHAHttpClient


class ECHAHttpClientTests(unittest.TestCase):
    def test_rejects_concurrency_above_three(self) -> None:
        with self.assertRaisesRegex(ValueError, "between 1 and 3"):
            ECHAHttpClient(max_concurrency=4, show_progress=False)

    def test_concurrency_never_exceeds_limit(self) -> None:
        active = 0
        peak_active = 0

        async def handler(request: httpx.Request) -> httpx.Response:
            nonlocal active, peak_active
            active += 1
            peak_active = max(peak_active, active)
            await asyncio.sleep(0.02)
            active -= 1
            return httpx.Response(200, json={"url": str(request.url)})

        async def run() -> None:
            async with ECHAHttpClient(
                max_concurrency=3,
                show_progress=False,
                transport=httpx.MockTransport(handler),
            ) as http:
                await asyncio.gather(
                    *(http.get(f"https://example.test/{index}") for index in range(12))
                )

        asyncio.run(run())
        self.assertEqual(peak_active, 3)

    def test_retries_429_using_retry_after(self) -> None:
        request_count = 0

        async def handler(request: httpx.Request) -> httpx.Response:
            nonlocal request_count
            request_count += 1
            if request_count == 1:
                return httpx.Response(
                    429,
                    headers={"Retry-After": "0"},
                    request=request,
                )
            return httpx.Response(200, json={"ok": True}, request=request)

        async def run() -> None:
            async with ECHAHttpClient(
                max_concurrency=3,
                show_progress=False,
                transport=httpx.MockTransport(handler),
            ) as http:
                response = await http.get("https://example.test/retry")
                self.assertEqual(response.status_code, 200)

        asyncio.run(run())
        self.assertEqual(request_count, 2)


if __name__ == "__main__":
    unittest.main()
