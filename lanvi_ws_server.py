import asyncio
import websockets


def ws_thread_main(ws_handler, ws_port, ping_interval, ping_timeout, ready_evt, set_state):
    loop = asyncio.new_event_loop()
    asyncio.set_event_loop(loop)

    async def _start_ws_server():
        return await websockets.serve(
            ws_handler, "0.0.0.0", ws_port,
            ping_interval=ping_interval,
            ping_timeout=ping_timeout,
            max_size=1_000_000,
            max_queue=32,
            compression=None,
        )

    server = loop.run_until_complete(_start_ws_server())
    set_state(loop, server)
    ready_evt.set()
    try:
        loop.run_forever()
    finally:
        try:
            if server:
                server.close()
                loop.run_until_complete(server.wait_closed())
        except Exception:
            pass
        try:
            pending = asyncio.all_tasks(loop)
            for task in pending:
                task.cancel()
            if pending:
                loop.run_until_complete(asyncio.gather(*pending, return_exceptions=True))
        except Exception:
            pass
        try:
            loop.close()
        except Exception:
            pass
