Safe Job / TopHandler — quick start
====================================

This folder has everything needed to run a call bridge between a Teams
computer and an operator, elsewhere:

  TopHandler.exe                        - the operator app (desktop shell)
  call-bridge-server.zip / .tar.gz       - the bridge server
  teams-call-answerer-extension.zip      - the Chrome extension for the Teams computer

1. Server (run once, wherever the bridge should live)
------------------------------------------------------
Unzip call-bridge-server.zip (or .tar.gz on Linux/macOS), then:

    npm install
    npm start

Note the server's address and the operator token it prints/uses — you'll
need both in the next two steps.

2. Teams computer: the Chrome extension
----------------------------------------
Unzip teams-call-answerer-extension.zip, load it in Chrome as an unpacked
extension (chrome://extensions -> Developer mode -> Load unpacked), open its
side panel, and enter the server's address. This extension answers the
Teams call and bridges its audio/video to the server.

3. Operator: TopHandler.exe
-----------------------------
Run TopHandler.exe. On first launch, enter the server address and the
operator token to connect. Once connected you can:

  - Mute/unmute, release or hand back a call, or end it outright
  - Turn your own camera on/off independently of any call (it attaches to
    whichever call is active automatically)
  - Pick a camera quality preset and an optional background effect
  - Watch the microphone/audio level indicator, which is always visible

The camera and microphone status indicators never depend on being on a
call — you can turn the camera on ahead of time, and it'll send into the
call as soon as one connects.
