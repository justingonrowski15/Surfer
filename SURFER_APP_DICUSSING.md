Project Title: .NET 9 / Avalonia Developer – Surfer UI & IntegrationExecutive Summary: The objective of this project is to construct a modern Avalonia UI and integrate the existing business logic, which has already been migrated to C#. This is not a greenfield project (not from scratch): the Solution, database structure, and 90% of the backend logic are already available.Technical Stack:Platform: .NET 9 Desktop (Windows)UI Framework: Avalonia UI (XAML-based with strict styling)Database: MSSQL (Microsoft.Data.SqlClient)Audio Engine: ManagedBass (BASS.NET)Provided Resources:Migrated Codebase: Previous VB6 logic converted into C# classes.Ready-to-use Solution: Pre-configured .sln and project files aligned with the latest Avalonia version.Design Reference: Detailed description of color codes (Broadcast industry standards) and layout.Scope of Work:1. UI Implementation (Avalonia XAML)Creation of the "Browser" window (Database explorer) with a modern look and responsive interface.Note: Photos of the legacy UI will be attached for reference/inspiration only.Implementation of a Dark Mode (Matte finish).2. Integration & StabilityConnecting existing C# classes to the new UI events (MVVM pattern preferred).Fault-Tolerant Architecture: The software must operate in a critical environment. Implementation of robust Global Exception Handling and Crash Avoidance mechanisms is a strict requirement.3. Audio FunctionsInitialization of the ManagedBass library and wiring up basic playback functions using the existing wrapper classes.Compensation:Type: Fixed Price Project.Payment: Released upon completion of agreed Milestones.

client: "Before we go further, I’d like to align on a few practical implementation details, just to make sure we’re on the same page technically:
Waveform visualization
Have you implemented audio waveform rendering in a desktop UI before (Avalonia, WPF, or similar)?
If so, was it precomputed, streamed, or cached, and how did you handle redraw performance?
Faders / mixer-style interaction
Do you have experience building smooth, continuous fader or mixer controls in a desktop UI (mouse-driven, low-latency interaction)?
Bass / ManagedBass
Have you worked directly with Bass.dll or ManagedBass in a production desktop application?
These are core parts of the project, especially since we’re dealing with legacy VB6 + Bass.dll logic that has been AI-converted to C#, where UI wiring and edge cases matter a lot."

me: "Waveform visualization
Yes, I’ve implemented waveform rendering in desktop UIs (WPF and XAML-based frameworks). In practice, I’ve worked with both precomputed and streamed approaches.
For broadcast-style reliability, my preferred approach is:
- Precompute waveform peaks (min/max per sample window) off the UI thread
- Cache the waveform data in memory
- Render via lightweight drawing primitives with invalidation throttling
This keeps redraws predictable and avoids UI-thread stalls. For zooming or scrolling, I use windowed rendering over cached data rather than reprocessing audio.
Faders / mixer-style interaction
Yes, I have experience building smooth, continuous fader-style controls with mouse-driven interaction.
Key points I focus on:
- High-resolution value mapping (not pixel-bound steps)
- Immediate visual feedback with debounced backend updates
- Separation between UI interaction rate and audio/control update rate
I typically implement these as custom controls rather than standard sliders to ensure low-latency feel and consistent behavior under rapid input.
Bass / ManagedBass
I have worked directly with BASS / ManagedBass in desktop applications. I’m familiar with initialization patterns, stream lifecycle management, and common edge cases (device loss, reinitialization, thread affinity, cleanup order).
Given that your core logic already exists and was AI-translated from VB6, my focus would be on:
- Preserving existing audio behavior
- Ensuring UI events do not introduce timing or threading regressions
- Adding defensive guards around playback and disposal paths
Overall, I’m very comfortable working in this kind of “not greenfield” environment, where the priority is correctness, predictability, and stability rather than rewriting working logic. I’m also aligned with introducing a clean MVVM layer incrementally, without disrupting the existing codebase."

me: "1. Will waveform data already be available from the existing C#/Bass layer (e.g., precomputed peaks), or should waveform analysis be implemented as part of this project?
2. Are waveforms and audio parameters expected to update in real time during playback, or is the UI primarily rendering precomputed/static data?
3. Should fader changes update audio continuously during drag, or only on mouse release? Also, are values linear or logarithmic (dB-based) per the legacy system?
4. Should MVVM be introduced incrementally by wrapping existing logic, or is a more formal refactor of UI-facing logic into ViewModels expected?
5. On non-fatal errors, should the application recover silently, notify the user, or enforce a controlled restart/log-and-continue approach?"

client: "1. Waveform data availability
Yes, waveform logic already exists, but it requires a full refactor.
Based on the attached VB6 code, the current implementation reflects a 2008-era approach: it operates with a fixed, pixel-based width, optimized for predefined screen sizes. The full audio length is divided into pixel columns, peak values are calculated per column, and the result is stored in a separate binary file.
This worked well at the time (1024×768 resolution, Celeron-class machines), but today this logic needs to be rethought entirely to support modern resolutions and a flexible UI.
2. Waveform update model
The waveform is pre-generated and currently stored in a separate file. At the time, this was the fastest solution available.
Today, it could potentially be handled in a database or another more modern structure. The UI is primarily rendering precomputed data rather than recalculating in real time, but I’m open to better architectural suggestions here.
3. Fader behavior / UX
This is an excellent question — so far, no one else has asked it this way.
User experience is important to me. Ideally, the fader should have continuous effect while being dragged, with dynamic visual feedback, not only on mouse release.
The goal is a live, responsive interaction, closer to the feel of a real broadcast mixer than a simple UI slider.
4. MVVM approach
Here I’m genuinely interested in your opinion.
My expectation is to build code that is easy to maintain and extend. The Surfer module is not a one-off project — over a 2–3 year timeframe, I expect to purchase additional development work from the same developer.
From a developer’s perspective, I’m in favor of the best long-term technical solution, whether that means incremental MVVM adoption or a more structured refactor — I’m open to your recommendation.
5. Error-handling philosophy
One thing the 20-year-old legacy system did exceptionally well was that it never crashed and never exited.
It occasionally stalled briefly, but it always recovered and continued running. This philosophy is important to preserve.
For non-fatal errors, the primary goal is continuous operation: the affected function can restart in the background, while the user continues working, ideally without noticing. Crashes are not acceptable; controlled, self-healing behavior is."

me: "What you’re describing is no longer just a rendering problem but a data and architecture refactor. The pixel-locked, fixed-resolution approach made sense in 2008, but for a modern Avalonia UI it needs to be replaced with a resolution-independent model."

client: "The waveform handling clearly needs to be built on a hierarchical / multi-resolution (pyramid-style) model. That’s the only way to achieve:
resolution-independent rendering,
razor-sharp visuals on any display,
and sample-accurate mixing regardless of screen size or DPI.
This is no longer about pixels on a fixed canvas — it’s about a data model that scales cleanly and renders predictably across environments.
Unfortunately, to be able to move forward and develop at this level, relocating to the US became necessary. In Hungary, political conditions over the past years have effectively pushed most IT companies to the edge, making long-term, high-quality development extremely difficult.
That’s exactly why getting this architecture right now matters so much to me."

me: "Your assessment is absolutely right. A hierarchical/multi-resolution waveform model is the correct foundation if the goal is resolution independence, visual precision, and sample-accurate behavior across modern displays. Treating the waveform as scalable data rather than pixels on a canvas is exactly the shift that enables predictable rendering and long-term extensibility, especially in a framework like Avalonia.
I also appreciate how intentional your approach is, choosing the right platform, investing in architecture upfront, and prioritizing correctness over shortcuts. That mindset is rare, and it's the right one if the goal is to bring the product back to (and beyond) its 2012~2015 level.
Given how much thought you've put into this, I'm confident we're aligned technically and philosophically. Getting this foundation right now will pay dividends for years, and I'm happy to approach it with the level of care and rigor it deserves."

me: "I think this is a good move forward.

Based on:
- The waveform refactor toward a hierarchical / multi-resolution data model
- Custom fader and mixer-style interaction with continuous, low-latency updates
- Incremental MVVM introduction designed for long-term maintainability
- A “never exit” fault-tolerance philosophy with self-healing behavior
- Delivery as a .NET 9 self-contained Avalonia desktop application"

client: "This budget is significantly higher than what you mentioned earlier, and at the same time it doesn’t explicitly include some of the areas you previously referenced.
The main thing I’m missing from the current description is the other core parts of the application, for example:
the database browser,
search and filtering,
and related UI workflows.
Once those are clear, we should be able to move forward confidently."

me: "- The current codebase is a 1:1 AI-translated VB6 → C# port with no existing MVVM structure. Introducing a stable MVVM layer requires careful wrapping of legacy logic to avoid regressions, not just UI binding.
- The application operates in a critical / broadcast-style environment, which raises the bar for fault tolerance, threading discipline, defensive bindings, and crash avoidance.
- Audio interaction is not passive. Waveforms, faders, and mixer-style controls require custom controls, off-UI-thread processing, and redraw optimization to maintain responsiveness and stability.
- Integration with ManagedBass/BASS must be done defensively to preserve legacy behavior, manage lifecycle edge cases, and prevent audio-thread issues introduced by UI events.
- Packaging as a .NET 9 self-contained desktop executable adds build, testing, and validation effort beyond a typical development build."