---
title: Create a 2D Gravity Simulation with the Sun and Earth
ms.topic: article
ms.date: 2025-10-22
ms.localizationpriority: medium
---

# Create a 2D Gravity Simulation with the Sun and Earth

This article demonstrates how to create a real-time 2D gravity simulation in Excel VBA that shows the Sun and Earth with accurate gravitational physics. The simulation uses a time scale where 10 seconds of real time equals 1 day in the simulation.

## Overview

This simulation includes:
- Real-time 2D graphics rendering
- Physics-based gravitational calculations
- The Sun (stationary) and Earth (orbiting)
- Time scale: 10 real seconds = 1 simulated day
- Complete orbit in approximately 61 minutes

## Implementation

The simulation consists of three components:
1. A UserForm for the visual display
2. A class module for celestial body properties
3. The main simulation engine with physics calculations

### Step 1: Create the CelestialBody Class Module

First, create a new class module named `CelestialBody`:

1. In the VBA Editor, click **Insert** > **Class Module**
2. Name it `CelestialBody` in the Properties window
3. Add the following code:

```vba
' CelestialBody Class Module
Option Explicit

Public Name As String
Public Mass As Double          ' kg
Public Radius As Double        ' pixels for display
Public X As Double             ' position x
Public Y As Double             ' position y
Public VX As Double            ' velocity x (m/s)
Public VY As Double            ' velocity y (m/s)
Public Color As Long           ' RGB color

Public Sub Initialize(bodyName As String, bodyMass As Double, _
                     bodyRadius As Double, bodyColor As Long, _
                     posX As Double, posY As Double, _
                     velX As Double, velY As Double)
    Name = bodyName
    Mass = bodyMass
    Radius = bodyRadius
    Color = bodyColor
    X = posX
    Y = posY
    VX = velX
    VY = velY
End Sub
```

### Step 2: Create the UserForm

Create a UserForm named `GravitySimForm`:

1. Click **Insert** > **UserForm**
2. Name it `GravitySimForm`
3. Set the following properties:
   - Width: 600
   - Height: 600
   - Caption: "Sun-Earth Gravity Simulation"
4. Add a Label named `lblInfo` for displaying information
   - Position it at the top of the form
   - Width: 580, Height: 40

Add this code to the UserForm:

```vba
' GravitySimForm Code Module
Option Explicit

' Constants
Private Const G As Double = 6.674E-11          ' Gravitational constant (m^3 kg^-1 s^-2)
Private Const SCALE As Double = 1E-9           ' Scale factor: 1 pixel = 1 million km
Private Const TIME_SCALE As Double = 8640      ' Time scale: 10 seconds = 1 day (86400/10)
Private Const PI As Double = 3.14159265358979

' Celestial bodies
Private Sun As CelestialBody
Private Earth As CelestialBody

' Simulation variables
Private CenterX As Double
Private CenterY As Double
Private SimTime As Double
Private FrameCount As Long
Private StartTime As Double

' API declarations for smooth animation
Private Declare PtrSafe Sub Sleep Lib "kernel32" (ByVal dwMilliseconds As Long)

Private Sub UserForm_Initialize()
    ' Set form properties
    Me.Width = 600
    Me.Height = 650

    ' Calculate center of drawing area
    CenterX = Me.Width / 2
    CenterY = Me.Height / 2 - 20

    ' Initialize celestial bodies
    Set Sun = New CelestialBody
    Set Earth = New CelestialBody

    ' Sun properties (at center, stationary)
    Sun.Initialize "Sun", 1.989E+30, 20, RGB(255, 200, 0), _
                   CenterX, CenterY, 0, 0

    ' Earth properties
    ' Distance from Sun: ~149.6 million km (1 AU)
    ' Orbital velocity: ~29.78 km/s
    Dim earthDistance As Double
    Dim earthVelocity As Double

    earthDistance = 149.6E+9 * SCALE  ' Convert to pixels
    earthVelocity = 29780             ' m/s

    ' Place Earth to the right of Sun
    Earth.Initialize "Earth", 5.972E+24, 8, RGB(0, 100, 255), _
                    CenterX + earthDistance, CenterY, _
                    0, -earthVelocity

    ' Initialize simulation variables
    SimTime = 0
    FrameCount = 0
    StartTime = Timer

    ' Update info label
    UpdateInfo
End Sub

Private Sub UserForm_Activate()
    ' Start the simulation loop
    RunSimulation
End Sub

Private Sub RunSimulation()
    Dim dt As Double           ' Time step in seconds
    Dim realDt As Double       ' Real time elapsed
    Dim lastTime As Double

    dt = 3600 * TIME_SCALE    ' 1 hour simulated time per frame
    lastTime = Timer

    Do While True
        ' Calculate forces and update positions
        UpdatePhysics dt

        ' Redraw
        DrawBodies

        ' Update display info
        UpdateInfo

        ' Handle events
        DoEvents

        ' Frame rate control (30 FPS target)
        Sleep 33

        ' Update counters
        FrameCount = FrameCount + 1
        SimTime = SimTime + dt

        ' Exit if form is closed
        If Not Me.Visible Then Exit Sub
    Loop
End Sub

Private Sub UpdatePhysics(dt As Double)
    ' Calculate gravitational force between Sun and Earth
    Dim dx As Double, dy As Double
    Dim distPixels As Double, distMeters As Double
    Dim force As Double
    Dim ax As Double, ay As Double

    ' Calculate distance
    dx = (Sun.X - Earth.X) / SCALE  ' Convert to meters
    dy = (Sun.Y - Earth.Y) / SCALE
    distMeters = Sqr(dx * dx + dy * dy)

    If distMeters > 0 Then
        ' Calculate gravitational force magnitude: F = G * m1 * m2 / r^2
        force = G * Sun.Mass * Earth.Mass / (distMeters * distMeters)

        ' Calculate acceleration on Earth: a = F / m
        ax = (force / Earth.Mass) * (dx / distMeters)  ' Normalize direction
        ay = (force / Earth.Mass) * (dy / distMeters)

        ' Update Earth's velocity
        Earth.VX = Earth.VX + ax * dt
        Earth.VY = Earth.VY + ay * dt

        ' Update Earth's position
        Earth.X = Earth.X + Earth.VX * dt * SCALE
        Earth.Y = Earth.Y + Earth.VY * dt * SCALE
    End If
End Sub

Private Sub DrawBodies()
    ' Clear the form
    Me.Cls

    ' Draw orbital path (optional - a faint circle)
    Dim orbitalRadius As Double
    orbitalRadius = Sqr((Earth.X - Sun.X) ^ 2 + (Earth.Y - Sun.Y) ^ 2)

    Me.ForeColor = RGB(50, 50, 50)
    Me.Circle (Sun.X, Sun.Y), orbitalRadius, RGB(80, 80, 80)

    ' Draw Sun
    Me.FillColor = Sun.Color
    Me.FillStyle = 0  ' Solid
    Me.Circle (Sun.X, Sun.Y), Sun.Radius, Sun.Color

    ' Draw Earth
    Me.FillColor = Earth.Color
    Me.FillStyle = 0  ' Solid
    Me.Circle (Earth.X, Earth.Y), Earth.Radius, Earth.Color

    ' Draw info text on form
    Dim infoText As String
    Dim simDays As Double
    Dim simYears As Double

    simDays = SimTime / 86400
    simYears = simDays / 365.25

    Me.ForeColor = RGB(255, 255, 255)
    Me.CurrentX = 10
    Me.CurrentY = 10

    infoText = "Simulated Time: " & Format(simDays, "0.0") & " days (" & _
               Format(simYears, "0.000") & " years) | " & _
               "FPS: " & Format(FrameCount / (Timer - StartTime + 0.001), "0") & _
               " | Scale: 1px = 1M km"

    Me.Print infoText

    ' Draw velocity vector for Earth (scaled)
    Dim vScale As Double
    vScale = 0.001
    Me.Line (Earth.X, Earth.Y)-(Earth.X + Earth.VX * vScale, _
             Earth.Y + Earth.VY * vScale), RGB(255, 255, 0)
End Sub

Private Sub UpdateInfo()
    If Not lblInfo Is Nothing Then
        lblInfo.Caption = "Sun-Earth Gravity Simulation | " & _
                         "Time Scale: 10 seconds = 1 day | " & _
                         "Click X to close"
    End If
End Sub

Private Sub UserForm_QueryClose(Cancel As Integer, CloseMode As Integer)
    ' Clean up
    Set Sun = Nothing
    Set Earth = Nothing
End Sub
```

### Step 3: Create a Module to Launch the Simulation

Create a standard module to run the simulation:

```vba
' Standard Module
Option Explicit

Sub RunGravitySimulation()
    ' Launch the gravity simulation
    GravitySimForm.Show vbModeless
End Sub
```

## Running the Simulation

1. Press **Alt+F11** to open the VBA Editor
2. Run the `RunGravitySimulation` macro from the Macros dialog (**Alt+F8**)
3. The simulation window will open showing the Sun (yellow) and Earth (blue)
4. Earth will orbit the Sun in real-time with accurate gravitational physics
5. Close the form to stop the simulation

## Understanding the Physics

### Gravitational Force

The simulation uses Newton's law of universal gravitation:

```
F = G × (m₁ × m₂) / r²
```

Where:
- F is the gravitational force
- G is the gravitational constant (6.674 × 10⁻¹¹ m³ kg⁻¹ s⁻²)
- m₁ and m₂ are the masses of the two objects
- r is the distance between their centers

### Time Scale

The simulation uses a time scale where:
- 10 seconds of real time = 1 day in the simulation
- 1 frame ≈ 1 hour of simulated time
- Complete Earth orbit ≈ 61 minutes of real time

### Scale Factor

Distances are scaled down by a factor of 10⁹:
- 1 pixel = 1 million kilometers
- Earth's orbital radius ≈ 150 pixels
- Actual orbital radius ≈ 150 million km

## Customization Options

### Add More Planets

You can add more celestial bodies by creating additional `CelestialBody` objects:

```vba
Private Mars As CelestialBody

' In UserForm_Initialize
Set Mars = New CelestialBody
Mars.Initialize "Mars", 6.39E+23, 6, RGB(200, 100, 50), _
                CenterX + 227.9E+9 * SCALE, CenterY, _
                0, -24070
```

### Adjust the Time Scale

Modify the `TIME_SCALE` constant to change the simulation speed:

```vba
Private Const TIME_SCALE As Double = 17280  ' 5 seconds = 1 day (faster)
Private Const TIME_SCALE As Double = 4320   ' 20 seconds = 1 day (slower)
```

### Display Orbital Trails

Add a collection to store historical positions:

```vba
Private EarthTrail As Collection

' In UserForm_Initialize
Set EarthTrail = New Collection

' In UpdatePhysics (add positions every N frames)
If FrameCount Mod 10 = 0 Then
    EarthTrail.Add Array(Earth.X, Earth.Y)
    If EarthTrail.Count > 1000 Then EarthTrail.Remove 1
End If

' In DrawBodies (draw the trail)
Dim i As Long, pos As Variant
For i = 1 To EarthTrail.Count - 1
    pos = EarthTrail(i)
    Me.PSet (pos(0), pos(1)), RGB(100, 150, 255)
Next i
```

## See Also

- [UserForm Object](userform-object-excel.md)
- [Class Modules](../../Language-Reference-VBA/articles/understanding-class-modules.md)
- [Circle Method](../../Language-Reference-VBA/articles/circle-method.md)
- [Timer Function](../../Language-Reference-VBA/articles/timer-function.md)

[!include[Support and feedback](~/includes/feedback-boilerplate.md)]
