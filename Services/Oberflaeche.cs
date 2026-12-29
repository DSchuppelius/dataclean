// Was die gemeinsame Oberfläche in jeder Datei voraussetzt. .NET 10 liefert das von selbst, .NET Framework nicht.
global using System;
global using System.Collections.Generic;
global using System.Drawing;
global using System.IO;
global using System.Linq;
global using System.Windows.Forms;
global using DesktopClasses.Oberflaeche;
using System.Runtime.CompilerServices;

namespace DataClean.Services {
    /// <summary>Stellt die gemeinsame Oberfläche (bibliotheken\netDesktopClasses) auf DataClean ein.</summary>
    internal static class Oberflaeche {
        // Läuft vor allem anderen in der Exe, damit auch Tests und die Vorschau dieselbe Oberfläche sehen.
        [ModuleInitializer]
        internal static void Einrichten() {
            Vorgaben.Uebersetzen = L.T;
            Vorgaben.FensterAufgebaut = FensterAufgebaut;
            Vorgaben.Darstellung = () => Properties.Settings.Default.themeOverride;
            // Die Einstellungen haben ein enges Zeilenraster, Felder in voller Höhe stießen aneinander.
            Vorgaben.Feldhoehe = 26;
            Vorgaben.RingAussen = Color.FromArgb(0x27, 0x93, 0xFF);
            Vorgaben.RingInnen = Color.FromArgb(0x68, 0xCC, 0xFF);
        }

        private static void FensterAufgebaut(Form fenster) {
            L.Bind(fenster);
            // Gezeichnete Texte (Überschriften, Tabellen, Auswahllisten) folgen einem Sprachwechsel beim Neuzeichnen.
            EventHandler sprachwechsel = (s, e) => fenster.Invalidate(true);
            L.Changed += sprachwechsel;
            fenster.Disposed += (s, e) => L.Changed -= sprachwechsel;
        }
    }
}

namespace System.Runtime.CompilerServices {
    // Der Compiler sucht das Attribut nur beim Namen, .NET Framework kennt es noch nicht.
    [AttributeUsage(AttributeTargets.Method)]
    internal sealed class ModuleInitializerAttribute : Attribute {
    }
}
