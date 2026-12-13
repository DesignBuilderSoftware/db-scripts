# Packaging a plug-in as a `.dbplugin`

A DesignBuilder plug-in is a compiled C# assembly that DesignBuilder loads from its User Plugins folder at start-up. Instead of asking users to copy files into that folder by hand, you can ship the plug-in as a single `.dbplugin` package, which users install, upgrade and remove from the Plugin Manager inside DesignBuilder.

> This applies to DesignBuilder versions that include the Plugin Manager. In other versions, install a plug-in by copying its files into `%LOCALAPPDATA%\DesignBuilder\User Plugins\<YourPluginName>\`, as described in the DesignBuilder help.

## What is in a package

A `.dbplugin` file is a zip archive that contains exactly two things:

| Entry | Contents |
|---|---|
| `manifest.json` | At the root of the archive. Describes the plug-in (see below). |
| `files/` | Everything that goes into the plug-in's folder: your plug-in assembly or assemblies and their dependencies. Sub-folders are kept. At least one `.dll` is required. |

Nothing else is allowed in the archive. A suggested file name is `<id>-<version>-<targetFramework>.dbplugin`, for example `Acme.HeatLoss-1.2.0-net48.dbplugin`, but DesignBuilder does not rely on the name.

## `manifest.json`

The manifest is a UTF-8 JSON file.

| Field | Required | Meaning |
|---|---|---|
| `manifestVersion` | Yes | Format version. Currently `1`. |
| `id` | Yes | Unique, stable identifier, e.g. `Acme.HeatLoss`. It becomes the plug-in's folder name and is how upgrades are recognised, so it must be a valid folder name: letters, digits, `.`, `_` and `-`, up to 100 characters. |
| `name` | Yes | Display name. |
| `version` | Yes | Numeric version of one to four parts, e.g. `1.2.0`. Used to tell an upgrade from a reinstall or a downgrade. |
| `targetFramework` | Yes | The framework the plug-in was built for, e.g. `net48`. Used to check compatibility with the DesignBuilder edition. |
| `author` | No | Shown to the user. |
| `description` | No | Shown to the user. |
| `minDesignBuilderVersion` | No | Earliest DesignBuilder version the plug-in supports. |

Fields that DesignBuilder does not recognise are ignored.

Example:

```json
{
  "manifestVersion": 1,
  "id": "Acme.HeatLoss",
  "name": "Heat Loss",
  "version": "1.2.0",
  "author": "Acme Engineering",
  "description": "Adds a heat-loss report.",
  "targetFramework": "net48",
  "minDesignBuilderVersion": "2027.1"
}
```

Choose the `id` once and never change it: a package with a different `id` installs as a separate plug-in instead of upgrading the old one.

## Folder layout

Lay out a staging folder like this, then zip its contents:

```
Acme.HeatLoss-1.2.0-net48/
├── manifest.json
└── files/
    ├── Acme.HeatLoss.dll
    ├── DB.Api.dll
    ├── DB.Extensibility.Contracts.dll
    └── (any other DLLs the plug-in needs)
```

`files/` holds the same files you would otherwise copy into `User Plugins\<YourPluginName>\`: the build output of your plug-in project, including `DB.Api.dll`, `DB.Extensibility.Contracts.dll` and any third-party libraries. `.pdb` files are optional.

### Several plug-ins in one package

One package installs one folder, and that folder can hold more than one plug-in. Each class that implements `IPlugin` or `IPlugin2` is a separate plug-in, so a single assembly can export several:

```
files/
├── Acme.Tools.dll                  ← contains two exported plug-in classes
├── DB.Api.dll
└── DB.Extensibility.Contracts.dll
```

The Plugin Manager then shows one row per plug-in class, and each can be made active or inactive on its own. Removing or upgrading acts on the whole package, and DesignBuilder lists every plug-in in it before the user confirms.

## Building a package

1. Build the plug-in in Release configuration. Make sure the output folder holds the plug-in assembly and everything it needs at run time.
2. Create a staging folder, copy the build output into `files/`, and leave out anything DesignBuilder does not need (for example `obj/`, XML documentation files and test projects).
3. Write `manifest.json` next to `files/`. Take `version` from your project's version so the two cannot drift apart.
4. Zip the **contents** of the staging folder, so that `manifest.json` is at the root of the archive rather than inside a top-level folder, and change the extension to `.dbplugin`.

A PowerShell example:

```powershell
$id  = 'Acme.HeatLoss'
$ver = '1.2.0'
$tfm = 'net48'

$stage = Join-Path $env:TEMP "dbplugin-$id"
Remove-Item $stage -Recurse -Force -ErrorAction SilentlyContinue
New-Item -ItemType Directory "$stage\files" | Out-Null

Copy-Item 'bin\Release\*' "$stage\files" -Recurse -Exclude '*.xml'
Copy-Item 'packaging\manifest.json' $stage

Compress-Archive -Path "$stage\*" -DestinationPath "$id-$ver-$tfm.zip" -Force
Move-Item "$id-$ver-$tfm.zip" "$id-$ver-$tfm.dbplugin" -Force
```

Before you ship, check that:

- the archive root contains only `manifest.json` and `files/`;
- there is at least one `.dll` under `files/`;
- no entry has an absolute path or uses `..` to point outside `files/`;
- `manifestVersion` is `1` and every required field is present.

DesignBuilder rejects a package that fails any of these checks, reports every problem it finds, and changes nothing on disk.

## Install and update behaviour

- **Install location.** A package is installed into `User Plugins\<id>\`. The plug-in loads the next time DesignBuilder starts.
- **Upgrade, reinstall or downgrade.** Installing over an existing copy with the same `id` is an upgrade, a reinstall or a downgrade, depending on `version`, and the user is told which before confirming.
- **Clean replacement.** Files from the previous version are not left behind: the plug-in's folder is replaced as a whole. If an install fails, the previous version stays intact.
- **Plug-ins in use.** DesignBuilder keeps loaded plug-in files locked. If a plug-in is in use, an upgrade or removal is queued and applied the next time DesignBuilder starts, before plug-ins are loaded. The user is told that a restart is needed and can undo the queued change before then. A plug-in installed during the current session can be upgraded or removed straight away.
- **Downloaded files.** Confirming an install counts as trusting the plug-in's files, so DesignBuilder does not ask about them again at start-up because they were downloaded from the internet.
- **Permissions.** If the user cannot write to the User Plugins folder, they are told that administrator rights are needed, and nothing changes.
- **Hand-copied plug-ins.** Plug-ins copied into User Plugins by hand still load as before. DesignBuilder will not upgrade or remove them, and warns before a package replaces one.

## The Plugin Manager

The Plugin Manager is opened from the **Plugins** menu, which also has a command to install a plug-in package directly. It lists every plug-in in the User Plugins folder, whether it was installed from a package or copied by hand, with these columns:

| Column | Contents |
|---|---|
| Active | Check box. Ticked plug-ins are loaded at start-up. |
| Plug-in | The `name` from the manifest (or the folder name for a hand-copied plug-in), followed by the class name when the folder holds more than one plug-in. |
| Version | The `version` from the manifest; blank for a hand-copied plug-in. |
| Source | *Package* or *Copied by hand*. |
| Status | For example *Loaded*, *Inactive*, *Failed to load*, *Not compatible with this version*, *Will be removed on restart*. |
| Folder | The plug-in's folder name. |

The commands are **Install from file**, **Remove**, **Undo pending change**, **Open folder** and **Close**.

- **Install from file** shows the package's name, version, author, id and description, what will happen (new install, upgrade, reinstall, downgrade, or replacing a hand-copied plug-in) and the folder it will go into, then asks the user to confirm. New plug-ins are active.
- **Active / inactive.** Unticking a plug-in keeps its files but stops DesignBuilder loading it from the next start. This works for hand-copied plug-ins too, and an upgrade or reinstall keeps the current choice.
- **Remove** is available for plug-ins installed from a package. Hand-copied plug-ins cannot be removed from the manager, but can be made inactive.
- Changes to loaded plug-ins, and changes to the Active check box, take effect when DesignBuilder restarts. The window shows how many changes are waiting.

At start-up, each plug-in loads independently: one that fails to load does not stop the others, and DesignBuilder offers to make it inactive. Holding down **Ctrl** while DesignBuilder starts offers to start without plug-ins, so a faulty plug-in can be made inactive.

## Tips for plug-in authors

- **Keep identifiers stable.** Keep the manifest `id` and your plug-in classes' namespaces and names the same across versions. The active or inactive choice is remembered per plug-in class, so renaming a class resets it.
- **Do not store settings in the install folder.** An upgrade replaces the plug-in's folder completely, and removing the plug-in deletes it. Keep user settings in a separate per-user folder.
- **Let users choose.** A folder can hold several plug-ins, but each one appears as its own row and can be turned off on its own, so make sure each plug-in class works without the others being active.

## See also

- [db-plugins](https://github.com/DesignBuilderSoftware/db-plugins) — example plug-in projects.
- DesignBuilder help: [Scripting](https://designbuilder.co.uk/helpv7.0/#Scripting.htm).
