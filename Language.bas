Attribute VB_Name = "Language"
Option Explicit
Public Declare Function GetUserDefaultLCID Lib "kernel32" () As Long
'Public Declare Function GetUserDefaultUILanguage Lib "kernel32" () As Long
Global Const gcLANGSEED = 101

' frmAbout Strings
Global Const Lang_0 = 0     'WinSwim is set to English language
' frmAbout Strings
Global Const Lang_1 = 1     'This program has been used &1 days...
Global Const Lang_2 = 2     'Unregistered version ...
Global Const Lang_3 = 3     'Check for infor...
Global Const Lang_4 = 4     'Unregistered
Global Const Lang_5 = 5     'Multilicense
Global Const Lang_6 = 6     'Not Multilicense
Global Const Lang_7 = 7     'Warning Message
Global Const Lang_8 = 8     'Team
Global Const Lang_9 = 9     'User
Global Const Lang_10 = 10   'Email
Global Const Lang_11 = 11   'Serial
Global Const Lang_12 = 12   'OK (button)
Global Const Lang_13 = 13   'SysInfo (button)
Global Const Lang_14 = 14   'About WinSwim (Caption)
' frmAddSwimmer Strings
Global Const Lang_15 = 15   'No swimmers selected
Global Const Lang_16 = 16   'NOT FOUND
Global Const Lang_17 = 17   'swimmers inserted!
Global Const Lang_18 = 18   'All eligible swimmers are in event
Global Const Lang_19 = 19   'All eligible swimmers are in the meet!
Global Const Lang_20 = 20   'You cannot sort a table recordset!
Global Const Lang_21 = 21   'Enter Sort column:
Global Const Lang_22 = 22   'Setting new sort order
Global Const Lang_23 = 23   'Maximum sort combinations exceeded
Global Const Lang_24 = 24   'Error:
Global Const Lang_25 = 25   'Did you know...
Global Const Lang_26 = 26   '&Add (Button)
Global Const Lang_27 = 27   '&Cancel (Button)
Global Const Lang_28 = 28   'Add Active Excluded Athletes (Caption)
Global Const Lang_29 = 29   'Setup (toolbar button)
Global Const Lang_30 = 30   'Print (toolbar button)
Global Const Lang_31 = 31   'Close (toolbar button)
Global Const Lang_32 = 32   'Setup (toolbar tooltiptext)
Global Const Lang_33 = 33   'Print (toolbar tooltiptext)
Global Const Lang_34 = 34   'Options
' frmBrowse Strings
Global Const Lang_35 = 35   'Address
Global Const Lang_36 = 36   'Back (toolbar button)
Global Const Lang_37 = 37   'Forward (toolbar button)
Global Const Lang_38 = 38   'Stop (toolbar button)
Global Const Lang_39 = 39   'Refresh (toolbar button)
Global Const Lang_40 = 40   'Home (toolbar button)
Global Const Lang_41 = 41   'Search (toolbar button)
Global Const Lang_42 = 42   'Working...
' frmCEvents Strings
Global Const Lang_43 = 43   'Copy Aborted!
Global Const Lang_44 = 44   'Meet not selected!
Global Const Lang_45 = 45   '&Copy (button)
Global Const Lang_46 = 46   '
Global Const Lang_47 = 47   'No events to copy for selected meet!
Global Const Lang_48 = 48   'No entries to copy for selected meet!
Global Const Lang_49 = 49   'Continuing will..
Global Const Lang_50 = 50   'events/entries
Global Const Lang_51 = 51   'events
Global Const Lang_52 = 52   'Copy from this meet events to the currently active meet events:
Global Const Lang_53 = 53   'All Events
Global Const Lang_54 = 54   'Individual Events
Global Const Lang_55 = 55   'Relay Events
Global Const Lang_56 = 56   'Copy Entries Options
Global Const Lang_57 = 57   'Copy meet entries along with the events
Global Const Lang_58 = 58   'Update seed times if result time is a faster time
Global Const Lang_59 = 59   'Delete swimmers not placed or without times
Global Const Lang_60 = 60   'Copy Events and Entries (caption)
Global Const Lang_61 = 61   'Lang_53 tooltip
Global Const Lang_62 = 62   'Lang_54 tooltip
Global Const Lang_63 = 63   'Lang_55 tooltip
Global Const Lang_64 = 64   'Lang_57 tooltip
Global Const Lang_65 = 65   'Lang_58 tooltip
Global Const Lang_66 = 66   'Lang_59 tooltip
' frmChart Strings
Global Const Lang_67 = 67   'Value of series &1, point &2 = &3
Global Const Lang_68 = 68   'Hold down the CTRL key and mouse down to rotate the chart
Global Const Lang_69 = 69   'Select a point to see it's value
Global Const Lang_70 = 70   'Date:
Global Const Lang_71 = 71   'Best Times
Global Const Lang_72 = 72   'Times
Global Const Lang_73 = 73   'Meet:
Global Const Lang_74 = 74   'Select a point to see it's value...
Global Const Lang_75 = 75   'All Completed Meets
Global Const Lang_76 = 76   '&Print (button)
Global Const Lang_77 = 77   'Bar
Global Const Lang_78 = 78   'Line
Global Const Lang_79 = 79   'Area
Global Const Lang_80 = 80   'Step
Global Const Lang_81 = 81   'Combo
Global Const Lang_82 = 82   'Members Performance Charts - &1
' frmChartAgeGroup Strings
Global Const Lang_83 = 83   'No swimmers present!
Global Const Lang_84 = 84   'Members Age Group(&1)
Global Const Lang_85 = 85   'Chart Type:
Global Const Lang_86 = 86   'Charts:
Global Const Lang_87 = 87   'Age Groups:
Global Const Lang_88 = 88   'Age Groups Performance Charts
Global Const Lang_89 = 89   '
Global Const Lang_90 = 90   '
Global Const Lang_91 = 91   '
' frmCrystal Strings
Global Const Lang_92 = 92   'Crystal Report
Global Const Lang_93 = 93   'Unregistered version restricted to preview only!
Global Const Lang_94 = 94   'Creating data needed for report
Global Const Lang_95 = 95   'Meet data not available!
Global Const Lang_96 = 96   'Copy &1 to LANESLIPS table
Global Const Lang_97 = 97   'Copy &1 to EVENTS table
Global Const Lang_98 = 98   'Merging all meet results together
Global Const Lang_99 = 99   'No completed meets available for reporting
Global Const Lang_100 = 100 'Report Error: &1 table missing...
Global Const Lang_101 = 101
Global Const Lang_102 = 102
Global Const Lang_103 = 103
' frmDataGrid Strings
Global Const Lang_104 = 104 'Locked
Global Const Lang_105 = 105 'Data cannot be changed when...
Global Const Lang_106 = 106 '&1 - Maintenance
Global Const Lang_107 = 107 'Finals
Global Const Lang_108 = 108 'Prelims
Global Const Lang_109 = 109 'Yards
Global Const Lang_110 = 110 'SCM
Global Const Lang_111 = 111 'LCM
Global Const Lang_112 = 112 'Below 3000 ft
Global Const Lang_113 = 113 '3000-4250 ft
Global Const Lang_114 = 114 '4251-6500 ft
Global Const Lang_115 = 115 'Above 6500 ft
Global Const Lang_116 = 116 'Individual
Global Const Lang_117 = 117 'Relay
Global Const Lang_118 = 118 'Warning: Meets existing using...
Global Const Lang_119 = 119 'Informational: No meets exist using...
Global Const Lang_120 = 120 'Rename TeamName from &1 to &2
Global Const Lang_121 = 121 'Delete &1
Global Const Lang_122 = 122 'Not allowed to delete this record!
Global Const Lang_123 = 123 'Continuing will delete all the team...
Global Const Lang_124 = 124 'This is the active team!
Global Const Lang_125 = 125 'You can insert new records here!
Global Const Lang_126 = 126 '&1 changed
Global Const Lang_127 = 127 'Update record?
Global Const Lang_128 = 128 'Delete Current Row?
Global Const Lang_129 = 129 '
Global Const Lang_130 = 130 '
' frmEditBest Strings
Global Const Lang_131 = 131 'No best times available.
Global Const Lang_132 = 132 'Seed Time
Global Const Lang_133 = 133 '(Meter)
Global Const Lang_134 = 134 '(Yard)
Global Const Lang_135 = 135 'Swimmers Best Times
Global Const Lang_136 = 136 'Restore
Global Const Lang_137 = 137 'Search
Global Const Lang_138 = 138 'No entries for &1
Global Const Lang_139 = 139 'Search for a swimmers name
Global Const Lang_140 = 140 'Restore the entire list
Global Const Lang_141 = 141 '
Global Const Lang_142 = 142 '
Global Const Lang_143 = 143 '
' frmEvents Strings
Global Const Lang_144 = 144 'Duplicate events (&1)...
Global Const Lang_145 = 145 'Error occured in updating...
Global Const Lang_146 = 146 'Creating table
Global Const Lang_147 = 147 'Session:
Global Const Lang_148 = 148 'Stroke:
Global Const Lang_149 = 149 'Distance:
Global Const Lang_150 = 150 'Sex:
Global Const Lang_151 = 151 'Event Type:
Global Const Lang_152 = 152 'Reset
Global Const Lang_153 = 153 'Filters
Global Const Lang_154 = 154 'Import
Global Const Lang_155 = 155 'Rebuild Best Times
Global Const Lang_156 = 156 'Copy
Global Const Lang_157 = 157 'Import events from text files
Global Const Lang_158 = 158 'Set the time limits for events
Global Const Lang_159 = 159 'Copy events and entries...
Global Const Lang_160 = 160 '
Global Const Lang_161 = 161 '
Global Const Lang_162 = 162 '
' frmExport Strings
Global Const Lang_163 = 163 'Export Tables or Meet Entries/Results
Global Const Lang_164 = 164 'Tables:
Global Const Lang_165 = 165 'Meets:
Global Const Lang_166 = 166 'Events:
Global Const Lang_167 = 167 'Export events with meet entries
Global Const Lang_168 = 168 '&Export
Global Const Lang_169 = 169 'Exporting &1
Global Const Lang_170 = 170 'Export tables to comma delimited format
Global Const Lang_171 = 171 'Export meets to comma delimited or SDIF format
Global Const Lang_172 = 172 'Export events to ...
Global Const Lang_173 = 173 'Start Export
Global Const Lang_174 = 174 'Close dialog
Global Const Lang_175 = 175 'Save "&1" table into...
Global Const Lang_176 = 176 'Save "&1" meet entries into...
Global Const Lang_177 = 177 'Save "&1" meet events into...
Global Const Lang_178 = 178 'Text export failed for "&1" table!
Global Const Lang_179 = 179 'Text export (&1) successful for "&2"
Global Const Lang_180 = 180 'Text export faile for "&1" meet entries!
Global Const Lang_181 = 181 'Text export failed for "&1" meet events!
Global Const Lang_182 = 182 'Text export (&1 / &2) successful for "&3" meet
Global Const Lang_183 = 183 'Text export (&1) successful for "&2" meet entries
Global Const Lang_184 = 184 'Text export (&1) successful for "&2" meet events
Global Const Lang_185 = 185 '
Global Const Lang_186 = 186 '
Global Const Lang_187 = 187 '
Global Const Lang_188 = 188 '
Global Const Lang_189 = 189 '
' frmImport Strings
Global Const Lang_190 = 190 'Import Tables and Meet Entries/Events
Global Const Lang_191 = 191 'Merging imported data into...
Global Const Lang_192 = 192 '&Import
Global Const Lang_193 = 193 '&Cancel
Global Const Lang_194 = 194 'Sample Data from File
Global Const Lang_195 = 195 'Corrupted import file!
Global Const Lang_196 = 196 '&Close
Global Const Lang_197 = 197 '&1 format not handled
Global Const Lang_198 = 198 'Import of &1 (&2 records) into &3 table...
Global Const Lang_199 = 199 'Rebuilding best times
Global Const Lang_200 = 200 'Import failed!
Global Const Lang_201 = 201 'Appending entries into &1 meet...
Global Const Lang_202 = 202 'Replacing entries into &1 meet...
Global Const Lang_203 = 203 'Import aborte because...
Global Const Lang_204 = 204 'Meet not present...
Global Const Lang_205 = 205 'Continuing will update the...
Global Const Lang_206 = 206 'Critical Error (&1) importing : &2
Global Const Lang_207 = 207 '&Finish
Global Const Lang_208 = 208 'Start importing data
Global Const Lang_209 = 209 '
' frmLabels Strings
Global Const Lang_210 = 210 'Report file missing
Global Const Lang_211 = 211 '&1 : &2
Global Const Lang_212 = 212 '&1 : not found or invalid!
Global Const Lang_213 = 213 'Menu Overfflow : &1 : &2
Global Const Lang_214 = 214 'Copy &1 to events table
Global Const Lang_215 = 215 'Labels and Deck Cards
Global Const Lang_216 = 216 'Participation ribbons for Age...
Global Const Lang_217 = 217 'Sort Fields:
Global Const Lang_218 = 218 'Sort Order:
Global Const Lang_219 = 219 'Display with times only
Global Const Lang_220 = 220 'File
Global Const Lang_221 = 221 'Report
Global Const Lang_222 = 222 'Import completed successfully!
Global Const Lang_223 = 223 '1
Global Const Lang_224 = 224 '2
Global Const Lang_225 = 225 '3
Global Const Lang_226 = 226 '4
Global Const Lang_227 = 227 '5
' frmLanes Strings
Global Const Lang_228 = 228 'Set Lane
Global Const Lang_229 = 229 'Lane:
Global Const Lang_230 = 230 '1
Global Const Lang_231 = 231 '2
' frmLEvents Strings
Global Const Lang_232 = 232 'Load Time Standards
Global Const Lang_233 = 233 'TimeClass:
Global Const Lang_234 = 234 'LowTime
Global Const Lang_235 = 235 'HighTime
Global Const Lang_236 = 236 'Both
Global Const Lang_237 = 237 'Pressing the load button...
Global Const Lang_238 = 238 '&Load
Global Const Lang_239 = 239 'Rebuild
Global Const Lang_240 = 240 'C&lear
Global Const Lang_241 = 241 'Set Standards
Global Const Lang_242 = 242 '1
Global Const Lang_243 = 243 '2
Global Const Lang_244 = 244 '3
Global Const Lang_245 = 245 '4
' frmManualEntries Strings
Global Const Lang_246 = 246 'Medley Relay Stroke Order
Global Const Lang_247 = 247 'No entries to delete
Global Const Lang_248 = 248 'Error deleting &1
Global Const Lang_249 = 249 'Previously,...
Global Const Lang_250 = 250 'Already exist or key not unique
Global Const Lang_251 = 251 'Best Medley Relay Team
Global Const Lang_252 = 252 'Create
Global Const Lang_253 = 253 'Delete
Global Const Lang_254 = 254 'Seed
Global Const Lang_255 = 255 'Close
Global Const Lang_256 = 256 'Create entries for events
Global Const Lang_257 = 257 'Delete all entries
Global Const Lang_258 = 258 'Seed entries
Global Const Lang_259 = 259 '
Global Const Lang_260 = 260 '
Global Const Lang_261 = 261 'Insert heat...
Global Const Lang_262 = 262 'Set lane...
Global Const Lang_263 = 263 'Refresh
Global Const Lang_264 = 264 '1
Global Const Lang_265 = 265 '2
Global Const Lang_266 = 266 '3
Global Const Lang_267 = 267 '4
Global Const Lang_268 = 268 '5
' frmMDI Strings
Global Const Lang_269 = 269 'Save Registry File (*reg)
Global Const Lang_270 = 270 'Save Registry File as...
Global Const Lang_271 = 271 'Crystal Reports Version (&1) is incorrect!\n\nMust be (&2) version for WinSwim to function correctly.\nPlease uninstall incompatible Crystal Reports and reinstall WinSwim to correct.
Global Const Lang_272 = 272 'Critical Error: &1 table unavailable!
Global Const Lang_273 = 273 'Critical Error: The "&1" file not present or has errors loading table definitions!
Global Const Lang_274 = 274 'Critical Error: The "&1" file not present or has errors loading SQL statements!
Global Const Lang_275 = 275 'Critical Error: Error = "&1" occurred.\n\nThis may be caused by WinSwim not installed correctly.\n\nPlease contact WinSwim support if this error continues.
Global Const Lang_276 = 276 'Critical Error: Error = "&1" occurred.\n\nThis may be caused by an incorrect version of MS Jet 4.0 and/or MDAC 2.6 or greater is not installed.\n\nPlease contact WinSwim support if this error continues.
Global Const Lang_277 = 277 'Open Database
Global Const Lang_278 = 278 'Create Database
Global Const Lang_279 = 279 'Delete Database
Global Const Lang_280 = 280 'Delete error "&1" occurred!
Global Const Lang_281 = 281 'Exit
Global Const Lang_282 = 282 'Rebuild Completed
Global Const Lang_283 = 283 'WinSwim Team & Meet Manager
Global Const Lang_284 = 284 'Continuing will update the\n\n&1 database.\n\nThis process will rebuild the best times for each swimmer.\n\nDo you want to continue?
Global Const Lang_285 = 285 'Save Database as...
Global Const Lang_286 = 286 'Ready for new swimming season
Global Const Lang_287 = 287 'Resetting flags for meets
Global Const Lang_288 = 288 'Resetting flags for meets failed!
Global Const Lang_289 = 289 'Rebuilding best times
Global Const Lang_290 = 290 'Rebuilding best times failed!
Global Const Lang_291 = 291 'Rebuild best times?
Global Const Lang_292 = 292 'Debugging Activated!
Global Const Lang_293 = 293 'Registration Disabled!
Global Const Lang_294 = 294 'Merge Activated!
Global Const Lang_295 = 295 'Disable Calendar Control!
Global Const Lang_296 = 296 '/d - Debug \n/dc - disable calendar control\n/rd - registration disabled\n/m - merge enabled\n
Global Const Lang_297 = 297 '"&1" is unknown option
Global Const Lang_298 = 298 'Deleting season meet results
Global Const Lang_299 = 299 'Deleting meet results failed
Global Const Lang_300 = 300 'Update for new season failed
Global Const Lang_301 = 301 'Delete last seasons meet results?
Global Const Lang_302 = 302 'Recalculate swimmers age?
Global Const Lang_303 = 303 'Are you sure?
Global Const Lang_304 = 304 'Continuing will update the\n\n&1 database.\n\nThis process will reset all swimmers times to zeros,\nrecalculate ages, delete meet results and prepare\nthe system for a new season.\n\nDo you want to continue?
Global Const Lang_305 = 305 'Access Denied!
Global Const Lang_306 = 306 'Resetting swimmers times and verifying age
Global Const Lang_307 = 307 '&File
Global Const Lang_308 = 308 '&Edit
Global Const Lang_309 = 309 '&View
Global Const Lang_310 = 310 '&Meet
Global Const Lang_311 = 311 '&Tools
Global Const Lang_312 = 312 '&Window
Global Const Lang_313 = 313 '&Help
Global Const Lang_314 = 314 '&About
Global Const Lang_315 = 315 '&Search...
Global Const Lang_316 = 316 '&Documentation
Global Const Lang_317 = 317 'Select All Teams
Global Const Lang_318 = 318 'Suppress
Global Const Lang_319 = 319 'Backup registration && personal data
Global Const Lang_320 = 320 'Enter your serial number...
Global Const Lang_321 = 321 'Close All &Windows
Global Const Lang_322 = 322 '&Arrange Icons
Global Const Lang_323 = 323 '&Tile
Global Const Lang_324 = 324 '&Cascade
Global Const Lang_325 = 325 'Send Error
Global Const Lang_326 = 326 '&Copy Meets && Events
Global Const Lang_327 = 327 '&New Season
Global Const Lang_328 = 328 'Rebuild &BestTimes
Global Const Lang_329 = 329 'Update Best Time
Global Const Lang_330 = 330 'Results &Explorer
Global Const Lang_331 = 331 'Print &Labels && Deck Cards
Global Const Lang_332 = 332 'S&eed...
Global Const Lang_333 = 333 '&Create entries...
Global Const Lang_334 = 334 '&Select a meet...
Global Const Lang_335 = 335 '&Wizard...
Global Const Lang_336 = 336 '&Report...
Global Const Lang_337 = 337 '&Age Group
Global Const Lang_338 = 338 '&Athletes
Global Const Lang_339 = 339 '&Charts
Global Const Lang_340 = 340 'Status Bar
Global Const Lang_341 = 341 'Tool Bar
Global Const Lang_342 = 342 '&Options...
Global Const Lang_343 = 343 '&Defaults
Global Const Lang_344 = 344 '&Meet Characteristics
Global Const Lang_345 = 345 'T&imes
Global Const Lang_346 = 346 '&Teams
Global Const Lang_347 = 347 '&Meets
Global Const Lang_348 = 348 '&Events
Global Const Lang_349 = 349 '&BestTimes
Global Const Lang_350 = 350 '&Athletes
Global Const Lang_351 = 351 'E&xit...
Global Const Lang_352 = 352 'Print Set&up...
Global Const Lang_353 = 353 '&Repair...
Global Const Lang_354 = 354 'Team Scores
Global Const Lang_355 = 355 '&Repair/Compress Database
Global Const Lang_356 = 356 '&Delete
Global Const Lang_357 = 357 'Save &As...
Global Const Lang_358 = 358 '&Save
Global Const Lang_359 = 359 'Delete &All
Global Const Lang_360 = 360 '&Open....
Global Const Lang_361 = 361 '&New...
Global Const Lang_362 = 362 'Open
Global Const Lang_363 = 363 'Reports
Global Const Lang_364 = 364 'Athletes
Global Const Lang_365 = 365 'BestTimes
Global Const Lang_366 = 366 'Explorer
Global Const Lang_367 = 367 'Wizard
Global Const Lang_368 = 368 'Events
Global Const Lang_369 = 369 'Teams
Global Const Lang_370 = 370 'Meets
Global Const Lang_371 = 371 'Last Season
Global Const Lang_372 = 372 'Open the database
Global Const Lang_373 = 373 'View custom reports, labels and deck cards
Global Const Lang_374 = 374 'modify the swimmers
Global Const Lang_375 = 375 'View the swimmers best times in events
Global Const Lang_376 = 376 'Meet Explorer
Global Const Lang_377 = 377 'Walk throug the meet steps
Global Const Lang_378 = 378 'Create and modify events
Global Const Lang_379 = 379 'Create and modify teams
Global Const Lang_380 = 380 'Create and modify meets
Global Const Lang_381 = 381 'Exit Software
Global Const Lang_382 = 382 '1
Global Const Lang_383 = 383 '2
Global Const Lang_384 = 384 '3
Global Const Lang_385 = 385 '4
Global Const Lang_386 = 386 '5
' frmMeet
Global Const Lang_387 = 387 'MeetID
Global Const Lang_388 = 388 'Desc:
Global Const Lang_389 = 389 'Course:
Global Const Lang_390 = 390 'Meet Date:
Global Const Lang_391 = 391 'Table Name:
Global Const Lang_392 = 392 'Meet Properties
Global Const Lang_393 = 393 'Teams
Global Const Lang_394 = 394 'Include these teams in the meet:
Global Const Lang_395 = 395 'Qualifying Times
Global Const Lang_396 = 396 'Enforce qualifying times
Global Const Lang_397 = 397 'Swimmers with zero best times are assumed to be qualified.
Global Const Lang_398 = 398 'Swimmers faster or equal to LowTime are qualified
Global Const Lang_399 = 399 'Swimmers slower or equal to HighTime are qualified
Global Const Lang_400 = 400 'Both criteria above are true to be qualified
Global Const Lang_401 = 401 'Maximum Entries
Global Const Lang_402 = 402 'Enforce maximum entries by swimmer
Global Const Lang_403 = 403 'Maximum individual entries
Global Const Lang_404 = 404 'Maximum relay entries
Global Const Lang_405 = 405 'Maximum combined individual and relay entries
Global Const Lang_406 = 406 'Action on unqualified entries
Global Const Lang_407 = 407 'Delete non-qualified or maximum entries from meet results
Global Const Lang_408 = 408 'Set non-qualified or exceeded entries to inactive status
Global Const Lang_409 = 409 'C&reate...
Global Const Lang_410 = 410 '&Cancel
Global Const Lang_411 = 411 'Create automatic meet entries for - "&1"
Global Const Lang_412 = 412 '&1   (Create Date: &2)
Global Const Lang_413 = 413 '&1 meet entries created!
Global Const Lang_414 = 414 'Normalized Seed Times Failed!
Global Const Lang_415 = 415 'No entries created, change criteria and try again!
Global Const Lang_416 = 416 'An error occurred creating meet entries.  Verify that you have entered some\nswimmers and the qualifed events for these swimmers before trying again.\n\nIf the problem persists, press "Yes" to contact WinSwim support.
Global Const Lang_417 = 417 'Previously, on &1 you created entries for:\n\n&2\n\nYou've already created the entries tables for entering the\nplace and time results for this meet.  There could be data\nentered that will be lost if you continue.\n\nEnter "Yes" to re-create the entries?
Global Const Lang_418 = 418 'Must select at least one team!
Global Const Lang_419 = 419 '1
Global Const Lang_420 = 420 '2
' frmMeetList
Global Const Lang_421 = 421 '3
Global Const Lang_422 = 422 '4
Global Const Lang_423 = 423 '5
Global Const Lang_424 = 424 'Select My Meet
Global Const Lang_425 = 425 '&Ok
Global Const Lang_426 = 426 '&Cancel
Global Const Lang_427 = 427 'Meet
Global Const Lang_428 = 428 'Set Active
Global Const Lang_429 = 429 'Properties
Global Const Lang_430 = 430 '1
Global Const Lang_431 = 431 '2
' frmMeetProperties
Global Const Lang_432 = 432 'Active
Global Const Lang_433 = 433 'Inactive
Global Const Lang_434 = 434 'Updated
Global Const Lang_435 = 435 'Open
Global Const Lang_436 = 436 '< Not created yet >
Global Const Lang_437 = 437 '1
Global Const Lang_438 = 438 '2
Global Const Lang_439 = 439 '3
' frmMembers
Global Const Lang_440 = 440 '*Age = as of
Global Const Lang_441 = 441 'Restore
Global Const Lang_442 = 442 'Find...
Global Const Lang_443 = 443 'email addresses copied to the clipboard
Global Const Lang_444 = 444 'No email address found!
Global Const Lang_445 = 445 'Are you sure you want to delete team "&1"
Global Const Lang_446 = 446 'Are you sure you want to delete member "&1"
Global Const Lang_447 = 447 'Are you sure you want to delete team "&1" with age >= &2 and <= &3
Global Const Lang_448 = 448 'ID
Global Const Lang_449 = 449 'Reassign all swimmers IDNumbers
Global Const Lang_450 = 450 'Find
Global Const Lang_451 = 451 'Find a swimmer using the swimmers name
Global Const Lang_452 = 452 'Setup
Global Const Lang_453 = 453 'Setup the page layout properties
Global Const Lang_454 = 454 'Print
Global Const Lang_455 = 455 'Print the grid
Global Const Lang_456 = 456 'Close
Global Const Lang_457 = 457 'Close the dialog
Global Const Lang_458 = 458 'File
Global Const Lang_459 = 459 '&Print
Global Const Lang_460 = 460 'Print Set&up...
Global Const Lang_461 = 461 'Close
Global Const Lang_462 = 462 'Edit
Global Const Lang_463 = 463 '&Find...
Global Const Lang_464 = 464 'Generate ID's
Global Const Lang_465 = 465 '&Window
Global Const Lang_466 = 466 'Cascade
Global Const Lang_467 = 467 'Tile
Global Const Lang_468 = 468 'Popup
Global Const Lang_469 = 469 'Copy Email
Global Const Lang_470 = 470 'Delete
Global Const Lang_471 = 471 'Refresh
Global Const Lang_472 = 472 'Set Active
Global Const Lang_473 = 473 '1
Global Const Lang_474 = 474 '2
Global Const Lang_475 = 475 '3
Global Const Lang_476 = 476 '
' frmOptions
Global Const Lang_477 = 477 '
Global Const Lang_478 = 478 '
Global Const Lang_479 = 479 '
Global Const Lang_480 = 480 '
Global Const Lang_481 = 481 '
Global Const Lang_482 = 482 '
Global Const Lang_483 = 483 '
Global Const Lang_484 = 484 '
Global Const Lang_485 = 485 '
Global Const Lang_486 = 486 '
'Global Const Lang_487 = 487 '
Global Const Lang_488 = 488 '
Global Const Lang_489 = 489 '
Global Const Lang_490 = 490 '
Global Const Lang_491 = 491 '
Global Const Lang_492 = 492 '
Global Const Lang_493 = 493 '
Global Const Lang_494 = 494 '
Global Const Lang_495 = 495 '
Global Const Lang_496 = 496 '
Global Const Lang_497 = 497 '
Global Const Lang_498 = 498 '
Global Const Lang_499 = 499 '
Global Const Lang_500 = 500 '
Global Const Lang_501 = 501 '
'Global Const Lang_502 = 502 '
Global Const Lang_503 = 503 '
Global Const Lang_504 = 504 '
Global Const Lang_505 = 505 '
Global Const Lang_506 = 506 '
Global Const Lang_507 = 507 '
Global Const Lang_508 = 508 '
Global Const Lang_509 = 509 '
Global Const Lang_510 = 510 '
Global Const Lang_511 = 511 '
Global Const Lang_512 = 512 '
Global Const Lang_513 = 513 '
Global Const Lang_514 = 514 '
Global Const Lang_515 = 515 '
Global Const Lang_516 = 516 '
Global Const Lang_517 = 517 '
Global Const Lang_518 = 518 '
Global Const Lang_519 = 519 '
Global Const Lang_520 = 520 '
Global Const Lang_521 = 521 '
Global Const Lang_522 = 522 '
Global Const Lang_523 = 523 '
Global Const Lang_524 = 524 '
Global Const Lang_525 = 525 '
Global Const Lang_526 = 526 '
Global Const Lang_527 = 527 '
Global Const Lang_528 = 528 '
Global Const Lang_529 = 529 '
Global Const Lang_530 = 530 '
Global Const Lang_531 = 531 '
Global Const Lang_532 = 532 '
Global Const Lang_533 = 533 '
Global Const Lang_534 = 534 '
Global Const Lang_535 = 535 '
Global Const Lang_536 = 536 '
Global Const Lang_537 = 537 '
Global Const Lang_538 = 538 '
Global Const Lang_539 = 539 '
Global Const Lang_540 = 540 '
Global Const Lang_541 = 541 '
Global Const Lang_542 = 542 '
Global Const Lang_543 = 543 '
Global Const Lang_544 = 544 '
Global Const Lang_545 = 545 '
Global Const Lang_546 = 546 '
Global Const Lang_547 = 547 '
' frmPassword
Global Const Lang_548 = 548 '
Global Const Lang_549 = 549 '
' frmRegister
Global Const Lang_550 = 550 '
Global Const Lang_551 = 551 '
Global Const Lang_552 = 552 '
Global Const Lang_553 = 553 '
Global Const Lang_554 = 554 '
Global Const Lang_555 = 555 '
Global Const Lang_556 = 556 '
Global Const Lang_557 = 557 '
Global Const Lang_558 = 558 '
Global Const Lang_559 = 559 '
Global Const Lang_560 = 560 '
Global Const Lang_561 = 561 '
Global Const Lang_562 = 562 '
Global Const Lang_563 = 563 '
Global Const Lang_564 = 564 '
Global Const Lang_565 = 565 '
Global Const Lang_566 = 566 '
Global Const Lang_567 = 567 '
Global Const Lang_568 = 568 '
Global Const Lang_569 = 569 '
' frmResults
Global Const Lang_570 = 570 '
Global Const Lang_571 = 571 '
Global Const Lang_572 = 572 '
Global Const Lang_573 = 573 '
Global Const Lang_574 = 574 '
Global Const Lang_575 = 575 '
Global Const Lang_576 = 576 '
Global Const Lang_577 = 577 '
Global Const Lang_578 = 578 '
Global Const Lang_579 = 579 '
Global Const Lang_580 = 580 '
Global Const Lang_581 = 581 '
Global Const Lang_582 = 582 '
Global Const Lang_583 = 583 '
Global Const Lang_584 = 584 '
Global Const Lang_585 = 585 '
'Global Const Lang_586 = 586 '
Global Const Lang_587 = 587 '
Global Const Lang_588 = 588 '
Global Const Lang_589 = 589 '
Global Const Lang_590 = 590 '
Global Const Lang_591 = 591 '
Global Const Lang_592 = 592 '
Global Const Lang_593 = 593 '
'Global Const Lang_594 = 594 '
Global Const Lang_595 = 595 '
Global Const Lang_596 = 596 '
Global Const Lang_597 = 597 '
Global Const Lang_598 = 598 '
Global Const Lang_599 = 599 '
Global Const Lang_600 = 600 '
Global Const Lang_601 = 601 '
Global Const Lang_602 = 602 '
Global Const Lang_603 = 603 '
'Global Const Lang_604 = 604 '
Global Const Lang_605 = 605 '
Global Const Lang_606 = 606 '
Global Const Lang_607 = 607 '
Global Const Lang_608 = 608 '
Global Const Lang_609 = 609 '
Global Const Lang_610 = 610 '
Global Const Lang_611 = 611 '
Global Const Lang_612 = 612 '
Global Const Lang_613 = 613 '
Global Const Lang_614 = 614 '
Global Const Lang_615 = 615 '
Global Const Lang_616 = 616 '
Global Const Lang_617 = 617 '
Global Const Lang_618 = 618 '
Global Const Lang_619 = 619 '
' frmSDIFErr
Global Const Lang_620 = 620 '
Global Const Lang_621 = 621 '
Global Const Lang_622 = 622 '
Global Const Lang_623 = 623 '
Global Const Lang_624 = 624 '
Global Const Lang_625 = 625 '
Global Const Lang_626 = 626 '
Global Const Lang_627 = 627 '
Global Const Lang_628 = 628 '
Global Const Lang_629 = 629 '
Global Const Lang_630 = 630 '
Global Const Lang_631 = 631 '
Global Const Lang_632 = 632 '
Global Const Lang_633 = 633 '
' frmSeed
Global Const Lang_634 = 634 '
Global Const Lang_635 = 635 '
Global Const Lang_636 = 636 '
Global Const Lang_637 = 637 '
Global Const Lang_638 = 638 '
Global Const Lang_639 = 639 '
Global Const Lang_640 = 640 '
Global Const Lang_641 = 641 '
Global Const Lang_642 = 642 '
Global Const Lang_643 = 643 '
Global Const Lang_644 = 644 '
Global Const Lang_645 = 645 '
Global Const Lang_646 = 646 '
'Global Const Lang_647 = 647 '
Global Const Lang_648 = 648 '
Global Const Lang_649 = 649 '
Global Const Lang_650 = 650 '
Global Const Lang_651 = 651 '
Global Const Lang_652 = 652 '
Global Const Lang_653 = 653 ' Show Only Active Team
'Global Const Lang_654 = 654 '
Global Const Lang_655 = 655 '
Global Const Lang_656 = 656 '
Global Const Lang_657 = 657 '
Global Const Lang_658 = 658 '
Global Const Lang_659 = 659 '
Global Const Lang_660 = 660 '
' frmTeam
Global Const Lang_661 = 661 '
Global Const Lang_662 = 662 '
Global Const Lang_663 = 663 '
Global Const Lang_664 = 664 '
'Global Const Lang_665 = 665 '
Global Const Lang_666 = 666 '
Global Const Lang_667 = 667 '
Global Const Lang_668 = 668 '
Global Const Lang_669 = 669 '
Global Const Lang_670 = 670 '
Global Const Lang_671 = 671 '
Global Const Lang_672 = 672 '
Global Const Lang_673 = 673 '
Global Const Lang_674 = 674 '
Global Const Lang_675 = 675 '
Global Const Lang_676 = 676 '
Global Const Lang_677 = 677 '
Global Const Lang_678 = 678 '
Global Const Lang_679 = 679 '
Global Const Lang_680 = 680 '
Global Const Lang_681 = 681 '
Global Const Lang_682 = 682 '
Global Const Lang_683 = 683 '
Global Const Lang_684 = 684 '
' frmTimes
Global Const Lang_685 = 685 '
Global Const Lang_686 = 686 '
Global Const Lang_687 = 687 '
Global Const Lang_688 = 688 '
Global Const Lang_689 = 689 '
Global Const Lang_690 = 690 '
Global Const Lang_691 = 691 '
Global Const Lang_692 = 692 '
Global Const Lang_693 = 693 '
Global Const Lang_694 = 694 '
Global Const Lang_695 = 695 '
Global Const Lang_696 = 696 '
Global Const Lang_697 = 697 '
Global Const Lang_698 = 698 '
Global Const Lang_699 = 699 '
Global Const Lang_700 = 700 '
Global Const Lang_701 = 701 '
Global Const Lang_702 = 702 '
Global Const Lang_703 = 703 '
Global Const Lang_704 = 704 '
Global Const Lang_705 = 705 '
Global Const Lang_706 = 706 '
Global Const Lang_707 = 707 '
Global Const Lang_708 = 708 '
Global Const Lang_709 = 709 '
Global Const Lang_710 = 710 '
Global Const Lang_711 = 711 '
Global Const Lang_712 = 712 '
Global Const Lang_713 = 713 '
Global Const Lang_714 = 714 '
Global Const Lang_715 = 715 '
Global Const Lang_716 = 716 '
Global Const Lang_717 = 717 '
Global Const Lang_718 = 718 '
Global Const Lang_719 = 719 '
Global Const Lang_720 = 720 '
Global Const Lang_721 = 721 '
Global Const Lang_722 = 722 '
Global Const Lang_723 = 723 '
Global Const Lang_724 = 724 '
Global Const Lang_725 = 725 '
Global Const Lang_726 = 726 '
Global Const Lang_727 = 727 '
Global Const Lang_728 = 728 '
Global Const Lang_729 = 729 '
Global Const Lang_730 = 730 '
Global Const Lang_731 = 731 '
Global Const Lang_732 = 732 '
Global Const Lang_733 = 733 '
Global Const Lang_734 = 734 '
Global Const Lang_735 = 735 '
Global Const Lang_736 = 736 '
Global Const Lang_737 = 737 '
Global Const Lang_738 = 738 '
Global Const Lang_739 = 739 '
Global Const Lang_740 = 740 '
Global Const Lang_741 = 741 '
Global Const Lang_742 = 742 '
Global Const Lang_743 = 743 '
Global Const Lang_744 = 744 '
Global Const Lang_745 = 745 '
Global Const Lang_746 = 746 '
Global Const Lang_747 = 747 '
Global Const Lang_748 = 748 '
Global Const Lang_749 = 749 '
Global Const Lang_750 = 750 '
Global Const Lang_751 = 751 '
Global Const Lang_752 = 752 '
Global Const Lang_753 = 753 '
Global Const Lang_754 = 754 '
Global Const Lang_755 = 755 '
Global Const Lang_756 = 756 '
Global Const Lang_757 = 757 '
Global Const Lang_758 = 758 '
Global Const Lang_759 = 759 '
Global Const Lang_760 = 760 '
Global Const Lang_761 = 761 '
Global Const Lang_762 = 762 '
Global Const Lang_763 = 763 '
Global Const Lang_764 = 764 '
Global Const Lang_765 = 765 '
Global Const Lang_766 = 766 '
Global Const Lang_767 = 767 '
Global Const Lang_768 = 768 '
Global Const Lang_769 = 769 '
Global Const Lang_770 = 770 '
Global Const Lang_771 = 771 '
Global Const Lang_772 = 772 '
Global Const Lang_773 = 773 '
Global Const Lang_774 = 774 '
Global Const Lang_775 = 775 '
Global Const Lang_776 = 776 '
Global Const Lang_777 = 777 '
Global Const Lang_778 = 778 '
Global Const Lang_779 = 779 '
Global Const Lang_780 = 780 '
Global Const Lang_781 = 781 '
Global Const Lang_782 = 782 '
Global Const Lang_783 = 783 '
Global Const Lang_784 = 784 '
Global Const Lang_785 = 785 '
Global Const Lang_786 = 786 '
Global Const Lang_787 = 787 '
Global Const Lang_788 = 788 '
Global Const Lang_789 = 789 '
Global Const Lang_790 = 790 '
Global Const Lang_791 = 791 '
Global Const Lang_792 = 792 '
Global Const Lang_793 = 793 '
Global Const Lang_794 = 794 '
Global Const Lang_795 = 795 '
Global Const Lang_796 = 796 '
Global Const Lang_797 = 797 '
Global Const Lang_798 = 798 '
Global Const Lang_799 = 799 '
Global Const Lang_800 = 800 '
Global Const Lang_801 = 801 '
Global Const Lang_802 = 802 '
Global Const Lang_803 = 803 '
Global Const Lang_804 = 804 '
Global Const Lang_805 = 805 '
Global Const Lang_806 = 806 '
Global Const Lang_807 = 807 '
Global Const Lang_808 = 808 '
Global Const Lang_809 = 809 '
Global Const Lang_810 = 810 '
Global Const Lang_811 = 811 '
Global Const Lang_812 = 812 '
Global Const Lang_813 = 813 '
Global Const Lang_814 = 814 '
Global Const Lang_815 = 815 '
Global Const Lang_816 = 816 '
Global Const Lang_817 = 817 '
Global Const Lang_818 = 818 '
Global Const Lang_819 = 819 '
Global Const Lang_820 = 820 '
Global Const Lang_821 = 821 '
Global Const Lang_822 = 822 '
Global Const Lang_823 = 823 '
Global Const Lang_824 = 824 '
Global Const Lang_825 = 825 '
Global Const Lang_826 = 826 '
Global Const Lang_827 = 827 '
Global Const Lang_828 = 828 '
Global Const Lang_829 = 829 '
Global Const Lang_830 = 830 '
Global Const Lang_831 = 831 '
Global Const Lang_832 = 832 '
Global Const Lang_833 = 833 '
Global Const Lang_834 = 834 '
Global Const Lang_835 = 835 '
Global Const Lang_836 = 836 '
Global Const Lang_837 = 837 '
Global Const Lang_838 = 838 '
Global Const Lang_839 = 839 '
Global Const Lang_840 = 840 '
Global Const Lang_841 = 841 '
Global Const Lang_842 = 842 '
Global Const Lang_843 = 843 '
Global Const Lang_844 = 844 '
Global Const Lang_845 = 845 '
Global Const Lang_846 = 846 '
Global Const Lang_847 = 847 '
Global Const Lang_848 = 848 '
Global Const Lang_849 = 849 '
Global Const Lang_850 = 850 '
Global Const Lang_851 = 851 '
Global Const Lang_852 = 852 '
Global Const Lang_853 = 853 '
Global Const Lang_854 = 854 '
Global Const Lang_855 = 855 '
Global Const Lang_856 = 856 '
Global Const Lang_857 = 857 '
Global Const Lang_858 = 858 '
Global Const Lang_859 = 859 '
Global Const Lang_860 = 860 '
Global Const Lang_861 = 861 '
Global Const Lang_862 = 862 '
Global Const Lang_863 = 863 '
Global Const Lang_864 = 864 '
Global Const Lang_865 = 865 '
Global Const Lang_866 = 866 '
Global Const Lang_867 = 867 '
Global Const Lang_868 = 868 '
Global Const Lang_869 = 869 '
Global Const Lang_870 = 870 '
Global Const Lang_871 = 871 '
Global Const Lang_872 = 872 '
Global Const Lang_873 = 873 '
Global Const Lang_874 = 874 '
Global Const Lang_875 = 875 '
Global Const Lang_876 = 876 '
Global Const Lang_877 = 877 '
Global Const Lang_878 = 878 '
Global Const Lang_879 = 879 '
Global Const Lang_880 = 880 '
Global Const Lang_881 = 881 '
Global Const Lang_882 = 882 '
Global Const Lang_883 = 883 '
Global Const Lang_884 = 884 '
Global Const Lang_885 = 885 '
Global Const Lang_886 = 886 '
Global Const Lang_887 = 887 '
Global Const Lang_888 = 888 '
Global Const Lang_889 = 889 '
Global Const Lang_890 = 890 '
Global Const Lang_891 = 891 '
Global Const Lang_892 = 892 '
Global Const Lang_893 = 893 '
Global Const Lang_894 = 894 '
Global Const Lang_895 = 895 '
Global Const Lang_896 = 896 '
Global Const Lang_897 = 897 '
Global Const Lang_898 = 898 '
Global Const Lang_899 = 899 '
Global Const Lang_900 = 900
Global Const Lang_901 = 901
Global Const Lang_902 = 902
Global Const Lang_903 = 903
Global Const Lang_904 = 904
Global Const Lang_905 = 905
Global Const Lang_906 = 906
Global Const Lang_907 = 907
'Global Const Lang_908 = 908
Global Const Lang_909 = 909
Global Const Lang_910 = 910

' Object reference to the DLL that contains the resources
' to be loaded.
Private clsSatellite As Object

Public Function LoadLocalizedResources(tLCID As String) As Integer
         Dim lLocalID As String
         Dim bTryAgain As Boolean
         Dim tStr As String
                 
         'RegisterLangFiles
         
         If Len(tLCID) > 0 Then
            LoadLocalizedResources = tLCID
         Else
            lLocalID = Hex(GetUserDefaultLCID)
            If Len(lLocalID) Mod 2 = 1 Then
                lLocalID = "0" & lLocalID
            End If
            LoadLocalizedResources = CInt("&H" & lLocalID)
         End If
         
         ' Load the Satellite DLL that contains the local
         ' resource object to be used. If CreateObject
         ' fails, there is no local version of the
         ' resources.
         
         bTryAgain = False
         On Error Resume Next
         
TryAgain:
         ' Create a local object containing resources.
         Set clsSatellite = CreateObject(gcWINSWIM & CStr(LoadLocalizedResources) & ".clsResources")
         If Err.Number <> 0 Then
            GoTo NoLocalResource
         End If
         SaveREGSetting gsREGWINSWIM, gcWINSWIM, "LCID", CStr(LoadLocalizedResources)
         ' Return true, then read local resources.
         Exit Function

NoLocalResource:

         'If bTryAgain = False Then
         '   bTryAgain = True
         '   MsgBox "No language file available for locale=""" & CStr(LoadLocalizedResources) & """" & _
         '       vbCrLf & vbCrLf & "Defaulting to ENGLISH.", vbInformation, App.Title
         '   LoadLocalizedResources = "1033" ' Default to English
         '   tStr = "regsvr32.exe /s """ & App.Path & "\winswim" & LoadLocalizedResources & ".dll"""
         '   Shell tStr, vbMaximizedFocus
         '   On Error GoTo ExitLoad
         '   GoTo TryAgain
         'End If
         
ExitLoad:
         ' There is no local satellite DLL. As a result, false is returned.
         ErrorMsgBox "Language file """ & gcWINSWIM & LoadLocalizedResources & ".dll"" not registered." & _
          vbCrLf & vbCrLf & "Find " & gcWINSWIM & LoadLocalizedResources & ".dll and execute ""REGSVR32.EXE winswim" & LoadLocalizedResources & ".dll"" for CMD prompt." & _
                "  If you cannot find this file, email support@winswim.com for availability of this language file.", _
                vbCritical, App.Title, "Language.LoadLocalizedResources"
         
         LoadLocalizedResources = -1

      End Function
      
      
      'Private Function RegisterLangFiles(Optional bFlag As Boolean = True)
      '  Dim iLng(3) As Integer
      '  Dim i As Integer
      '  Dim tStr As String
      '  Dim tSavDate As Date
      '  Dim tDate As Date
        
      '  On Error Resume Next
        
      '  iLng(0) = 1033
      '  iLng(1) = 3082
      '  iLng(2) = 1046
        
      '  For i = 0 To UBound(iLng) - 1
      '      tStr = App.Path & "\winswim" & CStr(iLng(i)) & ".dll"
      '      If FileExists(tStr) > 0 Then
      '          tDate = FileDateTime(tStr)
      '          If Len(GetINIString("Lang" & CStr(iLng(i)), "", gcWINSWIM)) > 0 Then
      '              tSavDate = CDate(GetINIString("Lang" & CStr(iLng(i)), CDate(tDate), gcWINSWIM))
      '          Else
      '              tSavDate = DateAdd("d", -1, tDate)
      '          End If
      '          If DateDiff("d", tDate, tSavDate) < 0 Then
      '              SaveREGSetting gsREGWINSWIM, gcWINSWIM, "Lang" & CStr(iLng(i)), CStr(tDate)
      '              Shell "regsvr32.exe /s """ & tStr & """"
      '          End If
      '      End If
      '  Next i
             
      'End Function

      ' GetString will access the object and return the string
      ' resources specific to the region. For this example, only
      ' basic error handling is implemented.

      Public Function GetString(StringIndex As Long) As String
      
         ' Make sure there is a resource object.
         If Not (clsSatellite Is Nothing) Then
            ' Get the resource from the resource object.
            GetString = clsSatellite.GetResourceString(StringIndex)
         Else
           ' For this example, if there is no resource
           ' object something is still returned.
           GetString = gcNoLocaleData
         End If
         
      End Function


Function GetLang(j As Integer, ParamArray Args()) As String
Dim tStr As String, tVar As String
Dim i As Integer

    On Error GoTo ResErr
    
    'get resource string
    tStr = GetString(gcLANGSEED + j)
    
    ' replace linefeeds
    tVar = "\n"
    While InStr(tStr, tVar) > 0
        tStr = Mid$(tStr, 1, InStr(tStr, tVar) - 1) & gsNewLine & right(tStr, (Len(tStr) - InStr(tStr, tVar) - (Len(tVar) - 1)))
    Wend
    
    'replace variables
    i = UBound(Args)
    While i >= 0
        tVar = "&" & Format(i) + 1
        While InStr(tStr, tVar) > 0
            tStr = Mid$(tStr, 1, InStr(tStr, tVar) - 1) & Args(i) & right(tStr, (Len(tStr) - InStr(tStr, tVar) - (Len(tVar) - 1)))
        Wend
        i = i - 1
    Wend
    
    If gbLocalization = True Then
        GetLang = "{" & tStr & "}"
        For i = 0 To Len(tStr) / 10
            GetLang = GetLang & "!"
        Next i
        GetLang = GetLang & "|"
    Else
        GetLang = tStr
    End If
    Exit Function

ResErr:
    ShowError "Resource string missing for #" & CStr(j + gcLANGSEED) & Space(2) & "Contact WinSwim Support."
    
End Function
