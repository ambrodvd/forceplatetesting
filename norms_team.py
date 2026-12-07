DEFAULT_POP = {
    "imtp_peak_force":                                            dict(mean_m=2606.8,        sd_m=646.1163194,    mean_f=1437.003199,     sd_f=456.5204424),  # M n=0 default, F n=2
    "imtp_rel_peak_force":                                        dict(mean_m=34.56,         sd_m=5.27,           mean_f=20.8331618,      sd_f=1.064199684),  # M n=0 default, F n=2
    "sj_mean_power":                                              dict(mean_m=1180.0,        sd_m=414.1638849,    mean_f=786.5719248,     sd_f=208.6750149),  # M n=0 default, F n=10
    "sj_height":                                                  dict(mean_m=26.9,          sd_m=6.57,           mean_f=16.71914172,     sd_f=3.723618825),  # M n=0 default, F n=10
    "sj_contraction_time":                                        dict(mean_m=0.445,         sd_m=0.127835797,    mean_f=0.4226822444,    sd_f=0.08499982953),  # M n=0 default, F n=10
    "cmj_height":                                                 dict(mean_m=30.01,         sd_m=6.5,            mean_f=19.2238639,      sd_f=3.668627783),  # M n=0 default, F n=10
    "mrsi_cmj":                                                   dict(mean_m=0.419,         sd_m=0.098531539,    mean_f=0.1978048364,    sd_f=0.05442069556),  # M n=0 default, F n=10
    "dsi":                                                        dict(mean_m=0.7,           sd_m=0.074074074,    mean_f=0.9811579967,    sd_f=0.03867624662),  # M n=0 default, F n=2
    "eur":                                                        dict(mean_m=1.107708605,   sd_m=0.038034873,    mean_f=1.16223089,      sd_f=0.1158627079),  # M n=0 default, F n=10
    "cmj_re_rebound_height":                                      dict(mean_m=38.5,          sd_m=5.5996817,      mean_f=13.44707353,     sd_f=0.2461746464),  # M n=0 default, F n=2
    "cmj_re_contact_time":                                        dict(mean_m=0.25,          sd_m=0.148005087,    mean_f=0.32125,         sd_f=0.1490816797),  # M n=0 default, F n=2
    "cmj_re_rebound_impulse":                                     dict(mean_m=541.5,         sd_m=53.82161458,    mean_f=113.9848297,     sd_f=19.29925583),  # M n=0 default, F n=2
    "mrsi_cmj_re":                                                dict(mean_m=1.37,          sd_m=0.331705729,    mean_f=0.5038185246,    sd_f=0.1485406655),  # M n=0 default, F n=2

    # ======================================================================
    # ALTRE METRICHE — derivate (chiave di METRICS), poi grezze
    # con chiave 'tipo di test::variabile'.
    # None = troppe poche sedute per quel sesso (nessun default).
    # ======================================================================
    "sj_net_rel_impulse":                                         dict(mean_m=None,          sd_m=None,           mean_f=1.79803033,      sd_f=0.2513066093),  # M n=0, F n=10
    "cmj_net_rel_impulse":                                        dict(mean_m=None,          sd_m=None,           mean_f=1.897551995,     sd_f=0.2571011165),  # M n=0, F n=10
    "cmj::avg braking force sym. index":                          dict(mean_m=None,          sd_m=None,           mean_f=2.330519123,     sd_f=0.09119866152),  # M n=0, F n=2
    "cmj::avg braking power sym. index":                          dict(mean_m=None,          sd_m=None,           mean_f=2.207759722,     sd_f=0.8299883732),  # M n=0, F n=2
    "cmj::avg eccentric force":                                   dict(mean_m=None,          sd_m=None,           mean_f=605.1740825,     sd_f=94.50164891),  # M n=0, F n=10
    "cmj::avg eccentric force sym. index":                        dict(mean_m=None,          sd_m=None,           mean_f=1.695103827,     sd_f=3.362213417),  # M n=0, F n=2
    "cmj::avg eccentric power":                                   dict(mean_m=None,          sd_m=None,           mean_f=263.8887453,     sd_f=127.9461686),  # M n=0, F n=10
    "cmj::avg eccentric power sym. index":                        dict(mean_m=None,          sd_m=None,           mean_f=2.941579204,     sd_f=1.87561997),  # M n=0, F n=2
    "cmj::avg eccentric velocity":                                dict(mean_m=None,          sd_m=None,           mean_f=-0.4350249497,   sd_f=0.1829211347),  # M n=0, F n=10
    "cmj::avg landing rfd":                                       dict(mean_m=None,          sd_m=None,           mean_f=21939.8428,      sd_f=16748.86863),  # M n=0, F n=10
    "cmj::avg landing rfd sym. index":                            dict(mean_m=None,          sd_m=None,           mean_f=-3.301728433,    sd_f=25.37913114),  # M n=0, F n=10
    "cmj::avg propulsive force sym. index":                       dict(mean_m=None,          sd_m=None,           mean_f=2.030094102,     sd_f=4.665686303),  # M n=0, F n=2
    "cmj::avg propulsive power sym. index":                       dict(mean_m=None,          sd_m=None,           mean_f=1.972506773,     sd_f=4.648557886),  # M n=0, F n=2
    "cmj::avg. braking force":                                    dict(mean_m=None,          sd_m=None,           mean_f=680.3844207,     sd_f=112.0115637),  # M n=0, F n=10
    "cmj::avg. braking power":                                    dict(mean_m=None,          sd_m=None,           mean_f=-367.4338622,    sd_f=185.6376344),  # M n=0, F n=10
    "cmj::avg. braking velocity":                                 dict(mean_m=None,          sd_m=None,           mean_f=-0.5718084002,   sd_f=0.2460984877),  # M n=0, F n=10
    "cmj::avg. deceleration force":                               dict(mean_m=None,          sd_m=None,           mean_f=1100.370299,     sd_f=371.7562658),  # M n=0, F n=2
    "cmj::avg. propulsive force":                                 dict(mean_m=None,          sd_m=None,           mean_f=936.0555889,     sd_f=138.3372172),  # M n=0, F n=10
    "cmj::avg. propulsive power":                                 dict(mean_m=None,          sd_m=None,           mean_f=1011.834001,     sd_f=218.1636961),  # M n=0, F n=10
    "cmj::avg. propulsive velocity":                              dict(mean_m=None,          sd_m=None,           mean_f=1.152547753,     sd_f=0.1579455151),  # M n=0, F n=10
    "cmj::avg. rfd":                                              dict(mean_m=None,          sd_m=None,           mean_f=928.6274267,     sd_f=474.3512019),  # M n=0, F n=10
    "cmj::avg. rfd sym. index":                                   dict(mean_m=None,          sd_m=None,           mean_f=-1.593063778,    sd_f=11.81758085),  # M n=0, F n=10
    "cmj::body mass":                                             dict(mean_m=None,          sd_m=None,           mean_f=61.71185379,     sd_f=9.642194895),  # M n=0, F n=10
    "cmj::body weight":                                           dict(mean_m=None,          sd_m=None,           mean_f=605.1857764,     sd_f=94.55750516),  # M n=0, F n=10
    "cmj::body weight sd":                                        dict(mean_m=None,          sd_m=None,           mean_f=7.000937026,     sd_f=0.04522674881),  # M n=0, F n=10
    "cmj::braking duration":                                      dict(mean_m=None,          sd_m=None,           mean_f=0.4452695833,    sd_f=0.149330559),  # M n=0, F n=10
    "cmj::braking end time":                                      dict(mean_m=None,          sd_m=None,           mean_f=1.168315919,     sd_f=0.176544888),  # M n=0, F n=10
    "cmj::braking impulse":                                       dict(mean_m=None,          sd_m=None,           mean_f=25.23956012,     sd_f=12.34935231),  # M n=0, F n=10
    "cmj::braking impulse sym. index":                            dict(mean_m=None,          sd_m=None,           mean_f=-1.510718316,    sd_f=8.813161082),  # M n=0, F n=10
    "cmj::braking rfd":                                           dict(mean_m=None,          sd_m=None,           mean_f=2131.579637,     sd_f=1555.620149),  # M n=0, F n=10
    "cmj::braking rfd sym. index":                                dict(mean_m=None,          sd_m=None,           mean_f=-6.383850199,    sd_f=16.7043743),  # M n=0, F n=10
    "cmj::braking work":                                          dict(mean_m=None,          sd_m=None,           mean_f=-146.8449055,    sd_f=50.40172171),  # M n=0, F n=10
    "cmj::braking work sym. index":                               dict(mean_m=None,          sd_m=None,           mean_f=2.207759722,     sd_f=0.8299883732),  # M n=0, F n=2
    "cmj::contact time":                                          dict(mean_m=None,          sd_m=None,           mean_f=1.007169208,     sd_f=0.1864844204),  # M n=0, F n=10
    "cmj::decel rfd":                                             dict(mean_m=None,          sd_m=None,           mean_f=2484.90904,      sd_f=2085.602847),  # M n=0, F n=10
    "cmj::decel rfd sym. index":                                  dict(mean_m=None,          sd_m=None,           mean_f=7.271220229,     sd_f=50.12392392),  # M n=0, F n=10
    "cmj::deceleration duration":                                 dict(mean_m=None,          sd_m=None,           mean_f=0.1921875,       sd_f=0.03167249124),  # M n=0, F n=2
    "cmj::deceleration impulse":                                  dict(mean_m=None,          sd_m=None,           mean_f=78.86312272,     sd_f=22.90135447),  # M n=0, F n=2
    "cmj::displacement depth":                                    dict(mean_m=None,          sd_m=None,           mean_f=26.58014433,     sd_f=6.678592866),  # M n=0, F n=10
    "cmj::eccentric impulse":                                     dict(mean_m=None,          sd_m=None,           mean_f=0.2247115303,    sd_f=0.1555233858),  # M n=0, F n=10
    "cmj::eccentric impulse sym. index":                          dict(mean_m=None,          sd_m=None,           mean_f=5.794063274,     sd_f=4.370301306),  # M n=0, F n=10
    "cmj::eccentric rfd":                                         dict(mean_m=None,          sd_m=None,           mean_f=1619.77477,      sd_f=603.7494133),  # M n=0, F n=2
    "cmj::eccentric rfd sym. index":                              dict(mean_m=None,          sd_m=None,           mean_f=5.609823152,     sd_f=17.32733678),  # M n=0, F n=2
    "cmj::eccentric work":                                        dict(mean_m=None,          sd_m=None,           mean_f=161.1675273,     sd_f=49.917628),  # M n=0, F n=10
    "cmj::eccentric work sym. index":                             dict(mean_m=None,          sd_m=None,           mean_f=2.941579204,     sd_f=1.87561997),  # M n=0, F n=2
    "cmj::flight threshold":                                      dict(mean_m=None,          sd_m=None,           mean_f=3.911015563,     sd_f=0.7660914278),  # M n=0, F n=10
    "cmj::flight time":                                           dict(mean_m=None,          sd_m=None,           mean_f=0.3942356389,    sd_f=0.03816808149),  # M n=0, F n=10
    "cmj::force at min displacement":                             dict(mean_m=None,          sd_m=None,           mean_f=1057.437224,     sd_f=273.6689173),  # M n=0, F n=10
    "cmj::force peak power":                                      dict(mean_m=None,          sd_m=None,           mean_f=1054.094564,     sd_f=157.0187765),  # M n=0, F n=10
    "cmj::initiation threshold":                                  dict(mean_m=None,          sd_m=None,           mean_f=585.1857764,     sd_f=94.55750516),  # M n=0, F n=10
    "cmj::jump height ni":                                        dict(mean_m=None,          sd_m=None,           mean_f=18.74531393,     sd_f=5.171284995),  # M n=0, F n=10
    "cmj::jump momentum":                                         dict(mean_m=None,          sd_m=None,           mean_f=117.3708776,     sd_f=25.04382181),  # M n=0, F n=10
    "cmj::jump start time":                                       dict(mean_m=None,          sd_m=None,           mean_f=0.5246261417,    sd_f=0.08269812052),  # M n=0, F n=10
    "cmj::jump threshold time":                                   dict(mean_m=None,          sd_m=None,           mean_f=0.5246261417,    sd_f=0.08269812052),  # M n=0, F n=10
    "cmj::landing peak force time":                               dict(mean_m=None,          sd_m=None,           mean_f=2.007204781,     sd_f=0.2519995961),  # M n=0, F n=10
    "cmj::landing rfd 0-20ms":                                    dict(mean_m=None,          sd_m=None,           mean_f=40109.08463,     sd_f=19642.94882),  # M n=0, F n=2
    "cmj::landing rfd 0-20ms sym. index":                         dict(mean_m=None,          sd_m=None,           mean_f=36.26176345,     sd_f=34.65505687),  # M n=0, F n=2
    "cmj::landing rfd 0-40ms":                                    dict(mean_m=None,          sd_m=None,           mean_f=47521.11547,     sd_f=40775.07897),  # M n=0, F n=2
    "cmj::landing rfd 0-40ms sym. index":                         dict(mean_m=None,          sd_m=None,           mean_f=14.96408454,     sd_f=24.23277333),  # M n=0, F n=2
    "cmj::landing rfd 0-60ms":                                    dict(mean_m=None,          sd_m=None,           mean_f=24040.11331,     sd_f=7661.853577),  # M n=0, F n=2
    "cmj::landing rfd 0-60ms sym. index":                         dict(mean_m=None,          sd_m=None,           mean_f=20.98332565,     sd_f=31.1979323),  # M n=0, F n=2
    "cmj::landing rfd 0-80ms":                                    dict(mean_m=None,          sd_m=None,           mean_f=16878.55112,     sd_f=1660.802231),  # M n=0, F n=2
    "cmj::landing rfd 0-80ms sym. index":                         dict(mean_m=None,          sd_m=None,           mean_f=13.96738848,     sd_f=19.99851559),  # M n=0, F n=2
    "cmj::landing time":                                          dict(mean_m=None,          sd_m=None,           mean_f=1.926033406,     sd_f=0.2472369718),  # M n=0, F n=10
    "cmj::left avg braking force":                                dict(mean_m=None,          sd_m=None,           mean_f=396.7914444,     sd_f=114.5500126),  # M n=0, F n=2
    "cmj::left avg braking power":                                dict(mean_m=None,          sd_m=None,           mean_f=-298.1887901,    sd_f=88.0523039),  # M n=0, F n=2
    "cmj::left avg eccentric force":                              dict(mean_m=None,          sd_m=None,           mean_f=343.9483745,     sd_f=104.9824984),  # M n=0, F n=2
    "cmj::left avg eccentric power":                              dict(mean_m=None,          sd_m=None,           mean_f=216.3556353,     sd_f=59.32075924),  # M n=0, F n=2
    "cmj::left avg landing rfd":                                  dict(mean_m=None,          sd_m=None,           mean_f=11600.48513,     sd_f=8226.415552),  # M n=0, F n=10
    "cmj::left avg propulsive force":                             dict(mean_m=None,          sd_m=None,           mean_f=529.7212646,     sd_f=120.2239269),  # M n=0, F n=2
    "cmj::left avg propulsive power":                             dict(mean_m=None,          sd_m=None,           mean_f=589.2989445,     sd_f=142.6456572),  # M n=0, F n=2
    "cmj::left avg rfd":                                          dict(mean_m=None,          sd_m=None,           mean_f=468.1204343,     sd_f=232.27222),  # M n=0, F n=10
    "cmj::left braking impulse":                                  dict(mean_m=None,          sd_m=None,           mean_f=145.6807824,     sd_f=44.65730309),  # M n=0, F n=10
    "cmj::left braking rfd":                                      dict(mean_m=None,          sd_m=None,           mean_f=1067.080254,     sd_f=792.7533021),  # M n=0, F n=10
    "cmj::left braking work":                                     dict(mean_m=None,          sd_m=None,           mean_f=-100.5139703,    sd_f=18.6760824),  # M n=0, F n=2
    "cmj::left decel rfd":                                        dict(mean_m=None,          sd_m=None,           mean_f=1208.634931,     sd_f=988.3229245),  # M n=0, F n=10
    "cmj::left eccentric impulse":                                dict(mean_m=None,          sd_m=None,           mean_f=192.0410936,     sd_f=48.13369625),  # M n=0, F n=10
    "cmj::left eccentric rfd":                                    dict(mean_m=None,          sd_m=None,           mean_f=828.0526254,     sd_f=172.1614428),  # M n=0, F n=2
    "cmj::left eccentric work":                                   dict(mean_m=None,          sd_m=None,           mean_f=103.5353132,     sd_f=20.15576051),  # M n=0, F n=2
    "cmj::left landing rfd 0-20ms":                               dict(mean_m=None,          sd_m=None,           mean_f=22791.08505,     sd_f=3717.210032),  # M n=0, F n=2
    "cmj::left landing rfd 0-40ms":                               dict(mean_m=None,          sd_m=None,           mean_f=24880.41937,     sd_f=17603.72789),  # M n=0, F n=2
    "cmj::left landing rfd 0-60ms":                               dict(mean_m=None,          sd_m=None,           mean_f=13972.35966,     sd_f=837.9953674),  # M n=0, F n=2
    "cmj::left landing rfd 0-80ms":                               dict(mean_m=None,          sd_m=None,           mean_f=9505.379273,     sd_f=487.650296),  # M n=0, F n=2
    "cmj::left net impulse":                                      dict(mean_m=None,          sd_m=None,           mean_f=51.3574865,      sd_f=18.84201553),  # M n=0, F n=10
    "cmj::left p1 impulse":                                       dict(mean_m=None,          sd_m=None,           mean_f=80.0797577,      sd_f=29.15763866),  # M n=0, F n=10
    "cmj::left p2 impulse":                                       dict(mean_m=None,          sd_m=None,           mean_f=86.18556771,     sd_f=16.64762608),  # M n=0, F n=10
    "cmj::left peak braking force":                               dict(mean_m=None,          sd_m=None,           mean_f=717.902409,      sd_f=163.2429865),  # M n=0, F n=2
    "cmj::left peak braking power":                               dict(mean_m=None,          sd_m=None,           mean_f=-542.7603905,    sd_f=181.1188854),  # M n=0, F n=2
    "cmj::left peak eccentric force":                             dict(mean_m=None,          sd_m=None,           mean_f=717.902409,      sd_f=163.2429865),  # M n=0, F n=2
    "cmj::left peak eccentric power":                             dict(mean_m=None,          sd_m=None,           mean_f=542.7603905,     sd_f=181.1188854),  # M n=0, F n=2
    "cmj::left peak force":                                       dict(mean_m=None,          sd_m=None,           mean_f=592.2596993,     sd_f=106.7604692),  # M n=0, F n=10
    "cmj::left peak landing force":                               dict(mean_m=None,          sd_m=None,           mean_f=1094.137601,     sd_f=309.341822),  # M n=0, F n=10
    "cmj::left peak propulsive force":                            dict(mean_m=None,          sd_m=None,           mean_f=715.835084,      sd_f=162.8810539),  # M n=0, F n=2
    "cmj::left peak propulsive power":                            dict(mean_m=None,          sd_m=None,           mean_f=1093.646777,     sd_f=263.7837121),  # M n=0, F n=2
    "cmj::left propulsive impulse":                               dict(mean_m=None,          sd_m=None,           mean_f=166.2654837,     sd_f=42.42797717),  # M n=0, F n=10
    "cmj::left propulsive rfd":                                   dict(mean_m=None,          sd_m=None,           mean_f=256.72775,       sd_f=50.26716041),  # M n=0, F n=2
    "cmj::left propulsive work":                                  dict(mean_m=None,          sd_m=None,           mean_f=205.3084408,     sd_f=52.86115032),  # M n=0, F n=2
    "cmj::left time to peak braking force":                       dict(mean_m=None,          sd_m=None,           mean_f=0.3348524306,    sd_f=0.04302793868),  # M n=0, F n=2
    "cmj::left time to peak braking power":                       dict(mean_m=None,          sd_m=None,           mean_f=0.2219184028,    sd_f=0.03283872638),  # M n=0, F n=2
    "cmj::left time to peak eccentric force":                     dict(mean_m=None,          sd_m=None,           mean_f=0.4742621528,    sd_f=0.04130927637),  # M n=0, F n=2
    "cmj::left time to peak eccentric power":                     dict(mean_m=None,          sd_m=None,           mean_f=0.361328125,     sd_f=0.03112006407),  # M n=0, F n=2
    "cmj::left time to peak force":                               dict(mean_m=None,          sd_m=None,           mean_f=0.7772047083,    sd_f=0.2789224996),  # M n=0, F n=10
    "cmj::left time to peak landing force":                       dict(mean_m=None,          sd_m=None,           mean_f=0.08359336111,   sd_f=0.02356393036),  # M n=0, F n=10
    "cmj::left time to peak power":                               dict(mean_m=None,          sd_m=None,           mean_f=0.766015625,     sd_f=0.0406954684),  # M n=0, F n=2
    "cmj::left time to peak propulsive force":                    dict(mean_m=None,          sd_m=None,           mean_f=0.004383680556,  sd_f=0.0007979503607),  # M n=0, F n=2
    "cmj::left time to peak propulsive power":                    dict(mean_m=None,          sd_m=None,           mean_f=0.2828559028,    sd_f=0.0003069039849),  # M n=0, F n=2
    "cmj::min braking velocity":                                  dict(mean_m=None,          sd_m=None,           mean_f=-0.7999410424,   sd_f=0.3416360399),  # M n=0, F n=10
    "cmj::min eccentric velocity":                                dict(mean_m=None,          sd_m=None,           mean_f=-0.7999380424,   sd_f=0.3416395685),  # M n=0, F n=10
    "cmj::min unweight force":                                    dict(mean_m=None,          sd_m=None,           mean_f=355.2565247,     sd_f=154.712001),  # M n=0, F n=10
    "cmj::net impulse":                                           dict(mean_m=None,          sd_m=None,           mean_f=117.3710443,     sd_f=25.04413269),  # M n=0, F n=10
    "cmj::net impulse sym. index":                                dict(mean_m=None,          sd_m=None,           mean_f=-15.67492566,    sd_f=32.16385421),  # M n=0, F n=10
    "cmj::p1 avg force":                                          dict(mean_m=None,          sd_m=None,           mean_f=1034.586195,     sd_f=175.8571321),  # M n=0, F n=10
    "cmj::p1 avg power":                                          dict(mean_m=None,          sd_m=None,           mean_f=783.0070294,     sd_f=232.0722758),  # M n=0, F n=2
    "cmj::p1 avg velocity":                                       dict(mean_m=None,          sd_m=None,           mean_f=0.7146046816,    sd_f=0.01677646645),  # M n=0, F n=2
    "cmj::p1 duration":                                           dict(mean_m=None,          sd_m=None,           mean_f=0.1632118056,    sd_f=0.06628024764),  # M n=0, F n=10
    "cmj::p1 impulse":                                            dict(mean_m=None,          sd_m=None,           mean_f=62.83388953,     sd_f=17.72709441),  # M n=0, F n=10
    "cmj::p1 impulse sym. index":                                 dict(mean_m=None,          sd_m=None,           mean_f=-2.21926035,     sd_f=6.779889646),  # M n=0, F n=10
    "cmj::p1 p2 duration ratio":                                  dict(mean_m=None,          sd_m=None,           mean_f=0.813686838,     sd_f=0.2986321082),  # M n=0, F n=10
    "cmj::p1 p2 force ratio":                                     dict(mean_m=None,          sd_m=None,           mean_f=1.186552517,     sd_f=0.1462371429),  # M n=0, F n=10
    "cmj::p1 p2 power ratio":                                     dict(mean_m=None,          sd_m=None,           mean_f=0.5043405673,    sd_f=0.007197135962),  # M n=0, F n=2
    "cmj::p1 p2 velocity ratio":                                  dict(mean_m=None,          sd_m=None,           mean_f=0.4189282903,    sd_f=0.005017653666),  # M n=0, F n=2
    "cmj::p1 peak force":                                         dict(mean_m=None,          sd_m=None,           mean_f=1401.098932,     sd_f=392.3407926),  # M n=0, F n=2
    "cmj::p1 peak power":                                         dict(mean_m=None,          sd_m=None,           mean_f=1240.791639,     sd_f=354.5109874),  # M n=0, F n=2
    "cmj::p1 peak velocity":                                      dict(mean_m=None,          sd_m=None,           mean_f=1.22920002,      sd_f=0.02029906159),  # M n=0, F n=2
    "cmj::p2 avg force":                                          dict(mean_m=None,          sd_m=None,           mean_f=875.9705937,     sd_f=126.2408211),  # M n=0, F n=10
    "cmj::p2 avg power":                                          dict(mean_m=None,          sd_m=None,           mean_f=1547.506196,     sd_f=434.8577888),  # M n=0, F n=2
    "cmj::p2 avg velocity":                                       dict(mean_m=None,          sd_m=None,           mean_f=1.705742201,     sd_f=0.02010471008),  # M n=0, F n=2
    "cmj::p2 duration":                                           dict(mean_m=None,          sd_m=None,           mean_f=0.200269375,     sd_f=0.02114361466),  # M n=0, F n=10
    "cmj::p2 impulse":                                            dict(mean_m=None,          sd_m=None,           mean_f=54.76190797,     sd_f=12.39367884),  # M n=0, F n=10
    "cmj::p2 impulse sym. index":                                 dict(mean_m=None,          sd_m=None,           mean_f=-2.053071652,    sd_f=4.404786122),  # M n=0, F n=10
    "cmj::p2 peak force":                                         dict(mean_m=None,          sd_m=None,           mean_f=1173.460032,     sd_f=306.8251369),  # M n=0, F n=2
    "cmj::p2 peak power":                                         dict(mean_m=None,          sd_m=None,           mean_f=2166.277286,     sd_f=575.7801004),  # M n=0, F n=2
    "cmj::p2 peak velocity":                                      dict(mean_m=None,          sd_m=None,           mean_f=2.047431665,     sd_f=0.01118202184),  # M n=0, F n=2
    "cmj::peak braking force":                                    dict(mean_m=None,          sd_m=None,           mean_f=1063.712334,     sd_f=272.8784716),  # M n=0, F n=10
    "cmj::peak braking force sym. index":                         dict(mean_m=None,          sd_m=None,           mean_f=3.050920212,     sd_f=5.399702395),  # M n=0, F n=2
    "cmj::peak braking power":                                    dict(mean_m=None,          sd_m=None,           mean_f=-592.7235731,    sd_f=337.4325053),  # M n=0, F n=10
    "cmj::peak braking power sym. index":                         dict(mean_m=None,          sd_m=None,           mean_f=5.424623908,     sd_f=0.7865242215),  # M n=0, F n=2
    "cmj::peak eccentric force":                                  dict(mean_m=None,          sd_m=None,           mean_f=1063.712334,     sd_f=272.8784716),  # M n=0, F n=10
    "cmj::peak eccentric force sym. index":                       dict(mean_m=None,          sd_m=None,           mean_f=3.050920212,     sd_f=5.399702395),  # M n=0, F n=2
    "cmj::peak eccentric power":                                  dict(mean_m=None,          sd_m=None,           mean_f=592.7235731,     sd_f=337.4325053),  # M n=0, F n=10
    "cmj::peak eccentric power sym. index":                       dict(mean_m=None,          sd_m=None,           mean_f=5.846122073,     sd_f=0.1904358006),  # M n=0, F n=2
    "cmj::peak force":                                            dict(mean_m=None,          sd_m=None,           mean_f=1187.359456,     sd_f=212.0647729),  # M n=0, F n=10
    "cmj::peak force sym. index":                                 dict(mean_m=None,          sd_m=None,           mean_f=-0.8072536756,   sd_f=4.620591425),  # M n=0, F n=10
    "cmj::peak force time":                                       dict(mean_m=None,          sd_m=None,           mean_f=1.389539725,     sd_f=0.2762558456),  # M n=0, F n=10
    "cmj::peak landing force":                                    dict(mean_m=None,          sd_m=None,           mean_f=2068.747826,     sd_f=603.3961662),  # M n=0, F n=10
    "cmj::peak landing force sym. index":                         dict(mean_m=None,          sd_m=None,           mean_f=-1.340999435,    sd_f=12.63741452),  # M n=0, F n=10
    "cmj::peak power":                                            dict(mean_m=None,          sd_m=None,           mean_f=2033.387957,     sd_f=461.7845443),  # M n=0, F n=10
    "cmj::peak propulsive force":                                 dict(mean_m=None,          sd_m=None,           mean_f=1185.824536,     sd_f=210.7237198),  # M n=0, F n=10
    "cmj::peak propulsive force sym. index":                      dict(mean_m=None,          sd_m=None,           mean_f=2.965603552,     sd_f=5.563799542),  # M n=0, F n=2
    "cmj::peak propulsive power":                                 dict(mean_m=None,          sd_m=None,           mean_f=2033.387957,     sd_f=461.7845443),  # M n=0, F n=10
    "cmj::peak propulsive power sym. index":                      dict(mean_m=None,          sd_m=None,           mean_f=1.081941574,     sd_f=2.369081846),  # M n=0, F n=2
    "cmj::peak propulsive velocity":                              dict(mean_m=None,          sd_m=None,           mean_f=2.094615916,     sd_f=0.2477843553),  # M n=0, F n=10
    "cmj::peak velocity":                                         dict(mean_m=None,          sd_m=None,           mean_f=2.094615916,     sd_f=0.2477843553),  # M n=0, F n=10
    "cmj::propulsive duration":                                   dict(mean_m=None,          sd_m=None,           mean_f=0.3634800972,    sd_f=0.07607632181),  # M n=0, F n=10
    "cmj::propulsive impulse":                                    dict(mean_m=None,          sd_m=None,           mean_f=117.5955808,     sd_f=25.0686548),  # M n=0, F n=10
    "cmj::propulsive impulse sym. index":                         dict(mean_m=None,          sd_m=None,           mean_f=-2.147363919,    sd_f=5.376319866),  # M n=0, F n=10
    "cmj::propulsive rfd":                                        dict(mean_m=None,          sd_m=None,           mean_f=405.66345,       sd_f=53.32299308),  # M n=0, F n=2
    "cmj::propulsive rfd sym. index":                             dict(mean_m=None,          sd_m=None,           mean_f=1.253065318,     sd_f=2.107962938),  # M n=0, F n=2
    "cmj::propulsive work":                                       dict(mean_m=None,          sd_m=None,           mean_f=363.959649,      sd_f=101.3179214),  # M n=0, F n=10
    "cmj::propulsive work sym. index":                            dict(mean_m=None,          sd_m=None,           mean_f=1.972506773,     sd_f=4.648557886),  # M n=0, F n=2
    "cmj::rel. avg. deceleration force":                          dict(mean_m=None,          sd_m=None,           mean_f=15.87427097,     sd_f=1.069816078),  # M n=0, F n=2
    "cmj::rel. avg. propulsive force":                            dict(mean_m=None,          sd_m=None,           mean_f=15.21807087,     sd_f=0.03539760262),  # M n=0, F n=2
    "cmj::rel. min unweight force":                               dict(mean_m=None,          sd_m=None,           mean_f=0.5931802518,    sd_f=0.2390630172),  # M n=0, F n=10
    "cmj::rel. propulsive impulse":                               dict(mean_m=None,          sd_m=None,           mean_f=1.887447809,     sd_f=0.01657736222),  # M n=0, F n=2
    "cmj::relative force at min displacement":                    dict(mean_m=None,          sd_m=None,           mean_f=1.757047312,     sd_f=0.3884388151),  # M n=0, F n=10
    "cmj::relative peak force":                                   dict(mean_m=None,          sd_m=None,           mean_f=2.08684534,      sd_f=0.01436433745),  # M n=0, F n=2
    "cmj::relative peak landing force":                           dict(mean_m=None,          sd_m=None,           mean_f=3.3870906,       sd_f=0.700785566),  # M n=0, F n=10
    "cmj::relative peak power":                                   dict(mean_m=None,          sd_m=None,           mean_f=32.92490867,     sd_f=5.41476947),  # M n=0, F n=10
    "cmj::right avg braking force":                               dict(mean_m=None,          sd_m=None,           mean_f=378.7694092,     sd_f=111.0835289),  # M n=0, F n=2
    "cmj::right avg braking power":                               dict(mean_m=None,          sd_m=None,           mean_f=-285.1442711,    sd_f=81.38112643),  # M n=0, F n=2
    "cmj::right avg eccentric force":                             dict(mean_m=None,          sd_m=None,           mean_f=329.4332879,     sd_f=79.21497799),  # M n=0, F n=2
    "cmj::right avg eccentric power":                             dict(mean_m=None,          sd_m=None,           mean_f=207.0247579,     sd_f=49.5155858),  # M n=0, F n=2
    "cmj::right avg landing rfd":                                 dict(mean_m=None,          sd_m=None,           mean_f=12881.78857,     sd_f=9717.405672),  # M n=0, F n=10
    "cmj::right avg propulsive force":                            dict(mean_m=None,          sd_m=None,           mean_f=515.1920964,     sd_f=163.25252),  # M n=0, F n=2
    "cmj::right avg propulsive power":                            dict(mean_m=None,          sd_m=None,           mean_f=575.4268958,     sd_f=190.7766121),  # M n=0, F n=2
    "cmj::right avg rfd":                                         dict(mean_m=None,          sd_m=None,           mean_f=478.7361069,     sd_f=243.9014362),  # M n=0, F n=10
    "cmj::right braking impulse":                                 dict(mean_m=None,          sd_m=None,           mean_f=151.0237465,     sd_f=56.42924524),  # M n=0, F n=10
    "cmj::right braking rfd":                                     dict(mean_m=None,          sd_m=None,           mean_f=1082.304655,     sd_f=799.9897038),  # M n=0, F n=10
    "cmj::right braking work":                                    dict(mean_m=None,          sd_m=None,           mean_f=-96.55680732,    sd_f=16.61491161),  # M n=0, F n=2
    "cmj::right decel rfd":                                       dict(mean_m=None,          sd_m=None,           mean_f=1276.274108,     sd_f=1114.58498),  # M n=0, F n=10
    "cmj::right eccentric impulse":                               dict(mean_m=None,          sd_m=None,           mean_f=197.752577,      sd_f=59.94019731),  # M n=0, F n=10
    "cmj::right eccentric rfd":                                   dict(mean_m=None,          sd_m=None,           mean_f=792.6155111,     sd_f=422.8769872),  # M n=0, F n=2
    "cmj::right eccentric work":                                  dict(mean_m=None,          sd_m=None,           mean_f=99.51315655,     sd_f=16.12793869),  # M n=0, F n=2
    "cmj::right landing rfd 0-20ms":                              dict(mean_m=None,          sd_m=None,           mean_f=17317.99958,     sd_f=15925.73879),  # M n=0, F n=2
    "cmj::right landing rfd 0-40ms":                              dict(mean_m=None,          sd_m=None,           mean_f=22640.69611,     sd_f=23171.35107),  # M n=0, F n=2
    "cmj::right landing rfd 0-60ms":                              dict(mean_m=None,          sd_m=None,           mean_f=10067.75366,     sd_f=6823.858209),  # M n=0, F n=2
    "cmj::right landing rfd 0-80ms":                              dict(mean_m=None,          sd_m=None,           mean_f=7373.171844,     sd_f=2148.452527),  # M n=0, F n=2
    "cmj::right net impulse":                                     dict(mean_m=None,          sd_m=None,           mean_f=67.39764114,     sd_f=19.7063545),  # M n=0, F n=10
    "cmj::right p1 impulse":                                      dict(mean_m=None,          sd_m=None,           mean_f=83.9429522,      sd_f=33.1616782),  # M n=0, F n=10
    "cmj::right p2 impulse":                                      dict(mean_m=None,          sd_m=None,           mean_f=89.80406314,     sd_f=17.11619342),  # M n=0, F n=10
    "cmj::right peak braking force":                              dict(mean_m=None,          sd_m=None,           mean_f=685.9020269,     sd_f=227.0815205),  # M n=0, F n=2
    "cmj::right peak braking power":                              dict(mean_m=None,          sd_m=None,           mean_f=-488.328648,     sd_f=171.416652),  # M n=0, F n=2
    "cmj::right peak eccentric force":                            dict(mean_m=None,          sd_m=None,           mean_f=685.9020269,     sd_f=227.0815205),  # M n=0, F n=2
    "cmj::right peak eccentric power":                            dict(mean_m=None,          sd_m=None,           mean_f=488.328648,      sd_f=171.416652),  # M n=0, F n=2
    "cmj::right peak force":                                      dict(mean_m=None,          sd_m=None,           mean_f=601.7071012,     sd_f=108.5545148),  # M n=0, F n=10
    "cmj::right peak landing force":                              dict(mean_m=None,          sd_m=None,           mean_f=1151.027131,     sd_f=385.2094777),  # M n=0, F n=10
    "cmj::right peak propulsive force":                           dict(mean_m=None,          sd_m=None,           mean_f=685.4219602,     sd_f=229.3539731),  # M n=0, F n=2
    "cmj::right peak propulsive power":                           dict(mean_m=None,          sd_m=None,           mean_f=1078.300057,     sd_f=310.0597506),  # M n=0, F n=2
    "cmj::right propulsive impulse":                              dict(mean_m=None,          sd_m=None,           mean_f=173.7469987,     sd_f=46.95529999),  # M n=0, F n=10
    "cmj::right propulsive rfd":                                  dict(mean_m=None,          sd_m=None,           mean_f=213.5665714,     sd_f=73.82800887),  # M n=0, F n=2
    "cmj::right propulsive work":                                 dict(mean_m=None,          sd_m=None,           mean_f=201.0002208,     sd_f=69.39521758),  # M n=0, F n=2
    "cmj::right time to peak braking force":                      dict(mean_m=None,          sd_m=None,           mean_f=0.3388454861,    sd_f=0.04130927637),  # M n=0, F n=2
    "cmj::right time to peak braking power":                      dict(mean_m=None,          sd_m=None,           mean_f=0.2076822917,    sd_f=0.01565210323),  # M n=0, F n=2
    "cmj::right time to peak eccentric force":                    dict(mean_m=None,          sd_m=None,           mean_f=0.4782552083,    sd_f=0.03959061405),  # M n=0, F n=2
    "cmj::right time to peak eccentric power":                    dict(mean_m=None,          sd_m=None,           mean_f=0.3470920139,    sd_f=0.01393344091),  # M n=0, F n=2
    "cmj::right time to peak force":                              dict(mean_m=None,          sd_m=None,           mean_f=0.7831775139,    sd_f=0.2645481822),  # M n=0, F n=10
    "cmj::right time to peak landing force":                      dict(mean_m=None,          sd_m=None,           mean_f=0.08879393056,   sd_f=0.04127783658),  # M n=0, F n=10
    "cmj::right time to peak power":                              dict(mean_m=None,          sd_m=None,           mean_f=0.7646701389,    sd_f=0.03621467022),  # M n=0, F n=2
    "cmj::right time to peak propulsive force":                   dict(mean_m=None,          sd_m=None,           mean_f=0.003645833333,  sd_f=0.0007365695637),  # M n=0, F n=2
    "cmj::right time to peak propulsive power":                   dict(mean_m=None,          sd_m=None,           mean_f=0.2815104167,    sd_f=0.004787702164),  # M n=0, F n=2
    "cmj::rsi":                                                   dict(mean_m=None,          sd_m=None,           mean_f=0.416674318,     sd_f=0.07126136153),  # M n=0, F n=10
    "cmj::takeoff time":                                          dict(mean_m=None,          sd_m=None,           mean_f=1.531796933,     sd_f=0.2389310899),  # M n=0, F n=10
    "cmj::takeoff velocity":                                      dict(mean_m=None,          sd_m=None,           mean_f=1.897550644,     sd_f=0.2570980369),  # M n=0, F n=10
    "cmj::time to peak braking force":                            dict(mean_m=None,          sd_m=None,           mean_f=0.3368055556,    sd_f=0.0446852202),  # M n=0, F n=2
    "cmj::time to peak braking force sym. index":                 dict(mean_m=None,          sd_m=None,           mean_f=-0.5979222442,   sd_f=0.3507734495),  # M n=0, F n=2
    "cmj::time to peak braking power":                            dict(mean_m=None,          sd_m=None,           mean_f=0.2199652778,    sd_f=0.03265458399),  # M n=0, F n=2
    "cmj::time to peak braking power sym. index":                 dict(mean_m=None,          sd_m=None,           mean_f=3.600846884,     sd_f=4.671166473),  # M n=0, F n=2
    "cmj::time to peak eccentric force":                          dict(mean_m=None,          sd_m=None,           mean_f=0.4762152778,    sd_f=0.04296655788),  # M n=0, F n=2
    "cmj::time to peak eccentric force sym. index":               dict(mean_m=None,          sd_m=None,           mean_f=-0.3870434807,   sd_f=0.1732833594),  # M n=0, F n=2
    "cmj::time to peak eccentric power":                          dict(mean_m=None,          sd_m=None,           mean_f=0.359375,        sd_f=0.03093592168),  # M n=0, F n=2
    "cmj::time to peak eccentric power sym. index":               dict(mean_m=None,          sd_m=None,           mean_f=2.735649857,     sd_f=1.343937309),  # M n=0, F n=2
    "cmj::time to peak force":                                    dict(mean_m=None,          sd_m=None,           mean_f=0.7910246111,    sd_f=0.2726870025),  # M n=0, F n=10
    "cmj::time to peak landing force":                            dict(mean_m=None,          sd_m=None,           mean_f=0.081171875,     sd_f=0.02094049538),  # M n=0, F n=10
    "cmj::time to peak landing force sym. index":                 dict(mean_m=None,          sd_m=None,           mean_f=0.5340749145,    sd_f=14.70858241),  # M n=0, F n=10
    "cmj::time to peak power":                                    dict(mean_m=None,          sd_m=None,           mean_f=0.933897375,     sd_f=0.1852319206),  # M n=0, F n=10
    "cmj::time to peak power sym. index":                         dict(mean_m=None,          sd_m=None,           mean_f=0.08358594397,   sd_f=0.2900826615),  # M n=0, F n=2
    "cmj::time to peak propulsive force":                         dict(mean_m=None,          sd_m=None,           mean_f=0.004383680556,  sd_f=0.0007979503607),  # M n=0, F n=2
    "cmj::time to peak propulsive force sym. index":              dict(mean_m=None,          sd_m=None,           mean_f=-10.39215686,    sd_f=24.12481959),  # M n=0, F n=2
    "cmj::time to peak propulsive power":                         dict(mean_m=None,          sd_m=None,           mean_f=0.2818142361,    sd_f=0.00325318224),  # M n=0, F n=2
    "cmj::time to peak propulsive power sym. index":              dict(mean_m=None,          sd_m=None,           mean_f=0.2792582954,    sd_f=0.8370434813),  # M n=0, F n=2
    "cmj::time to peak si":                                       dict(mean_m=None,          sd_m=None,           mean_f=-0.464481366,    sd_f=4.324454778),  # M n=0, F n=10
    "cmj::time to takeoff":                                       dict(mean_m=None,          sd_m=None,           mean_f=1.007169208,     sd_f=0.1864844204),  # M n=0, F n=10
    "cmj::unweighted duration":                                   dict(mean_m=None,          sd_m=None,           mean_f=0.1984196944,    sd_f=0.08208919726),  # M n=0, F n=10
    "cmj::velocity peak power":                                   dict(mean_m=None,          sd_m=None,           mean_f=1.915622216,     sd_f=0.2307618373),  # M n=0, F n=10
    "cmrj::avg braking force sym. index":                         dict(mean_m=None,          sd_m=None,           mean_f=3.8140556,       sd_f=2.686240877),  # M n=0, F n=2
    "cmrj::avg braking power sym. index":                         dict(mean_m=None,          sd_m=None,           mean_f=3.608895016,     sd_f=1.497781692),  # M n=0, F n=2
    "cmrj::avg eccentric force":                                  dict(mean_m=None,          sd_m=None,           mean_f=672.5492218,     sd_f=183.9992838),  # M n=0, F n=2
    "cmrj::avg eccentric force sym. index":                       dict(mean_m=None,          sd_m=None,           mean_f=2.331419615,     sd_f=3.315338603),  # M n=0, F n=2
    "cmrj::avg eccentric power":                                  dict(mean_m=None,          sd_m=None,           mean_f=398.6373447,     sd_f=114.297504),  # M n=0, F n=2
    "cmrj::avg eccentric power sym. index":                       dict(mean_m=None,          sd_m=None,           mean_f=3.594610554,     sd_f=1.186592359),  # M n=0, F n=2
    "cmrj::avg eccentric velocity":                               dict(mean_m=None,          sd_m=None,           mean_f=-0.591824741,    sd_f=0.008007610789),  # M n=0, F n=2
    "cmrj::avg landing rfd":                                      dict(mean_m=None,          sd_m=None,           mean_f=27118.89641,     sd_f=26125.5282),  # M n=0, F n=2
    "cmrj::avg landing rfd sym. index":                           dict(mean_m=None,          sd_m=None,           mean_f=29.0682832,      sd_f=29.64891071),  # M n=0, F n=2
    "cmrj::avg propulsive force sym. index":                      dict(mean_m=None,          sd_m=None,           mean_f=0.4093706708,    sd_f=3.256677373),  # M n=0, F n=2
    "cmrj::avg propulsive power sym. index":                      dict(mean_m=None,          sd_m=None,           mean_f=-0.7533580212,   sd_f=1.569986963),  # M n=0, F n=2
    "cmrj::avg. braking force":                                   dict(mean_m=None,          sd_m=None,           mean_f=820.4736485,     sd_f=227.3958308),  # M n=0, F n=2
    "cmrj::avg. braking power":                                   dict(mean_m=None,          sd_m=None,           mean_f=-606.8308826,    sd_f=151.2804069),  # M n=0, F n=2
    "cmrj::avg. braking velocity":                                dict(mean_m=None,          sd_m=None,           mean_f=-0.8335998109,   sd_f=0.01549351713),  # M n=0, F n=2
    "cmrj::avg. deceleration force":                              dict(mean_m=None,          sd_m=None,           mean_f=1137.738705,     sd_f=362.7964781),  # M n=0, F n=2
    "cmrj::avg. propulsive force":                                dict(mean_m=None,          sd_m=None,           mean_f=1048.638002,     sd_f=311.4478299),  # M n=0, F n=2
    "cmrj::avg. propulsive power":                                dict(mean_m=None,          sd_m=None,           mean_f=1141.712241,     sd_f=316.4075901),  # M n=0, F n=2
    "cmrj::avg. propulsive velocity":                             dict(mean_m=None,          sd_m=None,           mean_f=1.193854729,     sd_f=0.02159018112),  # M n=0, F n=2
    "cmrj::avg. rfd":                                             dict(mean_m=None,          sd_m=None,           mean_f=1630.972951,     sd_f=744.6605561),  # M n=0, F n=2
    "cmrj::avg. rfd sym. index":                                  dict(mean_m=None,          sd_m=None,           mean_f=4.763746332,     sd_f=23.88025355),  # M n=0, F n=2
    "cmrj::body mass":                                            dict(mean_m=None,          sd_m=None,           mean_f=68.55915619,     sd_f=18.76786731),  # M n=0, F n=2
    "cmrj::body weight":                                          dict(mean_m=None,          sd_m=None,           mean_f=672.3356491,     sd_f=184.0499059),  # M n=0, F n=2
    "cmrj::body weight sd":                                       dict(mean_m=None,          sd_m=None,           mean_f=7.114828229,     sd_f=0.01069144874),  # M n=0, F n=2
    "cmrj::braking duration":                                     dict(mean_m=None,          sd_m=None,           mean_f=0.3025,          sd_f=0.03800698949),  # M n=0, F n=2
    "cmrj::braking end time":                                     dict(mean_m=None,          sd_m=None,           mean_f=0.9977083333,    sd_f=0.062461099),  # M n=0, F n=2
    "cmrj::braking impulse":                                      dict(mean_m=None,          sd_m=None,           mean_f=42.7186467,      sd_f=8.434565299),  # M n=0, F n=2
    "cmrj::braking impulse sym. index":                           dict(mean_m=None,          sd_m=None,           mean_f=3.817199304,     sd_f=2.689341014),  # M n=0, F n=2
    "cmrj::braking rfd":                                          dict(mean_m=None,          sd_m=None,           mean_f=4297.818497,     sd_f=2077.841507),  # M n=0, F n=2
    "cmrj::braking rfd sym. index":                               dict(mean_m=None,          sd_m=None,           mean_f=7.129621574,     sd_f=13.91074067),  # M n=0, F n=2
    "cmrj::braking work":                                         dict(mean_m=None,          sd_m=None,           mean_f=-179.4672099,    sd_f=25.42453562),  # M n=0, F n=2
    "cmrj::braking work sym. index":                              dict(mean_m=None,          sd_m=None,           mean_f=3.608895016,     sd_f=1.497781692),  # M n=0, F n=2
    "cmrj::contact time":                                         dict(mean_m=None,          sd_m=None,           mean_f=0.8251041667,    sd_f=0.1171145606),  # M n=0, F n=2
    "cmrj::decel rfd":                                            dict(mean_m=None,          sd_m=None,           mean_f=4181.508992,     sd_f=1716.62511),  # M n=0, F n=2
    "cmrj::decel rfd sym. index":                                 dict(mean_m=None,          sd_m=None,           mean_f=5.17073792,      sd_f=11.06445273),  # M n=0, F n=2
    "cmrj::deceleration duration":                                dict(mean_m=None,          sd_m=None,           mean_f=0.179375,        sd_f=0.02474873734),  # M n=0, F n=2
    "cmrj::deceleration impulse":                                 dict(mean_m=None,          sd_m=None,           mean_f=80.17035699,     sd_f=21.54784022),  # M n=0, F n=2
    "cmrj::displacement depth":                                   dict(mean_m=None,          sd_m=None,           mean_f=28.82627168,     sd_f=4.865237852),  # M n=0, F n=2
    "cmrj::eccentric impulse":                                    dict(mean_m=None,          sd_m=None,           mean_f=0.2623219111,    sd_f=0.1456278115),  # M n=0, F n=2
    "cmrj::eccentric impulse sym. index":                         dict(mean_m=None,          sd_m=None,           mean_f=2.854838825,     sd_f=2.588524193),  # M n=0, F n=2
    "cmrj::eccentric rfd":                                        dict(mean_m=None,          sd_m=None,           mean_f=1634.94027,      sd_f=747.7670222),  # M n=0, F n=2
    "cmrj::eccentric rfd sym. index":                             dict(mean_m=None,          sd_m=None,           mean_f=4.727775987,     sd_f=24.2419489),  # M n=0, F n=2
    "cmrj::eccentric work":                                       dict(mean_m=None,          sd_m=None,           mean_f=188.9110526,     sd_f=20.21700443),  # M n=0, F n=2
    "cmrj::eccentric work sym. index":                            dict(mean_m=None,          sd_m=None,           mean_f=3.594610554,     sd_f=1.186592359),  # M n=0, F n=2
    "cmrj::flight threshold":                                     dict(mean_m=None,          sd_m=None,           mean_f=3.737347813,     sd_f=0.725421435),  # M n=0, F n=2
    "cmrj::flight time":                                          dict(mean_m=None,          sd_m=None,           mean_f=0.3892708333,    sd_f=0.004566731295),  # M n=0, F n=2
    "cmrj::force at min displacement":                            dict(mean_m=None,          sd_m=None,           mean_f=1387.090001,     sd_f=388.9621904),  # M n=0, F n=2
    "cmrj::force peak power":                                     dict(mean_m=None,          sd_m=None,           mean_f=1141.256541,     sd_f=329.4080168),  # M n=0, F n=2
    "cmrj::initiation threshold":                                 dict(mean_m=None,          sd_m=None,           mean_f=652.3356491,     sd_f=184.0499059),  # M n=0, F n=2
    "cmrj::jump height ft":                                       dict(mean_m=None,          sd_m=None,           mean_f=18.60226854,     sd_f=0.4229945192),  # M n=0, F n=2
    "cmrj::jump height ni":                                       dict(mean_m=None,          sd_m=None,           mean_f=17.08549122,     sd_f=0.3370317853),  # M n=0, F n=2
    "cmrj::jump momentum":                                        dict(mean_m=None,          sd_m=None,           mean_f=125.2302135,     sd_f=33.06667787),  # M n=0, F n=2
    "cmrj::jump start time":                                      dict(mean_m=None,          sd_m=None,           mean_f=0.5108333333,    sd_f=0.0288735269),  # M n=0, F n=2
    "cmrj::jump threshold time":                                  dict(mean_m=None,          sd_m=None,           mean_f=0.5108333333,    sd_f=0.0288735269),  # M n=0, F n=2
    "cmrj::landing peak force time":                              dict(mean_m=None,          sd_m=None,           mean_f=1.811458333,     sd_f=0.1207974085),  # M n=0, F n=2
    "cmrj::landing rfd 0-20ms":                                   dict(mean_m=None,          sd_m=None,           mean_f=39243.22863,     sd_f=11643.9254),  # M n=0, F n=2
    "cmrj::landing rfd 0-20ms sym. index":                        dict(mean_m=None,          sd_m=None,           mean_f=-2.912264783,    sd_f=39.64820093),  # M n=0, F n=2
    "cmrj::landing rfd 0-40ms":                                   dict(mean_m=None,          sd_m=None,           mean_f=47335.45187,     sd_f=38060.71174),  # M n=0, F n=2
    "cmrj::landing rfd 0-40ms sym. index":                        dict(mean_m=None,          sd_m=None,           mean_f=-8.614493976,    sd_f=11.92246478),  # M n=0, F n=2
    "cmrj::landing rfd 0-60ms":                                   dict(mean_m=None,          sd_m=None,           mean_f=48898.20116,     sd_f=42153.05113),  # M n=0, F n=2
    "cmrj::landing rfd 0-60ms sym. index":                        dict(mean_m=None,          sd_m=None,           mean_f=-3.843487609,    sd_f=7.88448304),  # M n=0, F n=2
    "cmrj::landing rfd 0-80ms":                                   dict(mean_m=None,          sd_m=None,           mean_f=30730.74265,     sd_f=20406.94972),  # M n=0, F n=2
    "cmrj::landing rfd 0-80ms sym. index":                        dict(mean_m=None,          sd_m=None,           mean_f=-2.633538334,    sd_f=9.617342622),  # M n=0, F n=2
    "cmrj::landing time":                                         dict(mean_m=None,          sd_m=None,           mean_f=1.725208333,     sd_f=0.08367430244),  # M n=0, F n=2
    "cmrj::left avg braking force":                               dict(mean_m=None,          sd_m=None,           mean_f=424.5168014,     sd_f=106.6922856),  # M n=0, F n=2
    "cmrj::left avg braking power":                               dict(mean_m=None,          sd_m=None,           mean_f=-313.8646985,    sd_f=73.44697821),  # M n=0, F n=2
    "cmrj::left avg eccentric force":                             dict(mean_m=None,          sd_m=None,           mean_f=345.6419805,     sd_f=105.2944474),  # M n=0, F n=2
    "cmrj::left avg eccentric power":                             dict(mean_m=None,          sd_m=None,           mean_f=205.1687498,     sd_f=59.21577144),  # M n=0, F n=2
    "cmrj::left avg landing rfd":                                 dict(mean_m=None,          sd_m=None,           mean_f=18441.97794,     sd_f=16818.24587),  # M n=0, F n=2
    "cmrj::left avg propulsive force":                            dict(mean_m=None,          sd_m=None,           mean_f=524.179748,      sd_f=139.1426963),  # M n=0, F n=2
    "cmrj::left avg propulsive power":                            dict(mean_m=None,          sd_m=None,           mean_f=565.9622459,     sd_f=147.7592519),  # M n=0, F n=2
    "cmrj::left avg rfd":                                         dict(mean_m=None,          sd_m=None,           mean_f=819.363595,      sd_f=200.5312893),  # M n=0, F n=2
    "cmrj::left braking impulse":                                 dict(mean_m=None,          sd_m=None,           mean_f=125.5419587,     sd_f=16.80952055),  # M n=0, F n=2
    "cmrj::left braking rfd":                                     dict(mean_m=None,          sd_m=None,           mean_f=2343.469108,     sd_f=885.9358398),  # M n=0, F n=2
    "cmrj::left braking work":                                    dict(mean_m=None,          sd_m=None,           mean_f=-92.81466218,    sd_f=11.7568177),  # M n=0, F n=2
    "cmrj::left decel rfd":                                       dict(mean_m=None,          sd_m=None,           mean_f=2147.810466,     sd_f=664.6755811),  # M n=0, F n=2
    "cmrj::left eccentric impulse":                               dict(mean_m=None,          sd_m=None,           mean_f=163.3249036,     sd_f=19.68425224),  # M n=0, F n=2
    "cmrj::left eccentric rfd":                                   dict(mean_m=None,          sd_m=None,           mean_f=820.1028198,     sd_f=199.4858675),  # M n=0, F n=2
    "cmrj::left eccentric work":                                  dict(mean_m=None,          sd_m=None,           mean_f=97.20126746,     sd_f=10.58387088),  # M n=0, F n=2
    "cmrj::left landing rfd 0-20ms":                              dict(mean_m=None,          sd_m=None,           mean_f=20710.50947,     sd_f=12897.68628),  # M n=0, F n=2
    "cmrj::left landing rfd 0-40ms":                              dict(mean_m=None,          sd_m=None,           mean_f=22981.34324,     sd_f=19429.11676),  # M n=0, F n=2
    "cmrj::left landing rfd 0-60ms":                              dict(mean_m=None,          sd_m=None,           mean_f=24684.33914,     sd_f=21791.81606),  # M n=0, F n=2
    "cmrj::left landing rfd 0-80ms":                              dict(mean_m=None,          sd_m=None,           mean_f=15528.40457,     sd_f=11326.51873),  # M n=0, F n=2
    "cmrj::left net impulse":                                     dict(mean_m=None,          sd_m=None,           mean_f=57.10281177,     sd_f=5.629766016),  # M n=0, F n=2
    "cmrj::left p1 impulse":                                      dict(mean_m=None,          sd_m=None,           mean_f=99.91955787,     sd_f=16.8724839),  # M n=0, F n=2
    "cmrj::left p2 impulse":                                      dict(mean_m=None,          sd_m=None,           mean_f=75.39362065,     sd_f=16.67005171),  # M n=0, F n=2
    "cmrj::left peak braking force":                              dict(mean_m=None,          sd_m=None,           mean_f=717.2083112,     sd_f=153.4680207),  # M n=0, F n=2
    "cmrj::left peak braking power":                              dict(mean_m=None,          sd_m=None,           mean_f=-561.0637622,    sd_f=160.6872996),  # M n=0, F n=2
    "cmrj::left peak eccentric force":                            dict(mean_m=None,          sd_m=None,           mean_f=717.2083112,     sd_f=153.4680207),  # M n=0, F n=2
    "cmrj::left peak eccentric power":                            dict(mean_m=None,          sd_m=None,           mean_f=561.0637622,     sd_f=160.6872996),  # M n=0, F n=2
    "cmrj::left peak force":                                      dict(mean_m=None,          sd_m=None,           mean_f=717.9088212,     sd_f=152.47735),  # M n=0, F n=2
    "cmrj::left peak landing force":                              dict(mean_m=None,          sd_m=None,           mean_f=1785.272281,     sd_f=1201.191349),  # M n=0, F n=2
    "cmrj::left peak propulsive force":                           dict(mean_m=None,          sd_m=None,           mean_f=712.6184312,     sd_f=152.5529114),  # M n=0, F n=2
    "cmrj::left peak propulsive power":                           dict(mean_m=None,          sd_m=None,           mean_f=1031.238218,     sd_f=271.079739),  # M n=0, F n=2
    "cmrj::left propulsive impulse":                              dict(mean_m=None,          sd_m=None,           mean_f=175.3131785,     sd_f=33.54253561),  # M n=0, F n=2
    "cmrj::left propulsive rfd":                                  dict(mean_m=None,          sd_m=None,           mean_f=72.2252,         sd_f=22.88819798),  # M n=0, F n=2
    "cmrj::left propulsive work":                                 dict(mean_m=None,          sd_m=None,           mean_f=189.2891171,     sd_f=35.6687042),  # M n=0, F n=2
    "cmrj::left rebound avg braking force":                       dict(mean_m=None,          sd_m=None,           mean_f=946.2381704,     sd_f=608.8409338),  # M n=0, F n=2
    "cmrj::left rebound avg braking power":                       dict(mean_m=None,          sd_m=None,           mean_f=-975.4425993,    sd_f=627.9190159),  # M n=0, F n=2
    "cmrj::left rebound avg propulsive force":                    dict(mean_m=None,          sd_m=None,           mean_f=676.019194,      sd_f=280.9268453),  # M n=0, F n=2
    "cmrj::left rebound avg propulsive power":                    dict(mean_m=None,          sd_m=None,           mean_f=698.8828256,     sd_f=230.5856557),  # M n=0, F n=2
    "cmrj::left rebound braking impulse":                         dict(mean_m=None,          sd_m=None,           mean_f=103.3852936,     sd_f=10.55201145),  # M n=0, F n=2
    "cmrj::left rebound braking rfd":                             dict(mean_m=None,          sd_m=None,           mean_f=25459.96713,     sd_f=21782.56823),  # M n=0, F n=2
    "cmrj::left rebound braking work":                            dict(mean_m=None,          sd_m=None,           mean_f=-106.4100319,    sd_f=11.98183473),  # M n=0, F n=2
    "cmrj::left rebound p1 impulse":                              dict(mean_m=None,          sd_m=None,           mean_f=82.07366727,     sd_f=14.1332305),  # M n=0, F n=2
    "cmrj::left rebound p2 impulse":                              dict(mean_m=None,          sd_m=None,           mean_f=32.37129155,     sd_f=11.32391658),  # M n=0, F n=2
    "cmrj::left rebound peak braking force":                      dict(mean_m=None,          sd_m=None,           mean_f=1676.949411,     sd_f=1125.054036),  # M n=0, F n=2
    "cmrj::left rebound peak braking power":                      dict(mean_m=None,          sd_m=None,           mean_f=-1960.237082,    sd_f=1145.573367),  # M n=0, F n=2
    "cmrj::left rebound peak propulsive force":                   dict(mean_m=None,          sd_m=None,           mean_f=1327.887081,     sd_f=929.2381655),  # M n=0, F n=2
    "cmrj::left rebound peak propulsive power":                   dict(mean_m=None,          sd_m=None,           mean_f=1202.397733,     sd_f=456.8937349),  # M n=0, F n=2
    "cmrj::left rebound propulsive impulse":                      dict(mean_m=None,          sd_m=None,           mean_f=114.4449588,     sd_f=2.809313922),  # M n=0, F n=2
    "cmrj::left rebound propulsive rfd":                          dict(mean_m=None,          sd_m=None,           mean_f=795.4923429,     sd_f=256.4950249),  # M n=0, F n=2
    "cmrj::left rebound propulsive work":                         dict(mean_m=None,          sd_m=None,           mean_f=122.0086184,     sd_f=5.662014483),  # M n=0, F n=2
    "cmrj::left rebound time to peak braking force":              dict(mean_m=None,          sd_m=None,           mean_f=0.08572916667,   sd_f=0.03432414167),  # M n=0, F n=2
    "cmrj::left rebound time to peak braking power":              dict(mean_m=None,          sd_m=None,           mean_f=0.06864583333,   sd_f=0.02990472429),  # M n=0, F n=2
    "cmrj::left rebound time to peak propulsive force":           dict(mean_m=None,          sd_m=None,           mean_f=0.01020833333,   sd_f=0.01031197389),  # M n=0, F n=2
    "cmrj::left rebound time to peak propulsive power":           dict(mean_m=None,          sd_m=None,           mean_f=0.1039583333,    sd_f=0.0727730729),  # M n=0, F n=2
    "cmrj::left time to peak braking force":                      dict(mean_m=None,          sd_m=None,           mean_f=0.2871875,       sd_f=0.04286834861),  # M n=0, F n=2
    "cmrj::left time to peak braking power":                      dict(mean_m=None,          sd_m=None,           mean_f=0.1753125,       sd_f=0.0195927504),  # M n=0, F n=2
    "cmrj::left time to peak eccentric force":                    dict(mean_m=None,          sd_m=None,           mean_f=0.4715625,       sd_f=0.09619598502),  # M n=0, F n=2
    "cmrj::left time to peak eccentric power":                    dict(mean_m=None,          sd_m=None,           mean_f=0.3596875,       sd_f=0.07292038681),  # M n=0, F n=2
    "cmrj::left time to peak force":                              dict(mean_m=None,          sd_m=None,           mean_f=0.4740625,       sd_f=0.09973151893),  # M n=0, F n=2
    "cmrj::left time to peak landing force":                      dict(mean_m=None,          sd_m=None,           mean_f=0.2282291667,    sd_f=0.0693848529),  # M n=0, F n=2
    "cmrj::left time to peak power":                              dict(mean_m=None,          sd_m=None,           mean_f=0.7564583333,    sd_f=0.1172618745),  # M n=0, F n=2
    "cmrj::left time to peak propulsive force":                   dict(mean_m=None,          sd_m=None,           mean_f=0.003229166667,  sd_f=0.002504336517),  # M n=0, F n=2
    "cmrj::left time to peak propulsive power":                   dict(mean_m=None,          sd_m=None,           mean_f=0.2695833333,    sd_f=0.02592724864),  # M n=0, F n=2
    "cmrj::min braking velocity":                                 dict(mean_m=None,          sd_m=None,           mean_f=-1.173852144,    sd_f=0.00487954258),  # M n=0, F n=2
    "cmrj::min eccentric velocity":                               dict(mean_m=None,          sd_m=None,           mean_f=-1.173852144,    sd_f=0.00487954258),  # M n=0, F n=2
    "cmrj::min unweight force":                                   dict(mean_m=None,          sd_m=None,           mean_f=154.3018313,     sd_f=82.35563438),  # M n=0, F n=2
    "cmrj::net impulse":                                          dict(mean_m=None,          sd_m=None,           mean_f=125.2302135,     sd_f=33.06667787),  # M n=0, F n=2
    "cmrj::net impulse sym. index":                               dict(mean_m=None,          sd_m=None,           mean_f=-4.471396856,    sd_f=34.13477069),  # M n=0, F n=2
    "cmrj::p1 avg force":                                         dict(mean_m=None,          sd_m=None,           mean_f=1180.210757,     sd_f=356.4849081),  # M n=0, F n=2
    "cmrj::p1 avg power":                                         dict(mean_m=None,          sd_m=None,           mean_f=783.6776202,     sd_f=213.3046746),  # M n=0, F n=2
    "cmrj::p1 avg velocity":                                      dict(mean_m=None,          sd_m=None,           mean_f=0.7071701849,    sd_f=0.02735061594),  # M n=0, F n=2
    "cmrj::p1 duration":                                          dict(mean_m=None,          sd_m=None,           mean_f=0.1694791667,    sd_f=0.01281631041),  # M n=0, F n=2
    "cmrj::p1 impulse":                                           dict(mean_m=None,          sd_m=None,           mean_f=84.53798884,     sd_f=22.25766576),  # M n=0, F n=2
    "cmrj::p1 impulse sym. index":                                dict(mean_m=None,          sd_m=None,           mean_f=1.99398061,      sd_f=6.071661274),  # M n=0, F n=2
    "cmrj::p1 p2 duration ratio":                                 dict(mean_m=None,          sd_m=None,           mean_f=1.004353371,     sd_f=0.001388367359),  # M n=0, F n=2
    "cmrj::p1 p2 force ratio":                                    dict(mean_m=None,          sd_m=None,           mean_f=1.287429316,     sd_f=0.01308745823),  # M n=0, F n=2
    "cmrj::p1 p2 power ratio":                                    dict(mean_m=None,          sd_m=None,           mean_f=0.5231200164,    sd_f=0.00539041678),  # M n=0, F n=2
    "cmrj::p1 p2 velocity ratio":                                 dict(mean_m=None,          sd_m=None,           mean_f=0.4200847402,    sd_f=0.01241283566),  # M n=0, F n=2
    "cmrj::p1 peak force":                                        dict(mean_m=None,          sd_m=None,           mean_f=1388.765941,     sd_f=388.0632031),  # M n=0, F n=2
    "cmrj::p1 peak power":                                        dict(mean_m=None,          sd_m=None,           mean_f=1272.971527,     sd_f=404.7147706),  # M n=0, F n=2
    "cmrj::p1 peak velocity":                                     dict(mean_m=None,          sd_m=None,           mean_f=1.231214224,     sd_f=0.01452797901),  # M n=0, F n=2
    "cmrj::p2 avg force":                                         dict(mean_m=None,          sd_m=None,           mean_f=916.3708585,     sd_f=266.2659331),  # M n=0, F n=2
    "cmrj::p2 avg power":                                         dict(mean_m=None,          sd_m=None,           mean_f=1502.15926,      sd_f=421.213322),  # M n=0, F n=2
    "cmrj::p2 avg velocity":                                      dict(mean_m=None,          sd_m=None,           mean_f=1.682866017,     sd_f=0.01501390301),  # M n=0, F n=2
    "cmrj::p2 duration":                                          dict(mean_m=None,          sd_m=None,           mean_f=0.16875,         sd_f=0.01296362432),  # M n=0, F n=2
    "cmrj::p2 impulse":                                           dict(mean_m=None,          sd_m=None,           mean_f=40.95454662,     sd_f=10.95463992),  # M n=0, F n=2
    "cmrj::p2 impulse sym. index":                                dict(mean_m=None,          sd_m=None,           mean_f=-1.66240137,     sd_f=0.402300423),  # M n=0, F n=2
    "cmrj::p2 peak force":                                        dict(mean_m=None,          sd_m=None,           mean_f=1174.792561,     sd_f=348.0009371),  # M n=0, F n=2
    "cmrj::p2 peak power":                                        dict(mean_m=None,          sd_m=None,           mean_f=2091.90781,      sd_f=548.5093479),  # M n=0, F n=2
    "cmrj::p2 peak velocity":                                     dict(mean_m=None,          sd_m=None,           mean_f=1.996156356,     sd_f=0.03962452295),  # M n=0, F n=2
    "cmrj::peak braking force":                                   dict(mean_m=None,          sd_m=None,           mean_f=1392.719681,     sd_f=390.5715372),  # M n=0, F n=2
    "cmrj::peak braking force sym. index":                        dict(mean_m=None,          sd_m=None,           mean_f=3.83696033,      sd_f=7.061904076),  # M n=0, F n=2
    "cmrj::peak braking power":                                   dict(mean_m=None,          sd_m=None,           mean_f=-1069.084674,    sd_f=350.3224113),  # M n=0, F n=2
    "cmrj::peak braking power sym. index":                        dict(mean_m=None,          sd_m=None,           mean_f=5.209292923,     sd_f=4.236959753),  # M n=0, F n=2
    "cmrj::peak eccentric force":                                 dict(mean_m=None,          sd_m=None,           mean_f=1392.719681,     sd_f=390.5715372),  # M n=0, F n=2
    "cmrj::peak eccentric force sym. index":                      dict(mean_m=None,          sd_m=None,           mean_f=3.83696033,      sd_f=7.061904076),  # M n=0, F n=2
    "cmrj::peak eccentric power":                                 dict(mean_m=None,          sd_m=None,           mean_f=1069.084674,     sd_f=350.3224113),  # M n=0, F n=2
    "cmrj::peak eccentric power sym. index":                      dict(mean_m=None,          sd_m=None,           mean_f=5.883013561,     sd_f=3.284174889),  # M n=0, F n=2
    "cmrj::peak force":                                           dict(mean_m=None,          sd_m=None,           mean_f=1394.395621,     sd_f=389.6725499),  # M n=0, F n=2
    "cmrj::peak force sym. index":                                dict(mean_m=None,          sd_m=None,           mean_f=3.772319565,     sd_f=7.084454836),  # M n=0, F n=2
    "cmrj::peak force time":                                      dict(mean_m=None,          sd_m=None,           mean_f=1.185729167,     sd_f=0.1831111935),  # M n=0, F n=2
    "cmrj::peak landing force":                                   dict(mean_m=None,          sd_m=None,           mean_f=3334.742061,     sd_f=2477.705927),  # M n=0, F n=2
    "cmrj::peak landing force sym. index":                        dict(mean_m=None,          sd_m=None,           mean_f=1.219331396,     sd_f=1.943881625),  # M n=0, F n=2
    "cmrj::peak power":                                           dict(mean_m=None,          sd_m=None,           mean_f=2091.90781,      sd_f=548.5093479),  # M n=0, F n=2
    "cmrj::peak propulsive force":                                dict(mean_m=None,          sd_m=None,           mean_f=1388.765941,     sd_f=388.0632031),  # M n=0, F n=2
    "cmrj::peak propulsive force sym. index":                     dict(mean_m=None,          sd_m=None,           mean_f=3.515123638,     sd_f=6.918600574),  # M n=0, F n=2
    "cmrj::peak propulsive power":                                dict(mean_m=None,          sd_m=None,           mean_f=2091.90781,      sd_f=548.5093479),  # M n=0, F n=2
    "cmrj::peak propulsive power sym. index":                     dict(mean_m=None,          sd_m=None,           mean_f=-1.968118816,    sd_f=0.7227929537),  # M n=0, F n=2
    "cmrj::peak propulsive velocity":                             dict(mean_m=None,          sd_m=None,           mean_f=1.996156356,     sd_f=0.03962452295),  # M n=0, F n=2
    "cmrj::peak velocity":                                        dict(mean_m=None,          sd_m=None,           mean_f=1.996156356,     sd_f=0.03962452295),  # M n=0, F n=2
    "cmrj::propulsive duration":                                  dict(mean_m=None,          sd_m=None,           mean_f=0.3382291667,    sd_f=0.02577993473),  # M n=0, F n=2
    "cmrj::propulsive impulse":                                   dict(mean_m=None,          sd_m=None,           mean_f=125.4925355,     sd_f=33.21230568),  # M n=0, F n=2
    "cmrj::propulsive impulse sym. index":                        dict(mean_m=None,          sd_m=None,           mean_f=0.4039518715,    sd_f=3.247290656),  # M n=0, F n=2
    "cmrj::propulsive rfd":                                       dict(mean_m=None,          sd_m=None,           mean_f=193.1990905,     sd_f=78.67138451),  # M n=0, F n=2
    "cmrj::propulsive rfd sym. index":                            dict(mean_m=None,          sd_m=None,           mean_f=-57.48579423,    sd_f=9.077759427),  # M n=0, F n=2
    "cmrj::propulsive work":                                      dict(mean_m=None,          sd_m=None,           mean_f=381.9164751,     sd_f=77.87214209),  # M n=0, F n=2
    "cmrj::propulsive work sym. index":                           dict(mean_m=None,          sd_m=None,           mean_f=-0.7533580212,   sd_f=1.569986963),  # M n=0, F n=2
    "cmrj::rebound avg braking force":                            dict(mean_m=None,          sd_m=None,           mean_f=1871.243673,     sd_f=1118.659066),  # M n=0, F n=2
    "cmrj::rebound avg braking force symmetry index":             dict(mean_m=None,          sd_m=None,           mean_f=-1.163822245,    sd_f=6.571956646),  # M n=0, F n=2
    "cmrj::rebound avg braking power":                            dict(mean_m=None,          sd_m=None,           mean_f=-1926.355737,    sd_f=1113.012289),  # M n=0, F n=2
    "cmrj::rebound avg braking power symmetry index":             dict(mean_m=None,          sd_m=None,           mean_f=-1.897986817,    sd_f=9.205533883),  # M n=0, F n=2
    "cmrj::rebound avg braking velocity":                         dict(mean_m=None,          sd_m=None,           mean_f=-1.251688191,    sd_f=0.08536875011),  # M n=0, F n=2
    "cmrj::rebound avg propulsive force":                         dict(mean_m=None,          sd_m=None,           mean_f=1365.332839,     sd_f=561.8041211),  # M n=0, F n=2
    "cmrj::rebound avg propulsive force symmetry index":          dict(mean_m=None,          sd_m=None,           mean_f=-1.088120828,    sd_f=0.5205222572),  # M n=0, F n=2
    "cmrj::rebound avg propulsive power":                         dict(mean_m=None,          sd_m=None,           mean_f=1440.805101,     sd_f=489.7617684),  # M n=0, F n=2
    "cmrj::rebound avg propulsive power symmetry index":          dict(mean_m=None,          sd_m=None,           mean_f=-2.835068886,    sd_f=0.7004582941),  # M n=0, F n=2
    "cmrj::rebound avg propulsive velocity":                      dict(mean_m=None,          sd_m=None,           mean_f=1.294142937,     sd_f=0.01631887293),  # M n=0, F n=2
    "cmrj::rebound braking impulse":                              dict(mean_m=None,          sd_m=None,           mean_f=125.210778,      sd_f=32.85586675),  # M n=0, F n=2
    "cmrj::rebound braking impulse symmetry index":               dict(mean_m=None,          sd_m=None,           mean_f=-1.17707767,     sd_f=6.570941582),  # M n=0, F n=2
    "cmrj::rebound braking rfd":                                  dict(mean_m=None,          sd_m=None,           mean_f=49048.49367,     sd_f=46586.98797),  # M n=0, F n=2
    "cmrj::rebound braking rfd symmetry index":                   dict(mean_m=None,          sd_m=None,           mean_f=1.182326175,     sd_f=2.293401415),  # M n=0, F n=2
    "cmrj::rebound braking work":                                 dict(mean_m=None,          sd_m=None,           mean_f=-217.5041453,    sd_f=1.797045422),  # M n=0, F n=2
    "cmrj::rebound braking work symmetry index":                  dict(mean_m=None,          sd_m=None,           mean_f=-1.897986817,    sd_f=9.205533883),  # M n=0, F n=2
    "cmrj::rebound flight time":                                  dict(mean_m=None,          sd_m=None,           mean_f=0.3305208333,    sd_f=0.002798964342),  # M n=0, F n=2
    "cmrj::rebound force at min displacement":                    dict(mean_m=None,          sd_m=None,           mean_f=2540.255791,     sd_f=1721.833229),  # M n=0, F n=2
    "cmrj::rebound jump momentum":                                dict(mean_m=None,          sd_m=None,           mean_f=113.9653942,     sd_f=19.08844472),  # M n=0, F n=2
    "cmrj::rebound min braking velocity":                         dict(mean_m=None,          sd_m=None,           mean_f=-1.903544387,    sd_f=0.03705608462),  # M n=0, F n=2
    "cmrj::rebound p1 avg force":                                 dict(mean_m=None,          sd_m=None,           mean_f=1974.086138,     sd_f=1057.642033),  # M n=0, F n=2
    "cmrj::rebound p1 avg power":                                 dict(mean_m=None,          sd_m=None,           mean_f=1565.766672,     sd_f=909.5610714),  # M n=0, F n=2
    "cmrj::rebound p1 avg velocity":                              dict(mean_m=None,          sd_m=None,           mean_f=0.8356238453,    sd_f=0.07888084516),  # M n=0, F n=2
    "cmrj::rebound p1 duration":                                  dict(mean_m=None,          sd_m=None,           mean_f=0.09270833333,   sd_f=0.03564996688),  # M n=0, F n=2
    "cmrj::rebound p1 impulse":                                   dict(mean_m=None,          sd_m=None,           mean_f=103.8886011,     sd_f=33.09072264),  # M n=0, F n=2
    "cmrj::rebound p1 impulse symmetry index":                    dict(mean_m=None,          sd_m=None,           mean_f=0.7701815582,    sd_f=1.395263139),  # M n=0, F n=2
    "cmrj::rebound p1 p2 duration ratio":                         dict(mean_m=None,          sd_m=None,           mean_f=1.007281024,     sd_f=0.007899950835),  # M n=0, F n=2
    "cmrj::rebound p1 p2 force ratio":                            dict(mean_m=None,          sd_m=None,           mean_f=2.645137288,     sd_f=1.298666179),  # M n=0, F n=2
    "cmrj::rebound p1 p2 power ratio":                            dict(mean_m=None,          sd_m=None,           mean_f=1.22577991,      sd_f=0.7067700367),  # M n=0, F n=2
    "cmrj::rebound p1 p2 velocity ratio":                         dict(mean_m=None,          sd_m=None,           mean_f=0.4810687934,    sd_f=0.07920995588),  # M n=0, F n=2
    "cmrj::rebound p1 peak force":                                dict(mean_m=None,          sd_m=None,           mean_f=2555.590801,     sd_f=1736.801223),  # M n=0, F n=2
    "cmrj::rebound p1 peak power":                                dict(mean_m=None,          sd_m=None,           mean_f=2315.870629,     sd_f=1076.941939),  # M n=0, F n=2
    "cmrj::rebound p1 peak velocity":                             dict(mean_m=None,          sd_m=None,           mean_f=1.505922879,     sd_f=0.06753001656),  # M n=0, F n=2
    "cmrj::rebound p2 avg force":                                 dict(mean_m=None,          sd_m=None,           mean_f=749.8368667,     sd_f=55.81711488),  # M n=0, F n=2
    "cmrj::rebound p2 avg power":                                 dict(mean_m=None,          sd_m=None,           mean_f=1322.20437,      sd_f=72.88858674),  # M n=0, F n=2
    "cmrj::rebound p2 avg velocity":                              dict(mean_m=None,          sd_m=None,           mean_f=1.758571303,     sd_f=0.1062622077),  # M n=0, F n=2
    "cmrj::rebound p2 duration":                                  dict(mean_m=None,          sd_m=None,           mean_f=0.0921875,       sd_f=0.03609190862),  # M n=0, F n=2
    "cmrj::rebound p2 impulse":                                   dict(mean_m=None,          sd_m=None,           mean_f=10.09622863,     sd_f=13.79146681),  # M n=0, F n=2
    "cmrj::rebound p2 impulse symmetry index":                    dict(mean_m=None,          sd_m=None,           mean_f=-6.923269835,    sd_f=4.701931034),  # M n=0, F n=2
    "cmrj::rebound p2 peak force":                                dict(mean_m=None,          sd_m=None,           mean_f=1416.782791,     sd_f=496.6512298),  # M n=0, F n=2
    "cmrj::rebound p2 peak power":                                dict(mean_m=None,          sd_m=None,           mean_f=2289.080622,     sd_f=744.4962801),  # M n=0, F n=2
    "cmrj::rebound p2 peak velocity":                             dict(mean_m=None,          sd_m=None,           mean_f=1.882269537,     sd_f=0.1766588513),  # M n=0, F n=2
    "cmrj::rebound peak braking force":                           dict(mean_m=None,          sd_m=None,           mean_f=3209.696391,     sd_f=2338.275203),  # M n=0, F n=2
    "cmrj::rebound peak braking force symmetry index":            dict(mean_m=None,          sd_m=None,           mean_f=2.079964014,     sd_f=1.182255032),  # M n=0, F n=2
    "cmrj::rebound peak braking power":                           dict(mean_m=None,          sd_m=None,           mean_f=-3906.980448,    sd_f=2400.955617),  # M n=0, F n=2
    "cmrj::rebound peak braking power symmetry index":            dict(mean_m=None,          sd_m=None,           mean_f=-2.849744062,    sd_f=1.110986598),  # M n=0, F n=2
    "cmrj::rebound peak propulsive force":                        dict(mean_m=None,          sd_m=None,           mean_f=2555.590801,     sd_f=1736.801223),  # M n=0, F n=2
    "cmrj::rebound peak propulsive force symmetry index":         dict(mean_m=None,          sd_m=None,           mean_f=2.007597699,     sd_f=3.774265644),  # M n=0, F n=2
    "cmrj::rebound peak propulsive power":                        dict(mean_m=None,          sd_m=None,           mean_f=2420.012915,     sd_f=929.6625052),  # M n=0, F n=2
    "cmrj::rebound peak propulsive power symmetry index":         dict(mean_m=None,          sd_m=None,           mean_f=-0.7799195532,   sd_f=0.09507459805),  # M n=0, F n=2
    "cmrj::rebound peak propulsive velocity":                     dict(mean_m=None,          sd_m=None,           mean_f=1.882269537,     sd_f=0.1766588513),  # M n=0, F n=2
    "cmrj::rebound propulsive impulse symmetry index":            dict(mean_m=None,          sd_m=None,           mean_f=-1.110290113,    sd_f=0.4899375288),  # M n=0, F n=2
    "cmrj::rebound propulsive rfd":                               dict(mean_m=None,          sd_m=None,           mean_f=819.4482246,     sd_f=796.0571026),  # M n=0, F n=2
    "cmrj::rebound propulsive rfd symmetry index":                dict(mean_m=None,          sd_m=None,           mean_f=8.629531534,     sd_f=6.867491878),  # M n=0, F n=2
    "cmrj::rebound propulsive work":                              dict(mean_m=None,          sd_m=None,           mean_f=251.1306166,     sd_f=8.767066259),  # M n=0, F n=2
    "cmrj::rebound propulsive work symmetry index":               dict(mean_m=None,          sd_m=None,           mean_f=-2.835068886,    sd_f=0.7004582941),  # M n=0, F n=2
    "cmrj::rebound relative force at min displacement":           dict(mean_m=None,          sd_m=None,           mean_f=3.561181284,     sd_f=1.586141967),  # M n=0, F n=2
    "cmrj::rebound rsi":                                          dict(mean_m=None,          sd_m=None,           mean_f=1.177308078,     sd_f=0.558871692),  # M n=0, F n=2
    "cmrj::rebound time to peak braking force":                   dict(mean_m=None,          sd_m=None,           mean_f=0.08625,         sd_f=0.03712310601),  # M n=0, F n=2
    "cmrj::rebound time to peak braking force symmetry index":    dict(mean_m=None,          sd_m=None,           mean_f=0.7109230868,    sd_f=1.430107762),  # M n=0, F n=2
    "cmrj::rebound time to peak braking power":                   dict(mean_m=None,          sd_m=None,           mean_f=0.0621875,       sd_f=0.01988737822),  # M n=0, F n=2
    "cmrj::rebound time to peak braking power symmetry index":    dict(mean_m=None,          sd_m=None,           mean_f=8.565439931,     sd_f=13.49324434),  # M n=0, F n=2
    "cmrj::rebound time to peak propulsive force":                dict(mean_m=None,          sd_m=None,           mean_f=0.0078125,       sd_f=0.005745242597),  # M n=0, F n=2
    "cmrj::rebound time to peak propulsive force symmetry index": dict(mean_m=None,          sd_m=None,           mean_f=-4.949494949,    sd_f=0.7142492739),  # M n=0, F n=2
    "cmrj::rebound time to peak propulsive power":                dict(mean_m=None,          sd_m=None,           mean_f=0.1055208333,    sd_f=0.07292038681),  # M n=0, F n=2
    "cmrj::rebound time to peak propulsive power symmetry index": dict(mean_m=None,          sd_m=None,           mean_f=-2.644777553,    sd_f=1.698595862),  # M n=0, F n=2
    "cmrj::rebound time to takeoff":                              dict(mean_m=None,          sd_m=None,           mean_f=0.32125,         sd_f=0.1490816797),  # M n=0, F n=2
    "cmrj::rel. avg. deceleration force":                         dict(mean_m=None,          sd_m=None,           mean_f=16.4881946,      sd_f=0.7781702767),  # M n=0, F n=2
    "cmrj::rel. avg. propulsive force":                           dict(mean_m=None,          sd_m=None,           mean_f=15.2447312,      sd_f=0.3694958554),  # M n=0, F n=2
    "cmrj::rel. min unweight force":                              dict(mean_m=None,          sd_m=None,           mean_f=0.2558503476,    sd_f=0.1925547241),  # M n=0, F n=2
    "cmrj::rel. propulsive impulse":                              dict(mean_m=None,          sd_m=None,           mean_f=1.832795629,     sd_f=0.01728927118),  # M n=0, F n=2
    "cmrj::relative force at min displacement":                   dict(mean_m=None,          sd_m=None,           mean_f=2.061111659,     sd_f=0.01428476784),  # M n=0, F n=2
    "cmrj::relative peak force":                                  dict(mean_m=None,          sd_m=None,           mean_f=2.072251468,     sd_f=0.01229284919),  # M n=0, F n=2
    "cmrj::relative peak landing force":                          dict(mean_m=None,          sd_m=None,           mean_f=4.629053972,     sd_f=2.418086935),  # M n=0, F n=2
    "cmrj::relative peak power":                                  dict(mean_m=None,          sd_m=None,           mean_f=30.5623699,      sd_f=0.3660205843),  # M n=0, F n=2
    "cmrj::right avg braking force":                              dict(mean_m=None,          sd_m=None,           mean_f=395.9568471,     sd_f=120.7035452),  # M n=0, F n=2
    "cmrj::right avg braking power":                              dict(mean_m=None,          sd_m=None,           mean_f=-292.966184,     sd_f=77.83342873),  # M n=0, F n=2
    "cmrj::right avg eccentric force":                            dict(mean_m=None,          sd_m=None,           mean_f=326.9072413,     sd_f=78.70483643),  # M n=0, F n=2
    "cmrj::right avg eccentric power":                            dict(mean_m=None,          sd_m=None,           mean_f=193.468595,      sd_f=55.08173252),  # M n=0, F n=2
    "cmrj::right avg landing rfd":                                dict(mean_m=None,          sd_m=None,           mean_f=8024.805477,     sd_f=5104.699476),  # M n=0, F n=2
    "cmrj::right avg propulsive force":                           dict(mean_m=None,          sd_m=None,           mean_f=524.458254,      sd_f=172.3051336),  # M n=0, F n=2
    "cmrj::right avg propulsive power":                           dict(mean_m=None,          sd_m=None,           mean_f=575.7499951,     sd_f=168.6483382),  # M n=0, F n=2
    "cmrj::right avg rfd":                                        dict(mean_m=None,          sd_m=None,           mean_f=827.2136504,     sd_f=557.2607596),  # M n=0, F n=2
    "cmrj::right braking impulse":                                dict(mean_m=None,          sd_m=None,           mean_f=117.0508724,     sd_f=21.7451036),  # M n=0, F n=2
    "cmrj::right braking rfd":                                    dict(mean_m=None,          sd_m=None,           mean_f=2163.756559,     sd_f=1337.534285),  # M n=0, F n=2
    "cmrj::right braking work":                                   dict(mean_m=None,          sd_m=None,           mean_f=-86.65254772,    sd_f=13.66771792),  # M n=0, F n=2
    "cmrj::right decel rfd":                                      dict(mean_m=None,          sd_m=None,           mean_f=2033.698525,     sd_f=1051.949529),  # M n=0, F n=2
    "cmrj::right eccentric impulse":                              dict(mean_m=None,          sd_m=None,           mean_f=155.3417989,     sd_f=8.366811337),  # M n=0, F n=2
    "cmrj::right eccentric rfd":                                  dict(mean_m=None,          sd_m=None,           mean_f=830.5348583,     sd_f=562.6419693),  # M n=0, F n=2
    "cmrj::right eccentric work":                                 dict(mean_m=None,          sd_m=None,           mean_f=91.70978511,     sd_f=9.633133544),  # M n=0, F n=2
    "cmrj::right landing rfd 0-20ms":                             dict(mean_m=None,          sd_m=None,           mean_f=18532.71916,     sd_f=1253.760881),  # M n=0, F n=2
    "cmrj::right landing rfd 0-40ms":                             dict(mean_m=None,          sd_m=None,           mean_f=24354.10863,     sd_f=18631.59498),  # M n=0, F n=2
    "cmrj::right landing rfd 0-60ms":                             dict(mean_m=None,          sd_m=None,           mean_f=24213.86201,     sd_f=20361.23507),  # M n=0, F n=2
    "cmrj::right landing rfd 0-80ms":                             dict(mean_m=None,          sd_m=None,           mean_f=15202.33808,     sd_f=9080.430987),  # M n=0, F n=2
    "cmrj::right net impulse":                                    dict(mean_m=None,          sd_m=None,           mean_f=68.12740178,     sd_f=38.69644389),  # M n=0, F n=2
    "cmrj::right p1 impulse":                                     dict(mean_m=None,          sd_m=None,           mean_f=97.38458589,     sd_f=27.95979924),  # M n=0, F n=2
    "cmrj::right p2 impulse":                                     dict(mean_m=None,          sd_m=None,           mean_f=77.82334365,     sd_f=16.62611387),  # M n=0, F n=2
    "cmrj::right peak braking force":                             dict(mean_m=None,          sd_m=None,           mean_f=677.2439302,     sd_f=237.2817639),  # M n=0, F n=2
    "cmrj::right peak braking power":                             dict(mean_m=None,          sd_m=None,           mean_f=-513.1163913,    sd_f=187.6287877),  # M n=0, F n=2
    "cmrj::right peak eccentric force":                           dict(mean_m=None,          sd_m=None,           mean_f=677.2439302,     sd_f=237.2817639),  # M n=0, F n=2
    "cmrj::right peak eccentric power":                           dict(mean_m=None,          sd_m=None,           mean_f=513.1163913,     sd_f=187.6287877),  # M n=0, F n=2
    "cmrj::right peak force":                                     dict(mean_m=None,          sd_m=None,           mean_f=678.7687102,     sd_f=237.0189182),  # M n=0, F n=2
    "cmrj::right peak landing force":                             dict(mean_m=None,          sd_m=None,           mean_f=1762.93351,      sd_f=1259.821668),  # M n=0, F n=2
    "cmrj::right peak propulsive force":                          dict(mean_m=None,          sd_m=None,           mean_f=676.9443702,     sd_f=235.2849227),  # M n=0, F n=2
    "cmrj::right peak propulsive power":                          dict(mean_m=None,          sd_m=None,           mean_f=1069.414582,     sd_f=267.6349652),  # M n=0, F n=2
    "cmrj::right propulsive impulse":                             dict(mean_m=None,          sd_m=None,           mean_f=175.2079295,     sd_f=44.58591311),  # M n=0, F n=2
    "cmrj::right propulsive rfd":                                 dict(mean_m=None,          sd_m=None,           mean_f=229.6455543,     sd_f=28.70989296),  # M n=0, F n=2
    "cmrj::right propulsive work":                                dict(mean_m=None,          sd_m=None,           mean_f=192.6273579,     sd_f=42.20343789),  # M n=0, F n=2
    "cmrj::right rebound avg braking force":                      dict(mean_m=None,          sd_m=None,           mean_f=925.0055029,     sd_f=509.8181325),  # M n=0, F n=2
    "cmrj::right rebound avg braking power":                      dict(mean_m=None,          sd_m=None,           mean_f=-950.9131373,    sd_f=485.0932726),  # M n=0, F n=2
    "cmrj::right rebound avg propulsive force":                   dict(mean_m=None,          sd_m=None,           mean_f=689.3136455,     sd_f=280.8772759),  # M n=0, F n=2
    "cmrj::right rebound avg propulsive power":                   dict(mean_m=None,          sd_m=None,           mean_f=741.9222751,     sd_f=259.1761127),  # M n=0, F n=2
    "cmrj::right rebound braking impulse":                        dict(mean_m=None,          sd_m=None,           mean_f=106.3866023,     sd_f=4.600420299),  # M n=0, F n=2
    "cmrj::right rebound braking rfd":                            dict(mean_m=None,          sd_m=None,           mean_f=24699.47082,     sd_f=23172.00954),  # M n=0, F n=2
    "cmrj::right rebound braking work":                           dict(mean_m=None,          sd_m=None,           mean_f=-111.0941134,    sd_f=10.18478931),  # M n=0, F n=2
    "cmrj::right rebound p1 impulse":                             dict(mean_m=None,          sd_m=None,           mean_f=80.86293058,     sd_f=12.04812039),  # M n=0, F n=2
    "cmrj::right rebound p2 impulse":                             dict(mean_m=None,          sd_m=None,           mean_f=36.38217537,     sd_f=9.769874266),  # M n=0, F n=2
    "cmrj::right rebound peak braking force":                     dict(mean_m=None,          sd_m=None,           mean_f=1611.39895,      sd_f=1124.918082),  # M n=0, F n=2
    "cmrj::right rebound peak braking power":                     dict(mean_m=None,          sd_m=None,           mean_f=-1999.632807,    sd_f=1197.792035),  # M n=0, F n=2
    "cmrj::right rebound peak propulsive force":                  dict(mean_m=None,          sd_m=None,           mean_f=1239.97184,      sd_f=795.31396),  # M n=0, F n=2
    "cmrj::right rebound peak propulsive power":                  dict(mean_m=None,          sd_m=None,           mean_f=1224.881004,     sd_f=468.5299683),  # M n=0, F n=2
    "cmrj::right rebound propulsive impulse":                     dict(mean_m=None,          sd_m=None,           mean_f=117.245106,      sd_f=2.278246124),  # M n=0, F n=2
    "cmrj::right rebound propulsive rfd":                         dict(mean_m=None,          sd_m=None,           mean_f=529.7285707,     sd_f=193.7832719),  # M n=0, F n=2
    "cmrj::right rebound propulsive work":                        dict(mean_m=None,          sd_m=None,           mean_f=129.1219982,     sd_f=3.105051775),  # M n=0, F n=2
    "cmrj::right rebound time to peak braking force":             dict(mean_m=None,          sd_m=None,           mean_f=0.08322916667,   sd_f=0.03373488602),  # M n=0, F n=2
    "cmrj::right rebound time to peak braking power":             dict(mean_m=None,          sd_m=None,           mean_f=0.05729166667,   sd_f=0.0126689965),  # M n=0, F n=2
    "cmrj::right rebound time to peak propulsive force":          dict(mean_m=None,          sd_m=None,           mean_f=0.01114583333,   sd_f=0.009280776503),  # M n=0, F n=2
    "cmrj::right rebound time to peak propulsive power":          dict(mean_m=None,          sd_m=None,           mean_f=0.1079166667,    sd_f=0.07306770072),  # M n=0, F n=2
    "cmrj::right time to peak braking force":                     dict(mean_m=None,          sd_m=None,           mean_f=0.2960416667,    sd_f=0.04213177905),  # M n=0, F n=2
    "cmrj::right time to peak braking power":                     dict(mean_m=None,          sd_m=None,           mean_f=0.1772916667,    sd_f=0.02062394778),  # M n=0, F n=2
    "cmrj::right time to peak eccentric force":                   dict(mean_m=None,          sd_m=None,           mean_f=0.4804166667,    sd_f=0.09545941546),  # M n=0, F n=2
    "cmrj::right time to peak eccentric power":                   dict(mean_m=None,          sd_m=None,           mean_f=0.3616666667,    sd_f=0.0739515842),  # M n=0, F n=2
    "cmrj::right time to peak force":                             dict(mean_m=None,          sd_m=None,           mean_f=0.4841666667,    sd_f=0.09575404329),  # M n=0, F n=2
    "cmrj::right time to peak landing force":                     dict(mean_m=None,          sd_m=None,           mean_f=0.4528125,       sd_f=0.07527740941),  # M n=0, F n=2
    "cmrj::right time to peak power":                             dict(mean_m=None,          sd_m=None,           mean_f=0.7590625,       sd_f=0.1191769554),  # M n=0, F n=2
    "cmrj::right time to peak propulsive force":                  dict(mean_m=None,          sd_m=None,           mean_f=0.005,           sd_f=0.001767766953),  # M n=0, F n=2
    "cmrj::right time to peak propulsive power":                  dict(mean_m=None,          sd_m=None,           mean_f=0.2721875,       sd_f=0.02784232951),  # M n=0, F n=2
    "cmrj::rsi":                                                  dict(mean_m=None,          sd_m=None,           mean_f=0.4784511859,    sd_f=0.07454894478),  # M n=0, F n=2
    "cmrj::rsi modified":                                         dict(mean_m=None,          sd_m=None,           mean_f=0.2095879278,    sd_f=0.02597228135),  # M n=0, F n=2
    "cmrj::takeoff time":                                         dict(mean_m=None,          sd_m=None,           mean_f=1.3359375,       sd_f=0.08824103374),  # M n=0, F n=2
    "cmrj::takeoff velocity":                                     dict(mean_m=None,          sd_m=None,           mean_f=1.829122727,     sd_f=0.01840609886),  # M n=0, F n=2
    "cmrj::time to peak braking force":                           dict(mean_m=None,          sd_m=None,           mean_f=0.29375,         sd_f=0.03977475644),  # M n=0, F n=2
    "cmrj::time to peak braking force sym. index":                dict(mean_m=None,          sd_m=None,           mean_f=-1.668884387,    sd_f=0.361067611),  # M n=0, F n=2
    "cmrj::time to peak braking power":                           dict(mean_m=None,          sd_m=None,           mean_f=0.1769791667,    sd_f=0.0207712617),  # M n=0, F n=2
    "cmrj::time to peak braking power sym. index":                dict(mean_m=None,          sd_m=None,           mean_f=0.2751504074,    sd_f=0.2723325611),  # M n=0, F n=2
    "cmrj::time to peak eccentric force":                         dict(mean_m=None,          sd_m=None,           mean_f=0.478125,        sd_f=0.09310239286),  # M n=0, F n=2
    "cmrj::time to peak eccentric force sym. index":              dict(mean_m=None,          sd_m=None,           mean_f=-1.019668976,    sd_f=0.2962731687),  # M n=0, F n=2
    "cmrj::time to peak eccentric power":                         dict(mean_m=None,          sd_m=None,           mean_f=0.3613541667,    sd_f=0.07409889811),  # M n=0, F n=2
    "cmrj::time to peak eccentric power sym. index":              dict(mean_m=None,          sd_m=None,           mean_f=1.773995231,     sd_f=0.8953261665),  # M n=0, F n=2
    "cmrj::time to peak force":                                   dict(mean_m=None,          sd_m=None,           mean_f=0.4810416667,    sd_f=0.09487015981),  # M n=0, F n=2
    "cmrj::time to peak landing force":                           dict(mean_m=None,          sd_m=None,           mean_f=0.2784375,       sd_f=0.01193242693),  # M n=0, F n=2
    "cmrj::time to peak landing force sym. index":                dict(mean_m=None,          sd_m=None,           mean_f=-28.57426781,    sd_f=28.32592411),  # M n=0, F n=2
    "cmrj::time to peak power":                                   dict(mean_m=None,          sd_m=None,           mean_f=0.7572916667,    sd_f=0.1172618745),  # M n=0, F n=2
    "cmrj::time to peak power sym. index":                        dict(mean_m=None,          sd_m=None,           mean_f=-0.1681492765,   sd_f=0.09477752992),  # M n=0, F n=2
    "cmrj::time to peak propulsive force":                        dict(mean_m=None,          sd_m=None,           mean_f=0.002916666667,  sd_f=0.001767766953),  # M n=0, F n=2
    "cmrj::time to peak propulsive force sym. index":             dict(mean_m=None,          sd_m=None,           mean_f=-52.86842105,    sd_f=2.642346393),  # M n=0, F n=2
    "cmrj::time to peak propulsive power":                        dict(mean_m=None,          sd_m=None,           mean_f=0.2704166667,    sd_f=0.02592724864),  # M n=0, F n=2
    "cmrj::time to peak propulsive power sym. index":             dict(mean_m=None,          sd_m=None,           mean_f=-0.4759307503,   sd_f=0.2690753352),  # M n=0, F n=2
    "cmrj::time to peak si":                                      dict(mean_m=None,          sd_m=None,           mean_f=-1.202918228,    sd_f=0.6491141095),  # M n=0, F n=2
    "cmrj::time to takeoff":                                      dict(mean_m=None,          sd_m=None,           mean_f=0.8251041667,    sd_f=0.1171145606),  # M n=0, F n=2
    "cmrj::unweighted duration":                                  dict(mean_m=None,          sd_m=None,           mean_f=0.184375,        sd_f=0.05332763641),  # M n=0, F n=2
    "cmrj::velocity peak power":                                  dict(mean_m=None,          sd_m=None,           mean_f=1.840112522,     sd_f=0.05048159144),  # M n=0, F n=2
    "dj::contact time":                                           dict(mean_m=None,          sd_m=None,           mean_f=0.492447,        sd_f=0.1804647816),  # M n=0, F n=5
    "dj::flight threshold":                                       dict(mean_m=None,          sd_m=None,           mean_f=3.616333333,     sd_f=0.3790945902),  # M n=0, F n=5
    "dj::flight time":                                            dict(mean_m=None,          sd_m=None,           mean_f=0.3858511667,    sd_f=0.03478029051),  # M n=0, F n=5
    "dj::initiation threshold":                                   dict(mean_m=None,          sd_m=None,           mean_f=10.0,            sd_f=0.0),  # M n=0, F n=5
    "dj::jump height ft":                                         dict(mean_m=None,          sd_m=None,           mean_f=18.38935,        sd_f=3.300743096),  # M n=0, F n=5
    "dj::jump start time":                                        dict(mean_m=None,          sd_m=None,           mean_f=-0.00506965,     sd_f=0.001001158767),  # M n=0, F n=5
    "dj::jump threshold time":                                    dict(mean_m=None,          sd_m=None,           mean_f=0.49493035,      sd_f=0.001001158767),  # M n=0, F n=5
    "dj::landing peak force time":                                dict(mean_m=None,          sd_m=None,           mean_f=1.46059135,      sd_f=0.1418753962),  # M n=0, F n=5
    "dj::landing rfd 0-20ms":                                     dict(mean_m=None,          sd_m=None,           mean_f=26491.43083,     sd_f=3877.954435),  # M n=0, F n=5
    "dj::landing rfd 0-20ms sym. index":                          dict(mean_m=None,          sd_m=None,           mean_f=15.63631667,     sd_f=43.7860939),  # M n=0, F n=5
    "dj::landing rfd 0-40ms":                                     dict(mean_m=None,          sd_m=None,           mean_f=23096.37867,     sd_f=4681.593669),  # M n=0, F n=5
    "dj::landing rfd 0-40ms sym. index":                          dict(mean_m=None,          sd_m=None,           mean_f=-1.5859,         sd_f=29.59948834),  # M n=0, F n=5
    "dj::landing rfd 0-60ms":                                     dict(mean_m=None,          sd_m=None,           mean_f=23504.04283,     sd_f=5360.608382),  # M n=0, F n=5
    "dj::landing rfd 0-60ms sym. index":                          dict(mean_m=None,          sd_m=None,           mean_f=-9.514566667,    sd_f=22.62569296),  # M n=0, F n=5
    "dj::landing rfd 0-80ms":                                     dict(mean_m=None,          sd_m=None,           mean_f=18600.7575,      sd_f=7021.892624),  # M n=0, F n=5
    "dj::landing rfd 0-80ms sym. index":                          dict(mean_m=None,          sd_m=None,           mean_f=-6.621733333,    sd_f=23.26235617),  # M n=0, F n=5
    "dj::landing time":                                           dict(mean_m=None,          sd_m=None,           mean_f=1.37574685,      sd_f=0.1493417895),  # M n=0, F n=5
    "dj::left landing rfd 0-20ms":                                dict(mean_m=None,          sd_m=None,           mean_f=14697.06733,     sd_f=5755.944092),  # M n=0, F n=5
    "dj::left landing rfd 0-40ms":                                dict(mean_m=None,          sd_m=None,           mean_f=11668.52367,     sd_f=4835.069431),  # M n=0, F n=5
    "dj::left landing rfd 0-60ms":                                dict(mean_m=None,          sd_m=None,           mean_f=10379.7255,      sd_f=3261.815377),  # M n=0, F n=5
    "dj::left landing rfd 0-80ms":                                dict(mean_m=None,          sd_m=None,           mean_f=8950.404167,     sd_f=4437.376056),  # M n=0, F n=5
    "dj::left peak landing force":                                dict(mean_m=None,          sd_m=None,           mean_f=1037.088833,     sd_f=395.7337959),  # M n=0, F n=5
    "dj::left time to peak landing force":                        dict(mean_m=None,          sd_m=None,           mean_f=0.07718783333,   sd_f=0.006893734212),  # M n=0, F n=5
    "dj::peak force time":                                        dict(mean_m=None,          sd_m=None,           mean_f=0.8099991833,    sd_f=0.1942274497),  # M n=0, F n=5
    "dj::peak landing force":                                     dict(mean_m=None,          sd_m=None,           mean_f=2023.346667,     sd_f=487.9441822),  # M n=0, F n=5
    "dj::peak landing force sym. index":                          dict(mean_m=None,          sd_m=None,           mean_f=-7.465183333,    sd_f=19.95757423),  # M n=0, F n=5
    "dj::right landing rfd 0-20ms":                               dict(mean_m=None,          sd_m=None,           mean_f=11794.364,       sd_f=6333.061822),  # M n=0, F n=5
    "dj::right landing rfd 0-40ms":                               dict(mean_m=None,          sd_m=None,           mean_f=11427.854,       sd_f=2529.792172),  # M n=0, F n=5
    "dj::right landing rfd 0-60ms":                               dict(mean_m=None,          sd_m=None,           mean_f=13124.31733,     sd_f=4264.595737),  # M n=0, F n=5
    "dj::right landing rfd 0-80ms":                               dict(mean_m=None,          sd_m=None,           mean_f=9650.353,        sd_f=3280.045945),  # M n=0, F n=5
    "dj::right peak landing force":                               dict(mean_m=None,          sd_m=None,           mean_f=1198.810333,     sd_f=225.8852822),  # M n=0, F n=5
    "dj::right time to peak landing force":                       dict(mean_m=None,          sd_m=None,           mean_f=0.09826466667,   sd_f=0.01540453421),  # M n=0, F n=5
    "dj::rsi":                                                    dict(mean_m=None,          sd_m=None,           mean_f=0.9402826667,    sd_f=0.5172975235),  # M n=0, F n=5
    "dj::rsi exponential":                                        dict(mean_m=None,          sd_m=None,           mean_f=0.3753955,       sd_f=0.2410939153),  # M n=0, F n=5
    "dj::rsi modified":                                           dict(mean_m=None,          sd_m=None,           mean_f=0.4601715,       sd_f=0.2955394924),  # M n=0, F n=5
    "dj::takeoff time":                                           dict(mean_m=None,          sd_m=None,           mean_f=0.9898956833,    sd_f=0.180610468),  # M n=0, F n=5
    "dj::time to peak landing force":                             dict(mean_m=None,          sd_m=None,           mean_f=0.08484416667,   sd_f=0.009186407569),  # M n=0, F n=5
    "dj::time to peak landing force sym. index":                  dict(mean_m=None,          sd_m=None,           mean_f=-9.773433333,    sd_f=7.486294946),  # M n=0, F n=5
    "dj::time to takeoff":                                        dict(mean_m=None,          sd_m=None,           mean_f=0.994967,        sd_f=0.1807839374),  # M n=0, F n=5
    "imtp::body mass":                                            dict(mean_m=None,          sd_m=None,           mean_f=68.50641672,     sd_f=18.41371651),  # M n=0, F n=2
    "imtp::end of rise force":                                    dict(mean_m=None,          sd_m=None,           mean_f=1124.577754,     sd_f=332.6720504),  # M n=0, F n=2
    "imtp::end of rise force net":                                dict(mean_m=None,          sd_m=None,           mean_f=452.7593028,     sd_f=152.0951773),  # M n=0, F n=2
    "imtp::end of rise force relative":                           dict(mean_m=None,          sd_m=None,           mean_f=166.7621988,     sd_f=4.69443588),  # M n=0, F n=2
    "imtp::end of rise force relative net":                       dict(mean_m=None,          sd_m=None,           mean_f=66.76219877,     sd_f=4.69443588),  # M n=0, F n=2
    "imtp::force 100ms":                                          dict(mean_m=None,          sd_m=None,           mean_f=916.67283,       sd_f=202.1954466),  # M n=0, F n=2
    "imtp::force 100ms left":                                     dict(mean_m=None,          sd_m=None,           mean_f=459.70251,       sd_f=111.3423902),  # M n=0, F n=2
    "imtp::force 100ms left net":                                 dict(mean_m=None,          sd_m=None,           mean_f=123.7932843,     sd_f=21.05395366),  # M n=0, F n=2
    "imtp::force 100ms left relative":                            dict(mean_m=None,          sd_m=None,           mean_f=68.68021927,     sd_f=1.887147061),  # M n=0, F n=2
    "imtp::force 100ms left relative net":                        dict(mean_m=None,          sd_m=None,           mean_f=18.68021927,     sd_f=1.887147061),  # M n=0, F n=2
    "imtp::force 100ms net":                                      dict(mean_m=None,          sd_m=None,           mean_f=244.8543785,     sd_f=21.61857362),  # M n=0, F n=2
    "imtp::force 100ms net si":                                   dict(mean_m=None,          sd_m=None,           mean_f=-7.074871833,    sd_f=0.8791187645),  # M n=0, F n=2
    "imtp::force 100ms relative":                                 dict(mean_m=None,          sd_m=None,           mean_f=137.3637519,     sd_f=6.82501665),  # M n=0, F n=2
    "imtp::force 100ms relative net":                             dict(mean_m=None,          sd_m=None,           mean_f=37.36375188,     sd_f=6.82501665),  # M n=0, F n=2
    "imtp::force 100ms relative net si":                          dict(mean_m=None,          sd_m=None,           mean_f=-7.074871833,    sd_f=0.8791187645),  # M n=0, F n=2
    "imtp::force 100ms relative si":                              dict(mean_m=None,          sd_m=None,           mean_f=0.8704648291,    sd_f=3.227151218),  # M n=0, F n=2
    "imtp::force 100ms right":                                    dict(mean_m=None,          sd_m=None,           mean_f=456.97032,       sd_f=90.85305647),  # M n=0, F n=2
    "imtp::force 100ms right net":                                dict(mean_m=None,          sd_m=None,           mean_f=121.0610943,     sd_f=0.5646199612),  # M n=0, F n=2
    "imtp::force 100ms right relative":                           dict(mean_m=None,          sd_m=None,           mean_f=68.68353262,     sd_f=4.937869588),  # M n=0, F n=2
    "imtp::force 100ms right relative net":                       dict(mean_m=None,          sd_m=None,           mean_f=18.68353262,     sd_f=4.937869588),  # M n=0, F n=2
    "imtp::force 100ms si":                                       dict(mean_m=None,          sd_m=None,           mean_f=0.8704648291,    sd_f=3.227151218),  # M n=0, F n=2
    "imtp::force 150ms":                                          dict(mean_m=None,          sd_m=None,           mean_f=989.3849888,     sd_f=220.9992995),  # M n=0, F n=2
    "imtp::force 150ms left":                                     dict(mean_m=None,          sd_m=None,           mean_f=487.620765,      sd_f=105.3549758),  # M n=0, F n=2
    "imtp::force 150ms left net":                                 dict(mean_m=None,          sd_m=None,           mean_f=151.7115392,     sd_f=15.06653925),  # M n=0, F n=2
    "imtp::force 150ms left relative":                            dict(mean_m=None,          sd_m=None,           mean_f=73.11585031,     sd_f=3.970617411),  # M n=0, F n=2
    "imtp::force 150ms left relative net":                        dict(mean_m=None,          sd_m=None,           mean_f=23.11585031,     sd_f=3.970617411),  # M n=0, F n=2
    "imtp::force 150ms net":                                      dict(mean_m=None,          sd_m=None,           mean_f=317.5665372,     sd_f=40.42242644),  # M n=0, F n=2
    "imtp::force 150ms net si":                                   dict(mean_m=None,          sd_m=None,           mean_f=-5.760773101,    sd_f=1.24200092),  # M n=0, F n=2
    "imtp::force 150ms relative":                                 dict(mean_m=None,          sd_m=None,           mean_f=148.2023023,     sd_f=6.939342577),  # M n=0, F n=2
    "imtp::force 150ms relative net":                             dict(mean_m=None,          sd_m=None,           mean_f=48.20230234,     sd_f=6.939342577),  # M n=0, F n=2
    "imtp::force 150ms relative net si":                          dict(mean_m=None,          sd_m=None,           mean_f=-5.760773101,    sd_f=1.24200092),  # M n=0, F n=2
    "imtp::force 150ms relative si":                              dict(mean_m=None,          sd_m=None,           mean_f=-1.310527691,    sd_f=0.6017573244),  # M n=0, F n=2
    "imtp::force 150ms right":                                    dict(mean_m=None,          sd_m=None,           mean_f=501.7642238,     sd_f=115.6443237),  # M n=0, F n=2
    "imtp::force 150ms right net":                                dict(mean_m=None,          sd_m=None,           mean_f=165.854998,      sd_f=25.35588719),  # M n=0, F n=2
    "imtp::force 150ms right relative":                           dict(mean_m=None,          sd_m=None,           mean_f=75.08645203,     sd_f=2.968725165),  # M n=0, F n=2
    "imtp::force 150ms right relative net":                       dict(mean_m=None,          sd_m=None,           mean_f=25.08645203,     sd_f=2.968725165),  # M n=0, F n=2
    "imtp::force 150ms si":                                       dict(mean_m=None,          sd_m=None,           mean_f=-1.310527691,    sd_f=0.6017573244),  # M n=0, F n=2
    "imtp::force 200ms":                                          dict(mean_m=None,          sd_m=None,           mean_f=1036.639578,     sd_f=215.919648),  # M n=0, F n=2
    "imtp::force 200ms left":                                     dict(mean_m=None,          sd_m=None,           mean_f=497.5611116,     sd_f=97.59815016),  # M n=0, F n=2
    "imtp::force 200ms left net":                                 dict(mean_m=None,          sd_m=None,           mean_f=161.6518859,     sd_f=7.309713646),  # M n=0, F n=2
    "imtp::force 200ms left relative":                            dict(mean_m=None,          sd_m=None,           mean_f=74.81190753,     sd_f=5.581099034),  # M n=0, F n=2
    "imtp::force 200ms left relative net":                        dict(mean_m=None,          sd_m=None,           mean_f=24.81190753,     sd_f=5.581099034),  # M n=0, F n=2
    "imtp::force 200ms net":                                      dict(mean_m=None,          sd_m=None,           mean_f=364.8211268,     sd_f=35.34277493),  # M n=0, F n=2
    "imtp::force 200ms net si":                                   dict(mean_m=None,          sd_m=None,           mean_f=-11.00912801,    sd_f=4.019278352),  # M n=0, F n=2
    "imtp::force 200ms relative":                                 dict(mean_m=None,          sd_m=None,           mean_f=155.6051694,     sd_f=9.685250699),  # M n=0, F n=2
    "imtp::force 200ms relative net":                             dict(mean_m=None,          sd_m=None,           mean_f=55.60516943,     sd_f=9.685250699),  # M n=0, F n=2
    "imtp::force 200ms relative net si":                          dict(mean_m=None,          sd_m=None,           mean_f=-11.00912801,    sd_f=4.019278352),  # M n=0, F n=2
    "imtp::force 200ms relative si":                              dict(mean_m=None,          sd_m=None,           mean_f=-4.058068126,    sd_f=1.542216228),  # M n=0, F n=2
    "imtp::force 200ms right":                                    dict(mean_m=None,          sd_m=None,           mean_f=539.0784667,     sd_f=118.3214978),  # M n=0, F n=2
    "imtp::force 200ms right net":                                dict(mean_m=None,          sd_m=None,           mean_f=203.1692409,     sd_f=28.03306128),  # M n=0, F n=2
    "imtp::force 200ms right relative":                           dict(mean_m=None,          sd_m=None,           mean_f=80.79326191,     sd_f=4.104151666),  # M n=0, F n=2
    "imtp::force 200ms right relative net":                       dict(mean_m=None,          sd_m=None,           mean_f=30.79326191,     sd_f=4.104151666),  # M n=0, F n=2
    "imtp::force 200ms si":                                       dict(mean_m=None,          sd_m=None,           mean_f=-4.058068126,    sd_f=1.542216228),  # M n=0, F n=2
    "imtp::force 250ms":                                          dict(mean_m=None,          sd_m=None,           mean_f=1095.386461,     sd_f=247.4227157),  # M n=0, F n=2
    "imtp::force 250ms left":                                     dict(mean_m=None,          sd_m=None,           mean_f=533.1834887,     sd_f=112.7246487),  # M n=0, F n=2
    "imtp::force 250ms left net":                                 dict(mean_m=None,          sd_m=None,           mean_f=197.2742629,     sd_f=22.43621223),  # M n=0, F n=2
    "imtp::force 250ms left relative":                            dict(mean_m=None,          sd_m=None,           mean_f=79.99906923,     sd_f=4.723771557),  # M n=0, F n=2
    "imtp::force 250ms left relative net":                        dict(mean_m=None,          sd_m=None,           mean_f=29.99906923,     sd_f=4.723771557),  # M n=0, F n=2
    "imtp::force 250ms net":                                      dict(mean_m=None,          sd_m=None,           mean_f=423.5680091,     sd_f=66.84584267),  # M n=0, F n=2
    "imtp::force 250ms net si":                                   dict(mean_m=None,          sd_m=None,           mean_f=-4.924394668,    sd_f=2.486763333),  # M n=0, F n=2
    "imtp::force 250ms relative":                                 dict(mean_m=None,          sd_m=None,           mean_f=164.0235243,     sd_f=7.258781808),  # M n=0, F n=2
    "imtp::force 250ms relative net":                             dict(mean_m=None,          sd_m=None,           mean_f=64.02352432,     sd_f=7.258781808),  # M n=0, F n=2
    "imtp::force 250ms relative net si":                          dict(mean_m=None,          sd_m=None,           mean_f=-4.924394668,    sd_f=2.486763333),  # M n=0, F n=2
    "imtp::force 250ms relative si":                              dict(mean_m=None,          sd_m=None,           mean_f=-2.950833751,    sd_f=2.006302099),  # M n=0, F n=2
    "imtp::force 250ms right":                                    dict(mean_m=None,          sd_m=None,           mean_f=562.2029719,     sd_f=134.698067),  # M n=0, F n=2
    "imtp::force 250ms right net":                                dict(mean_m=None,          sd_m=None,           mean_f=226.2937462,     sd_f=44.40963044),  # M n=0, F n=2
    "imtp::force 250ms right relative":                           dict(mean_m=None,          sd_m=None,           mean_f=84.02445508,     sd_f=2.53501025),  # M n=0, F n=2
    "imtp::force 250ms right relative net":                       dict(mean_m=None,          sd_m=None,           mean_f=34.02445508,     sd_f=2.53501025),  # M n=0, F n=2
    "imtp::force 250ms si":                                       dict(mean_m=None,          sd_m=None,           mean_f=-2.950833751,    sd_f=2.006302099),  # M n=0, F n=2
    "imtp::force 50ms":                                           dict(mean_m=None,          sd_m=None,           mean_f=832.6060216,     sd_f=204.8586926),  # M n=0, F n=2
    "imtp::force 50ms left":                                      dict(mean_m=None,          sd_m=None,           mean_f=423.357861,      sd_f=122.2685019),  # M n=0, F n=2
    "imtp::force 50ms left net":                                  dict(mean_m=None,          sd_m=None,           mean_f=87.44863523,     sd_f=31.98006543),  # M n=0, F n=2
    "imtp::force 50ms left relative":                             dict(mean_m=None,          sd_m=None,           mean_f=62.84081616,     sd_f=1.308764462),  # M n=0, F n=2
    "imtp::force 50ms left relative net":                         dict(mean_m=None,          sd_m=None,           mean_f=12.84081616,     sd_f=1.308764462),  # M n=0, F n=2
    "imtp::force 50ms net":                                       dict(mean_m=None,          sd_m=None,           mean_f=160.7875701,     sd_f=24.2818196),  # M n=0, F n=2
    "imtp::force 50ms net si":                                    dict(mean_m=None,          sd_m=None,           mean_f=-13.33369762,    sd_f=0.6262642269),  # M n=0, F n=2
    "imtp::force 50ms relative":                                  dict(mean_m=None,          sd_m=None,           mean_f=124.3261896,     sd_f=2.924250261),  # M n=0, F n=2
    "imtp::force 50ms relative net":                              dict(mean_m=None,          sd_m=None,           mean_f=24.32618955,     sd_f=2.924250261),  # M n=0, F n=2
    "imtp::force 50ms relative net si":                           dict(mean_m=None,          sd_m=None,           mean_f=-13.33369762,    sd_f=0.6262642269),  # M n=0, F n=2
    "imtp::force 50ms relative si":                               dict(mean_m=None,          sd_m=None,           mean_f=2.091110096,     sd_f=5.331149496),  # M n=0, F n=2
    "imtp::force 50ms right":                                     dict(mean_m=None,          sd_m=None,           mean_f=409.2481606,     sd_f=82.59019068),  # M n=0, F n=2
    "imtp::force 50ms right net":                                 dict(mean_m=None,          sd_m=None,           mean_f=73.33893489,     sd_f=7.698245827),  # M n=0, F n=2
    "imtp::force 50ms right relative":                            dict(mean_m=None,          sd_m=None,           mean_f=61.4853734,      sd_f=4.233014722),  # M n=0, F n=2
    "imtp::force 50ms right relative net":                        dict(mean_m=None,          sd_m=None,           mean_f=11.4853734,      sd_f=4.233014722),  # M n=0, F n=2
    "imtp::force 50ms si":                                        dict(mean_m=None,          sd_m=None,           mean_f=2.091110096,     sd_f=5.331149496),  # M n=0, F n=2
    "imtp::force at max rfd":                                     dict(mean_m=None,          sd_m=None,           mean_f=1071.08509,      sd_f=406.0466508),  # M n=0, F n=2
    "imtp::force at max rfd left":                                dict(mean_m=None,          sd_m=None,           mean_f=559.2387505,     sd_f=251.2010304),  # M n=0, F n=2
    "imtp::force at max rfd left net":                            dict(mean_m=None,          sd_m=None,           mean_f=223.3295247,     sd_f=160.9125939),  # M n=0, F n=2
    "imtp::force at max rfd left relative":                       dict(mean_m=None,          sd_m=None,           mean_f=81.14876473,     sd_f=15.57937688),  # M n=0, F n=2
    "imtp::force at max rfd left relative net":                   dict(mean_m=None,          sd_m=None,           mean_f=31.14876473,     sd_f=15.57937688),  # M n=0, F n=2
    "imtp::force at max rfd net":                                 dict(mean_m=None,          sd_m=None,           mean_f=399.2666382,     sd_f=225.4697777),  # M n=0, F n=2
    "imtp::force at max rfd net si":                              dict(mean_m=None,          sd_m=None,           mean_f=-3.877230184,    sd_f=8.665912563),  # M n=0, F n=2
    "imtp::force at max rfd relative":                            dict(mean_m=None,          sd_m=None,           mean_f=156.9785868,     sd_f=18.24594534),  # M n=0, F n=2
    "imtp::force at max rfd relative net":                        dict(mean_m=None,          sd_m=None,           mean_f=56.97858678,     sd_f=18.24594534),  # M n=0, F n=2
    "imtp::force at max rfd relative net si":                     dict(mean_m=None,          sd_m=None,           mean_f=-3.877230184,    sd_f=8.665912563),  # M n=0, F n=2
    "imtp::force at max rfd relative si":                         dict(mean_m=None,          sd_m=None,           mean_f=5.230449452,     sd_f=11.09383652),  # M n=0, F n=2
    "imtp::force at max rfd right":                               dict(mean_m=None,          sd_m=None,           mean_f=511.8463392,     sd_f=154.8456204),  # M n=0, F n=2
    "imtp::force at max rfd right net":                           dict(mean_m=None,          sd_m=None,           mean_f=175.9371135,     sd_f=64.55718387),  # M n=0, F n=2
    "imtp::force at max rfd right relative":                      dict(mean_m=None,          sd_m=None,           mean_f=75.82982205,     sd_f=2.666568456),  # M n=0, F n=2
    "imtp::force at max rfd right relative net":                  dict(mean_m=None,          sd_m=None,           mean_f=25.82982205,     sd_f=2.666568456),  # M n=0, F n=2
    "imtp::force at max rfd si":                                  dict(mean_m=None,          sd_m=None,           mean_f=5.230449452,     sd_f=11.09383652),  # M n=0, F n=2
    "imtp::impulse 100ms":                                        dict(mean_m=None,          sd_m=None,           mean_f=83.04253855,     sd_f=20.95551359),  # M n=0, F n=2
    "imtp::impulse 150ms":                                        dict(mean_m=None,          sd_m=None,           mean_f=130.8089622,     sd_f=31.64994418),  # M n=0, F n=2
    "imtp::impulse 200ms":                                        dict(mean_m=None,          sd_m=None,           mean_f=181.2969695,     sd_f=42.49050005),  # M n=0, F n=2
    "imtp::impulse 250ms":                                        dict(mean_m=None,          sd_m=None,           mean_f=234.6282806,     sd_f=53.84999895),  # M n=0, F n=2
    "imtp::impulse 50ms":                                         dict(mean_m=None,          sd_m=None,           mean_f=39.49016017,     sd_f=10.93490149),  # M n=0, F n=2
    "imtp::impulse at max rfd":                                   dict(mean_m=None,          sd_m=None,           mean_f=1034.512611,     sd_f=1269.359283),  # M n=0, F n=2
    "imtp::max rfd":                                              dict(mean_m=None,          sd_m=None,           mean_f=4890.702907,     sd_f=2611.22497),  # M n=0, F n=2
    "imtp::max rfd left":                                         dict(mean_m=None,          sd_m=None,           mean_f=2886.691759,     sd_f=1564.632581),  # M n=0, F n=2
    "imtp::max rfd right":                                        dict(mean_m=None,          sd_m=None,           mean_f=3177.625778,     sd_f=2445.421136),  # M n=0, F n=2
    "imtp::max rfd si":                                           dict(mean_m=None,          sd_m=None,           mean_f=1.75572933,      sd_f=11.0336956),  # M n=0, F n=2
    "imtp::onset force":                                          dict(mean_m=None,          sd_m=None,           mean_f=774.0791978,     sd_f=215.042041),  # M n=0, F n=2
    "imtp::onset force net":                                      dict(mean_m=None,          sd_m=None,           mean_f=102.2607463,     sd_f=34.46516799),  # M n=0, F n=2
    "imtp::onset force relative":                                 dict(mean_m=None,          sd_m=None,           mean_f=115.0766479,     sd_f=1.07770614),  # M n=0, F n=2
    "imtp::onset force relative net":                             dict(mean_m=None,          sd_m=None,           mean_f=15.07664788,     sd_f=1.07770614),  # M n=0, F n=2
    "imtp::onset time":                                           dict(mean_m=None,          sd_m=None,           mean_f=0.8217013889,    sd_f=0.0812681752),  # M n=0, F n=2
    "imtp::peak force left":                                      dict(mean_m=None,          sd_m=None,           mean_f=732.0187038,     sd_f=242.9431581),  # M n=0, F n=2
    "imtp::peak force left net":                                  dict(mean_m=None,          sd_m=None,           mean_f=396.1094781,     sd_f=152.6547216),  # M n=0, F n=2
    "imtp::peak force left relative":                             dict(mean_m=None,          sd_m=None,           mean_f=108.0022535,     sd_f=7.132293816),  # M n=0, F n=2
    "imtp::peak force left relative net":                         dict(mean_m=None,          sd_m=None,           mean_f=58.00225353,     sd_f=7.132293816),  # M n=0, F n=2
    "imtp::peak force net":                                       dict(mean_m=None,          sd_m=None,           mean_f=765.1847478,     sd_f=275.9435694),  # M n=0, F n=2
    "imtp::peak force net si":                                    dict(mean_m=None,          sd_m=None,           mean_f=3.144428427,     sd_f=3.064260944),  # M n=0, F n=2
    "imtp::peak force relative":                                  dict(mean_m=None,          sd_m=None,           mean_f=212.4391285,     sd_f=10.85181671),  # M n=0, F n=2
    "imtp::peak force relative net":                              dict(mean_m=None,          sd_m=None,           mean_f=112.4391285,     sd_f=10.85181671),  # M n=0, F n=2
    "imtp::peak force relative net si":                           dict(mean_m=None,          sd_m=None,           mean_f=3.144428427,     sd_f=3.064260944),  # M n=0, F n=2
    "imtp::peak force relative si":                               dict(mean_m=None,          sd_m=None,           mean_f=1.666778461,     sd_f=1.622399396),  # M n=0, F n=2
    "imtp::peak force right":                                     dict(mean_m=None,          sd_m=None,           mean_f=704.9844955,     sd_f=213.5772843),  # M n=0, F n=2
    "imtp::peak force right net":                                 dict(mean_m=None,          sd_m=None,           mean_f=369.0752698,     sd_f=123.2888478),  # M n=0, F n=2
    "imtp::peak force right relative":                            dict(mean_m=None,          sd_m=None,           mean_f=104.436875,      sd_f=3.719522897),  # M n=0, F n=2
    "imtp::peak force right relative net":                        dict(mean_m=None,          sd_m=None,           mean_f=54.436875,       sd_f=3.719522897),  # M n=0, F n=2
    "imtp::peak force si":                                        dict(mean_m=None,          sd_m=None,           mean_f=1.666778461,     sd_f=1.622399396),  # M n=0, F n=2
    "imtp::rfd 100ms":                                            dict(mean_m=None,          sd_m=None,           mean_f=1425.936322,     sd_f=128.4659437),  # M n=0, F n=2
    "imtp::rfd 100ms left":                                       dict(mean_m=None,          sd_m=None,           mean_f=478.6492213,     sd_f=403.4231634),  # M n=0, F n=2
    "imtp::rfd 100ms right":                                      dict(mean_m=None,          sd_m=None,           mean_f=947.2871006,     sd_f=274.9572197),  # M n=0, F n=2
    "imtp::rfd 100ms si":                                         dict(mean_m=None,          sd_m=None,           mean_f=93.79859946,     sd_f=169.6571579),  # M n=0, F n=2
    "imtp::rfd 150ms":                                            dict(mean_m=None,          sd_m=None,           mean_f=1435.371939,     sd_f=39.71505631),  # M n=0, F n=2
    "imtp::rfd 150ms left":                                       dict(mean_m=None,          sd_m=None,           mean_f=505.2211808,     sd_f=308.8648717),  # M n=0, F n=2
    "imtp::rfd 150ms right":                                      dict(mean_m=None,          sd_m=None,           mean_f=930.1507587,     sd_f=348.579928),  # M n=0, F n=2
    "imtp::rfd 150ms si":                                         dict(mean_m=None,          sd_m=None,           mean_f=495.3503941,     sd_f=721.7712849),  # M n=0, F n=2
    "imtp::rfd 200ms":                                            dict(mean_m=None,          sd_m=None,           mean_f=1312.801903,     sd_f=4.388034668),  # M n=0, F n=2
    "imtp::rfd 200ms left":                                       dict(mean_m=None,          sd_m=None,           mean_f=428.6176189,     sd_f=270.4327818),  # M n=0, F n=2
    "imtp::rfd 200ms right":                                      dict(mean_m=None,          sd_m=None,           mean_f=884.1842837,     sd_f=274.8208165),  # M n=0, F n=2
    "imtp::rfd 200ms si":                                         dict(mean_m=None,          sd_m=None,           mean_f=1107.200325,     sd_f=1596.544946),  # M n=0, F n=2
    "imtp::rfd 250ms":                                            dict(mean_m=None,          sd_m=None,           mean_f=1285.229051,     sd_f=129.5226987),  # M n=0, F n=2
    "imtp::rfd 250ms left":                                       dict(mean_m=None,          sd_m=None,           mean_f=485.3836032,     sd_f=155.8402311),  # M n=0, F n=2
    "imtp::rfd 250ms right":                                      dict(mean_m=None,          sd_m=None,           mean_f=799.8454478,     sd_f=285.3629298),  # M n=0, F n=2
    "imtp::rfd 250ms si":                                         dict(mean_m=None,          sd_m=None,           mean_f=-400.5394956,    sd_f=548.8353899),  # M n=0, F n=2
    "imtp::rfd 50ms":                                             dict(mean_m=None,          sd_m=None,           mean_f=1170.536476,     sd_f=203.6669679),  # M n=0, F n=2
    "imtp::rfd 50ms left":                                        dict(mean_m=None,          sd_m=None,           mean_f=230.4054623,     sd_f=588.3240916),  # M n=0, F n=2
    "imtp::rfd 50ms right":                                       dict(mean_m=None,          sd_m=None,           mean_f=940.1310136,     sd_f=384.6571237),  # M n=0, F n=2
    "imtp::rfd 50ms si":                                          dict(mean_m=None,          sd_m=None,           mean_f=-443.0035877,    sd_f=595.0290178),  # M n=0, F n=2
    "imtp::rfd impulse":                                          dict(mean_m=None,          sd_m=None,           mean_f=1070.128969,     sd_f=1219.793413),  # M n=0, F n=2
    "imtp::steadiness rsme force":                                dict(mean_m=None,          sd_m=None,           mean_f=170.3985365,     sd_f=122.3414751),  # M n=0, F n=2
    "imtp::steadiness rsme rfd":                                  dict(mean_m=None,          sd_m=None,           mean_f=1371.188091,     sd_f=915.3075407),  # M n=0, F n=2
    "imtp::system weight":                                        dict(mean_m=None,          sd_m=None,           mean_f=671.8184515,     sd_f=180.576873),  # M n=0, F n=2
    "imtp::time to force end of rise":                            dict(mean_m=None,          sd_m=None,           mean_f=0.5569878472,    sd_f=0.1575645058),  # M n=0, F n=2
    "imtp::time to peak force":                                   dict(mean_m=None,          sd_m=None,           mean_f=2.118185764,     sd_f=0.6375623382),  # M n=0, F n=2
    "imtp::time to peak rfd":                                     dict(mean_m=None,          sd_m=None,           mean_f=0.7021267361,    sd_f=0.6972244729),  # M n=0, F n=2
    "sj::avg landing rfd":                                        dict(mean_m=None,          sd_m=None,           mean_f=23257.01573,     sd_f=14363.9305),  # M n=0, F n=10
    "sj::avg landing rfd sym. index":                             dict(mean_m=None,          sd_m=None,           mean_f=-13.90410884,    sd_f=27.65077247),  # M n=0, F n=10
    "sj::avg propulsive force sym. index":                        dict(mean_m=None,          sd_m=None,           mean_f=1.316526312,     sd_f=2.97018552),  # M n=0, F n=2
    "sj::avg propulsive power sym. index":                        dict(mean_m=None,          sd_m=None,           mean_f=0.1633876971,    sd_f=1.06862291),  # M n=0, F n=2
    "sj::avg. propulsive force":                                  dict(mean_m=None,          sd_m=None,           mean_f=880.9225865,     sd_f=152.6730765),  # M n=0, F n=10
    "sj::avg. propulsive velocity":                               dict(mean_m=None,          sd_m=None,           mean_f=0.8790215309,    sd_f=0.1470238419),  # M n=0, F n=10
    "sj::avg. rfd":                                               dict(mean_m=None,          sd_m=None,           mean_f=2353.667539,     sd_f=1386.440317),  # M n=0, F n=10
    "sj::avg. rfd sym. index":                                    dict(mean_m=None,          sd_m=None,           mean_f=-0.661387038,    sd_f=7.974472547),  # M n=0, F n=10
    "sj::body mass":                                              dict(mean_m=None,          sd_m=None,           mean_f=61.6570192,      sd_f=9.590835651),  # M n=0, F n=10
    "sj::body weight":                                            dict(mean_m=None,          sd_m=None,           mean_f=604.6489634,     sd_f=94.05387599),  # M n=0, F n=10
    "sj::body weight sd":                                         dict(mean_m=None,          sd_m=None,           mean_f=7.004479405,     sd_f=0.02745076602),  # M n=0, F n=10
    "sj::contact time":                                           dict(mean_m=None,          sd_m=None,           mean_f=0.4226822444,    sd_f=0.08499982953),  # M n=0, F n=10
    "sj::flight threshold":                                       dict(mean_m=None,          sd_m=None,           mean_f=4.124245813,     sd_f=1.180763596),  # M n=0, F n=10
    "sj::flight time":                                            dict(mean_m=None,          sd_m=None,           mean_f=0.3670655722,    sd_f=0.04147654492),  # M n=0, F n=10
    "sj::force peak power":                                       dict(mean_m=None,          sd_m=None,           mean_f=1144.386078,     sd_f=191.0943733),  # M n=0, F n=10
    "sj::initiation threshold":                                   dict(mean_m=None,          sd_m=None,           mean_f=624.6489634,     sd_f=94.05387599),  # M n=0, F n=10
    "sj::jump height ni":                                         dict(mean_m=None,          sd_m=None,           mean_f=16.81155864,     sd_f=4.537715035),  # M n=0, F n=10
    "sj::jump momentum":                                          dict(mean_m=None,          sd_m=None,           mean_f=111.1393971,     sd_f=24.34494322),  # M n=0, F n=10
    "sj::jump start time":                                        dict(mean_m=None,          sd_m=None,           mean_f=0.5849096667,    sd_f=0.09393469155),  # M n=0, F n=10
    "sj::jump threshold time":                                    dict(mean_m=None,          sd_m=None,           mean_f=0.5849096667,    sd_f=0.09393469155),  # M n=0, F n=10
    "sj::landing peak force time":                                dict(mean_m=None,          sd_m=None,           mean_f=1.451385342,     sd_f=0.149543027),  # M n=0, F n=10
    "sj::landing rfd 0-20ms":                                     dict(mean_m=None,          sd_m=None,           mean_f=51933.67368,     sd_f=22205.17808),  # M n=0, F n=2
    "sj::landing rfd 0-20ms sym. index":                          dict(mean_m=None,          sd_m=None,           mean_f=-1.222824309,    sd_f=11.45799795),  # M n=0, F n=2
    "sj::landing rfd 0-40ms":                                     dict(mean_m=None,          sd_m=None,           mean_f=38297.02821,     sd_f=25472.27639),  # M n=0, F n=2
    "sj::landing rfd 0-40ms sym. index":                          dict(mean_m=None,          sd_m=None,           mean_f=-1.144306991,    sd_f=12.8102625),  # M n=0, F n=2
    "sj::landing rfd 0-60ms":                                     dict(mean_m=None,          sd_m=None,           mean_f=26480.74393,     sd_f=12314.83408),  # M n=0, F n=2
    "sj::landing rfd 0-60ms sym. index":                          dict(mean_m=None,          sd_m=None,           mean_f=2.795205673,     sd_f=7.468879681),  # M n=0, F n=2
    "sj::landing rfd 0-80ms":                                     dict(mean_m=None,          sd_m=None,           mean_f=17391.96286,     sd_f=2626.929903),  # M n=0, F n=2
    "sj::landing rfd 0-80ms sym. index":                          dict(mean_m=None,          sd_m=None,           mean_f=-3.73606799,     sd_f=13.76551237),  # M n=0, F n=2
    "sj::landing time":                                           dict(mean_m=None,          sd_m=None,           mean_f=1.37465795,      sd_f=0.1537197903),  # M n=0, F n=10
    "sj::left avg landing rfd":                                   dict(mean_m=None,          sd_m=None,           mean_f=11383.12041,     sd_f=8000.771908),  # M n=0, F n=10
    "sj::left avg propulsive force":                              dict(mean_m=None,          sd_m=None,           mean_f=482.7275617,     sd_f=131.4789062),  # M n=0, F n=2
    "sj::left avg propulsive power":                              dict(mean_m=None,          sd_m=None,           mean_f=459.1464304,     sd_f=149.0578793),  # M n=0, F n=2
    "sj::left avg rfd":                                           dict(mean_m=None,          sd_m=None,           mean_f=1179.80842,      sd_f=710.2478121),  # M n=0, F n=10
    "sj::left landing rfd 0-20ms":                                dict(mean_m=None,          sd_m=None,           mean_f=23188.07032,     sd_f=9402.78562),  # M n=0, F n=2
    "sj::left landing rfd 0-40ms":                                dict(mean_m=None,          sd_m=None,           mean_f=19411.90505,     sd_f=14562.31693),  # M n=0, F n=2
    "sj::left landing rfd 0-60ms":                                dict(mean_m=None,          sd_m=None,           mean_f=13898.65531,     sd_f=7276.688807),  # M n=0, F n=2
    "sj::left landing rfd 0-80ms":                                dict(mean_m=None,          sd_m=None,           mean_f=8403.845195,     sd_f=2508.774894),  # M n=0, F n=2
    "sj::left net impulse":                                       dict(mean_m=None,          sd_m=None,           mean_f=54.41491351,     sd_f=14.07556486),  # M n=0, F n=10
    "sj::left p1 impulse":                                        dict(mean_m=None,          sd_m=None,           mean_f=95.66613362,     sd_f=18.23592355),  # M n=0, F n=10
    "sj::left p2 impulse":                                        dict(mean_m=None,          sd_m=None,           mean_f=83.06039396,     sd_f=21.46421286),  # M n=0, F n=10
    "sj::left peak force":                                        dict(mean_m=None,          sd_m=None,           mean_f=603.291117,      sd_f=111.4475713),  # M n=0, F n=10
    "sj::left peak landing force":                                dict(mean_m=None,          sd_m=None,           mean_f=1093.699485,     sd_f=433.610972),  # M n=0, F n=10
    "sj::left peak propulsive force":                             dict(mean_m=None,          sd_m=None,           mean_f=620.4156684,     sd_f=170.9141821),  # M n=0, F n=2
    "sj::left peak propulsive power":                             dict(mean_m=None,          sd_m=None,           mean_f=1127.268391,     sd_f=329.5692561),  # M n=0, F n=2
    "sj::left propulsive impulse":                                dict(mean_m=None,          sd_m=None,           mean_f=178.7264559,     sd_f=37.14653869),  # M n=0, F n=10
    "sj::left propulsive rfd":                                    dict(mean_m=None,          sd_m=None,           mean_f=738.2507669,     sd_f=329.7591101),  # M n=0, F n=2
    "sj::left propulsive work":                                   dict(mean_m=None,          sd_m=None,           mean_f=210.8985137,     sd_f=52.92524469),  # M n=0, F n=2
    "sj::left time to peak force":                                dict(mean_m=None,          sd_m=None,           mean_f=0.3113435333,    sd_f=0.09993207697),  # M n=0, F n=10
    "sj::left time to peak landing force":                        dict(mean_m=None,          sd_m=None,           mean_f=0.0847583,       sd_f=0.0218959132),  # M n=0, F n=10
    "sj::left time to peak power":                                dict(mean_m=None,          sd_m=None,           mean_f=0.3966145833,    sd_f=0.03793333253),  # M n=0, F n=2
    "sj::left time to peak propulsive force":                     dict(mean_m=None,          sd_m=None,           mean_f=0.3739583333,    sd_f=0.0427210347),  # M n=0, F n=2
    "sj::left time to peak propulsive power":                     dict(mean_m=None,          sd_m=None,           mean_f=0.3966145833,    sd_f=0.03793333253),  # M n=0, F n=2
    "sj::net impulse":                                            dict(mean_m=None,          sd_m=None,           mean_f=111.1388204,     sd_f=24.34538323),  # M n=0, F n=10
    "sj::net impulse sym. index":                                 dict(mean_m=None,          sd_m=None,           mean_f=-2.870121216,    sd_f=6.783669446),  # M n=0, F n=10
    "sj::p1 avg force":                                           dict(mean_m=None,          sd_m=None,           mean_f=864.0280987,     sd_f=156.2582442),  # M n=0, F n=10
    "sj::p1 avg power":                                           dict(mean_m=None,          sd_m=None,           mean_f=373.4600945,     sd_f=117.6405421),  # M n=0, F n=2
    "sj::p1 avg velocity":                                        dict(mean_m=None,          sd_m=None,           mean_f=0.3751169167,    sd_f=0.0006952188402),  # M n=0, F n=2
    "sj::p1 duration":                                            dict(mean_m=None,          sd_m=None,           mean_f=0.2359548222,    sd_f=0.06576237633),  # M n=0, F n=10
    "sj::p1 impulse":                                             dict(mean_m=None,          sd_m=None,           mean_f=54.67348272,     sd_f=11.24404295),  # M n=0, F n=10
    "sj::p1 impulse sym. index":                                  dict(mean_m=None,          sd_m=None,           mean_f=-1.967076365,    sd_f=6.513995276),  # M n=0, F n=10
    "sj::p1 p2 duration ratio":                                   dict(mean_m=None,          sd_m=None,           mean_f=1.286124093,     sd_f=0.3629184079),  # M n=0, F n=10
    "sj::p1 p2 force ratio":                                      dict(mean_m=None,          sd_m=None,           mean_f=0.948020249,     sd_f=0.05932591258),  # M n=0, F n=10
    "sj::p1 p2 power ratio":                                      dict(mean_m=None,          sd_m=None,           mean_f=0.2563302103,    sd_f=0.006424906549),  # M n=0, F n=2
    "sj::p1 p2 velocity ratio":                                   dict(mean_m=None,          sd_m=None,           mean_f=0.2462195859,    sd_f=0.01229344301),  # M n=0, F n=2
    "sj::p1 peak force":                                          dict(mean_m=None,          sd_m=None,           mean_f=1045.179625,     sd_f=330.6789843),  # M n=0, F n=2
    "sj::p1 peak power":                                          dict(mean_m=None,          sd_m=None,           mean_f=878.9416438,     sd_f=313.1094928),  # M n=0, F n=2
    "sj::p1 peak velocity":                                       dict(mean_m=None,          sd_m=None,           mean_f=0.9028274361,    sd_f=0.02544848583),  # M n=0, F n=2
    "sj::p2 avg force":                                           dict(mean_m=None,          sd_m=None,           mean_f=910.5995296,     sd_f=150.570429),  # M n=0, F n=10
    "sj::p2 avg power":                                           dict(mean_m=None,          sd_m=None,           mean_f=1465.352166,     sd_f=498.915536),  # M n=0, F n=2
    "sj::p2 avg velocity":                                        dict(mean_m=None,          sd_m=None,           mean_f=1.526112017,     sd_f=0.07939200611),  # M n=0, F n=2
    "sj::p2 duration":                                            dict(mean_m=None,          sd_m=None,           mean_f=0.1867277556,    sd_f=0.03487678711),  # M n=0, F n=10
    "sj::p2 impulse":                                             dict(mean_m=None,          sd_m=None,           mean_f=56.4660844,      sd_f=13.31321422),  # M n=0, F n=10
    "sj::p2 impulse sym. index":                                  dict(mean_m=None,          sd_m=None,           mean_f=-2.297677248,    sd_f=4.081821499),  # M n=0, F n=10
    "sj::p2 peak force":                                          dict(mean_m=None,          sd_m=None,           mean_f=1235.804142,     sd_f=346.6429334),  # M n=0, F n=2
    "sj::p2 peak power":                                          dict(mean_m=None,          sd_m=None,           mean_f=2259.821092,     sd_f=658.3217138),  # M n=0, F n=2
    "sj::p2 peak velocity":                                       dict(mean_m=None,          sd_m=None,           mean_f=2.078896029,     sd_f=0.04878919831),  # M n=0, F n=2
    "sj::peak force":                                             dict(mean_m=None,          sd_m=None,           mean_f=1225.317212,     sd_f=218.7512091),  # M n=0, F n=10
    "sj::peak force sym. index":                                  dict(mean_m=None,          sd_m=None,           mean_f=-1.680761284,    sd_f=3.151633102),  # M n=0, F n=10
    "sj::peak force time":                                        dict(mean_m=None,          sd_m=None,           mean_f=0.897010575,     sd_f=0.1579511124),  # M n=0, F n=10
    "sj::peak landing force":                                     dict(mean_m=None,          sd_m=None,           mean_f=2147.741364,     sd_f=629.3283911),  # M n=0, F n=10
    "sj::peak landing force sym. index":                          dict(mean_m=None,          sd_m=None,           mean_f=-7.502399543,    sd_f=18.0287783),  # M n=0, F n=10
    "sj::peak power":                                             dict(mean_m=None,          sd_m=None,           mean_f=2056.894752,     sd_f=452.1175853),  # M n=0, F n=10
    "sj::peak propulsive force":                                  dict(mean_m=None,          sd_m=None,           mean_f=1225.317212,     sd_f=218.7512091),  # M n=0, F n=10
    "sj::peak propulsive force sym. index":                       dict(mean_m=None,          sd_m=None,           mean_f=0.3666019126,    sd_f=0.4245663875),  # M n=0, F n=2
    "sj::peak propulsive power":                                  dict(mean_m=None,          sd_m=None,           mean_f=2056.894752,     sd_f=452.1175853),  # M n=0, F n=10
    "sj::peak propulsive power sym. index":                       dict(mean_m=None,          sd_m=None,           mean_f=-0.429205719,    sd_f=0.3046863487),  # M n=0, F n=2
    "sj::peak propulsive velocity":                               dict(mean_m=None,          sd_m=None,           mean_f=2.005993822,     sd_f=0.2205918592),  # M n=0, F n=10
    "sj::peak velocity":                                          dict(mean_m=None,          sd_m=None,           mean_f=2.005993822,     sd_f=0.2205918592),  # M n=0, F n=10
    "sj::propulsive duration":                                    dict(mean_m=None,          sd_m=None,           mean_f=0.4226822444,    sd_f=0.08499982953),  # M n=0, F n=10
    "sj::propulsive impulse":                                     dict(mean_m=None,          sd_m=None,           mean_f=111.1393971,     sd_f=24.34494322),  # M n=0, F n=10
    "sj::propulsive impulse sym. index":                          dict(mean_m=None,          sd_m=None,           mean_f=-2.188262291,    sd_f=4.929995083),  # M n=0, F n=10
    "sj::propulsive rfd":                                         dict(mean_m=None,          sd_m=None,           mean_f=1487.147777,     sd_f=612.2512417),  # M n=0, F n=2
    "sj::propulsive rfd sym. index":                              dict(mean_m=None,          sd_m=None,           mean_f=-1.81723519,     sd_f=4.030329949),  # M n=0, F n=2
    "sj::propulsive start time":                                  dict(mean_m=None,          sd_m=None,           mean_f=76.09882812,     sd_f=34.90732062),  # M n=0, F n=2
    "sj::propulsive work":                                        dict(mean_m=None,          sd_m=None,           mean_f=320.6824112,     sd_f=90.68948659),  # M n=0, F n=10
    "sj::propulsive work sym. index":                             dict(mean_m=None,          sd_m=None,           mean_f=0.1633876971,    sd_f=1.06862291),  # M n=0, F n=2
    "sj::rel. avg. propulsive force":                             dict(mean_m=None,          sd_m=None,           mean_f=13.97550292,     sd_f=0.410944432),  # M n=0, F n=2
    "sj::rel. propulsive impulse":                                dict(mean_m=None,          sd_m=None,           mean_f=1.938277467,     sd_f=0.0423013109),  # M n=0, F n=2
    "sj::relative peak force":                                    dict(mean_m=None,          sd_m=None,           mean_f=1.845298151,     sd_f=0.01573908904),  # M n=0, F n=2
    "sj::relative peak landing force":                            dict(mean_m=None,          sd_m=None,           mean_f=3.550577068,     sd_f=0.907177023),  # M n=0, F n=10
    "sj::relative peak power":                                    dict(mean_m=None,          sd_m=None,           mean_f=33.38589603,     sd_f=5.650461765),  # M n=0, F n=10
    "sj::right avg landing rfd":                                  dict(mean_m=None,          sd_m=None,           mean_f=15552.15068,     sd_f=11172.97155),  # M n=0, F n=10
    "sj::right avg propulsive force":                             dict(mean_m=None,          sd_m=None,           mean_f=474.3873708,     sd_f=156.1276722),  # M n=0, F n=2
    "sj::right avg propulsive power":                             dict(mean_m=None,          sd_m=None,           mean_f=459.3579434,     sd_f=158.4354193),  # M n=0, F n=2
    "sj::right avg rfd":                                          dict(mean_m=None,          sd_m=None,           mean_f=1190.701128,     sd_f=708.1537892),  # M n=0, F n=10
    "sj::right landing rfd 0-20ms":                               dict(mean_m=None,          sd_m=None,           mean_f=28745.60337,     sd_f=12802.39246),  # M n=0, F n=2
    "sj::right landing rfd 0-40ms":                               dict(mean_m=None,          sd_m=None,           mean_f=18885.12316,     sd_f=10909.95946),  # M n=0, F n=2
    "sj::right landing rfd 0-60ms":                               dict(mean_m=None,          sd_m=None,           mean_f=12582.08862,     sd_f=5038.145277),  # M n=0, F n=2
    "sj::right landing rfd 0-80ms":                               dict(mean_m=None,          sd_m=None,           mean_f=8988.117662,     sd_f=118.1550086),  # M n=0, F n=2
    "sj::right net impulse":                                      dict(mean_m=None,          sd_m=None,           mean_f=56.72499027,     sd_f=10.92773679),  # M n=0, F n=10
    "sj::right p1 impulse":                                       dict(mean_m=None,          sd_m=None,           mean_f=100.2705446,     sd_f=24.0782758),  # M n=0, F n=10
    "sj::right p2 impulse":                                       dict(mean_m=None,          sd_m=None,           mean_f=86.51459244,     sd_f=19.81591138),  # M n=0, F n=10
    "sj::right peak force":                                       dict(mean_m=None,          sd_m=None,           mean_f=623.0724155,     sd_f=111.0219483),  # M n=0, F n=10
    "sj::right peak landing force":                               dict(mean_m=None,          sd_m=None,           mean_f=1263.360217,     sd_f=413.806587),  # M n=0, F n=10
    "sj::right peak propulsive force":                            dict(mean_m=None,          sd_m=None,           mean_f=616.5552443,     sd_f=174.9698784),  # M n=0, F n=2
    "sj::right peak propulsive power":                            dict(mean_m=None,          sd_m=None,           mean_f=1135.96354,      sd_f=325.6429613),  # M n=0, F n=2
    "sj::right propulsive impulse":                               dict(mean_m=None,          sd_m=None,           mean_f=186.7851037,     sd_f=38.08866358),  # M n=0, F n=10
    "sj::right propulsive rfd":                                   dict(mean_m=None,          sd_m=None,           mean_f=752.7847223,     sd_f=282.8058422),  # M n=0, F n=2
    "sj::right propulsive work":                                  dict(mean_m=None,          sd_m=None,           mean_f=210.8827089,     sd_f=57.30464894),  # M n=0, F n=2
    "sj::right time to peak force":                               dict(mean_m=None,          sd_m=None,           mean_f=0.3118551722,    sd_f=0.1020594288),  # M n=0, F n=10
    "sj::right time to peak landing force":                       dict(mean_m=None,          sd_m=None,           mean_f=0.07834032778,   sd_f=0.02060594882),  # M n=0, F n=10
    "sj::right time to peak power":                               dict(mean_m=None,          sd_m=None,           mean_f=0.4009548611,    sd_f=0.04210722673),  # M n=0, F n=2
    "sj::right time to peak propulsive force":                    dict(mean_m=None,          sd_m=None,           mean_f=0.3790798611,    sd_f=0.04799978324),  # M n=0, F n=2
    "sj::right time to peak propulsive power":                    dict(mean_m=None,          sd_m=None,           mean_f=0.4009548611,    sd_f=0.04210722673),  # M n=0, F n=2
    "sj::rsi":                                                    dict(mean_m=None,          sd_m=None,           mean_f=0.921153395,     sd_f=0.2502291685),  # M n=0, F n=10
    "sj::rsi modified":                                           dict(mean_m=None,          sd_m=None,           mean_f=0.421305825,     sd_f=0.1507149718),  # M n=0, F n=10
    "sj::takeoff time":                                           dict(mean_m=None,          sd_m=None,           mean_f=1.007590544,     sd_f=0.1416945692),  # M n=0, F n=10
    "sj::takeoff velocity":                                       dict(mean_m=None,          sd_m=None,           mean_f=1.798042743,     sd_f=0.2513035762),  # M n=0, F n=10
    "sj::time to peak force":                                     dict(mean_m=None,          sd_m=None,           mean_f=0.312100925,     sd_f=0.1002792744),  # M n=0, F n=10
    "sj::time to peak landing force":                             dict(mean_m=None,          sd_m=None,           mean_f=0.07672710833,   sd_f=0.01706892124),  # M n=0, F n=10
    "sj::time to peak landing force sym. index":                  dict(mean_m=None,          sd_m=None,           mean_f=4.001801486,     sd_f=7.995387553),  # M n=0, F n=10
    "sj::time to peak power":                                     dict(mean_m=None,          sd_m=None,           mean_f=0.3464462306,    sd_f=0.08754857727),  # M n=0, F n=10
    "sj::time to peak power sym. index":                          dict(mean_m=None,          sd_m=None,           mean_f=-0.5114153625,   sd_f=0.4776475584),  # M n=0, F n=2
    "sj::time to peak propulsive force":                          dict(mean_m=None,          sd_m=None,           mean_f=0.3766927083,    sd_f=0.04511488578),  # M n=0, F n=2
    "sj::time to peak propulsive force sym. index":               dict(mean_m=None,          sd_m=None,           mean_f=-0.651507373,    sd_f=0.6161741089),  # M n=0, F n=2
    "sj::time to peak propulsive power":                          dict(mean_m=None,          sd_m=None,           mean_f=0.3984809028,    sd_f=0.04008166043),  # M n=0, F n=2
    "sj::time to peak propulsive power sym. index":               dict(mean_m=None,          sd_m=None,           mean_f=-0.5114153625,   sd_f=0.4776475584),  # M n=0, F n=2
    "sj::time to peak si":                                        dict(mean_m=None,          sd_m=None,           mean_f=0.02620185873,   sd_f=1.035568818),  # M n=0, F n=10
    "sj::velocity peak power":                                    dict(mean_m=None,          sd_m=None,           mean_f=1.790119629,     sd_f=0.2095225434),  # M n=0, F n=10
}