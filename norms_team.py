DEFAULT_POP = {
    "imtp_peak_force":                                            dict(mean_m=1930.826022,   sd_m=487.0350084,    mean_f=1437.003199,     sd_f=456.5204424),  # M n=4, F n=2
    "imtp_rel_peak_force":                                        dict(mean_m=25.23520987,   sd_m=4.120097324,    mean_f=20.8331618,      sd_f=1.064199684),  # M n=4, F n=2
    "sj_mean_power":                                              dict(mean_m=1058.142687,   sd_m=288.2984331,    mean_f=781.2932497,     sd_f=220.62399),  # M n=27, F n=9
    "sj_height":                                                  dict(mean_m=22.58255355,   sd_m=5.558734255,    mean_f=16.53712043,     sd_f=3.902021541),  # M n=27, F n=9
    "sj_contraction_time":                                        dict(mean_m=0.5536702521,  sd_m=0.2910460394,   mean_f=0.4235436049,    sd_f=0.09010963073),  # M n=27, F n=9
    "cmj_height":                                                 dict(mean_m=26.26601381,   sd_m=4.813540314,    mean_f=18.68092285,     sd_f=3.438728325),  # M n=29, F n=9
    "mrsi_cmj":                                                   dict(mean_m=0.2464114978,  sd_m=0.08290194389,  mean_f=0.191260559,     sd_f=0.05338542394),  # M n=29, F n=9
    "dsi":                                                        dict(mean_m=0.8517613638,  sd_m=0.2173639805,   mean_f=0.9811579967,    sd_f=0.03867624662),  # M n=4, F n=2
    "eur":                                                        dict(mean_m=1.184077269,   sd_m=0.181536215,    mean_f=1.145435462,     sd_f=0.1092186607),  # M n=27, F n=9
    "cmj_re_rebound_height":                                      dict(mean_m=20.42360451,   sd_m=7.735882288,    mean_f=13.44707353,     sd_f=0.2461746464),  # M n=7, F n=2
    "cmj_re_contact_time":                                        dict(mean_m=0.2584947024,  sd_m=0.09223160583,  mean_f=0.32125,         sd_f=0.1490816797),  # M n=7, F n=2
    "cmj_re_rebound_impulse":                                     dict(mean_m=150.0164271,   sd_m=27.67039681,    mean_f=113.9848297,     sd_f=19.29925583),  # M n=7, F n=2
    "mrsi_cmj_re":                                                dict(mean_m=0.926646779,   sd_m=0.5104497997,   mean_f=0.5038185246,    sd_f=0.1485406655),  # M n=7, F n=2

    # ======================================================================
    # ALTRE METRICHE — derivate (chiave di METRICS), poi grezze
    # con chiave 'tipo di test::variabile'.
    # None = troppe poche sedute per quel sesso (nessun default).
    # ======================================================================
    "sj_net_rel_impulse":                                         dict(mean_m=2.095730548,   sd_m=0.2248661773,   mean_f=1.789714983,     sd_f=0.2650877348),  # M n=27, F n=9
    "cmj_net_rel_impulse":                                        dict(mean_m=2.17417944,    sd_m=0.2329428309,   mean_f=1.847585792,     sd_f=0.2151200049),  # M n=29, F n=9
    "cmj::avg braking force sym. index":                          dict(mean_m=-1.236335261,  sd_m=4.23119569,     mean_f=2.330519123,     sd_f=0.09119866152),  # M n=8, F n=2
    "cmj::avg braking power sym. index":                          dict(mean_m=-2.08409048,   sd_m=4.770083015,    mean_f=2.207759722,     sd_f=0.8299883732),  # M n=8, F n=2
    "cmj::avg eccentric force":                                   dict(mean_m=744.9775572,   sd_m=63.43214322,    mean_f=600.483425,      sd_f=98.99169833),  # M n=29, F n=9
    "cmj::avg eccentric force sym. index":                        dict(mean_m=-2.035296357,  sd_m=2.838980979,    mean_f=1.695103827,     sd_f=3.362213417),  # M n=8, F n=2
    "cmj::avg eccentric power":                                   dict(mean_m=435.7335474,   sd_m=146.1036408,    mean_f=283.5323096,     sd_f=118.6400717),  # M n=29, F n=9
    "cmj::avg eccentric power sym. index":                        dict(mean_m=4.385176127,   sd_m=1.875665061,    mean_f=2.941579204,     sd_f=1.87561997),  # M n=8, F n=2
    "cmj::avg eccentric velocity":                                dict(mean_m=-0.577260141,  sd_m=0.1577035863,   mean_f=-0.4685277218,   sd_f=0.1581621228),  # M n=29, F n=9
    "cmj::avg landing rfd":                                       dict(mean_m=75877.2356,    sd_m=80031.76851,    mean_f=23235.76607,     sd_f=17224.88701),  # M n=29, F n=9
    "cmj::avg landing rfd sym. index":                            dict(mean_m=-9.629844034,  sd_m=21.32399818,    mean_f=-1.753105666,    sd_f=26.41273783),  # M n=29, F n=9
    "cmj::avg propulsive force sym. index":                       dict(mean_m=1.016869487,   sd_m=2.994168433,    mean_f=2.030094102,     sd_f=4.665686303),  # M n=8, F n=2
    "cmj::avg propulsive power sym. index":                       dict(mean_m=0.4608051619,  sd_m=3.441376095,    mean_f=1.972506773,     sd_f=4.648557886),  # M n=8, F n=2
    "cmj::avg. braking force":                                    dict(mean_m=832.8169926,   sd_m=86.89762399,    mean_f=683.166023,      sd_f=118.439307),  # M n=29, F n=9
    "cmj::avg. braking power":                                    dict(mean_m=-585.1147249,  sd_m=201.1927899,    mean_f=-396.9761432,    sd_f=170.1487616),  # M n=29, F n=9
    "cmj::avg. braking velocity":                                 dict(mean_m=-0.7424879338, sd_m=0.2046314088,   mean_f=-0.6181097039,   sd_f=0.209802653),  # M n=29, F n=9
    "cmj::avg. deceleration force":                               dict(mean_m=None,          sd_m=None,           mean_f=1100.370299,     sd_f=371.7562658),  # M n=1, F n=2
    "cmj::avg. propulsive force":                                 dict(mean_m=1204.447322,   sd_m=102.1752691,    mean_f=935.1299136,     sd_f=146.6959236),  # M n=29, F n=9
    "cmj::avg. propulsive power":                                 dict(mean_m=1445.456045,   sd_m=244.1575979,    mean_f=1009.967409,     sd_f=231.3128319),  # M n=29, F n=9
    "cmj::avg. propulsive velocity":                              dict(mean_m=1.267960962,   sd_m=0.158182386,    mean_f=1.162533799,     sd_f=0.1641440565),  # M n=29, F n=9
    "cmj::avg. rfd":                                              dict(mean_m=1088.252049,   sd_m=512.8385788,    mean_f=964.2245482,     sd_f=488.7532109),  # M n=29, F n=9
    "cmj::avg. rfd sym. index":                                   dict(mean_m=6.563766336,   sd_m=14.27735209,    mean_f=-1.066107901,    sd_f=12.40919785),  # M n=29, F n=9
    "cmj::body mass":                                             dict(mean_m=75.97261096,   sd_m=6.46324182,     mean_f=61.23372273,     sd_f=10.10057216),  # M n=29, F n=9
    "cmj::body weight":                                           dict(mean_m=745.0367476,   sd_m=63.3828061,     mean_f=600.497159,      sd_f=99.05277257),  # M n=29, F n=9
    "cmj::body weight sd":                                        dict(mean_m=8.000380552,   sd_m=4.031925587,    mean_f=6.995485584,     sd_f=0.04434874559),  # M n=29, F n=9
    "cmj::braking duration":                                      dict(mean_m=0.4997743199,  sd_m=0.1807954027,   mean_f=0.4246436111,    sd_f=0.14248148),  # M n=29, F n=9
    "cmj::braking end time":                                      dict(mean_m=1.224572207,   sd_m=0.1850739963,   mean_f=1.128838466,     sd_f=0.132405928),  # M n=29, F n=9
    "cmj::braking impulse":                                       dict(mean_m=37.69039002,   sd_m=12.72128871,    mean_f=27.4283631,      sd_f=10.84770287),  # M n=29, F n=9
    "cmj::braking impulse sym. index":                            dict(mean_m=-1.128430841,  sd_m=4.642787135,    mean_f=-1.712501832,    sd_f=9.323235634),  # M n=29, F n=9
    "cmj::braking rfd":                                           dict(mean_m=2502.394478,   sd_m=1278.756319,    mean_f=2329.492931,     sd_f=1510.559333),  # M n=29, F n=9
    "cmj::braking rfd sym. index":                                dict(mean_m=-1.955376011,  sd_m=10.32048094,    mean_f=-4.000463184,    sd_f=15.81169289),  # M n=29, F n=9
    "cmj::braking work":                                          dict(mean_m=-269.5389895,  sd_m=79.56142321,    mean_f=-150.8191543,    sd_f=51.77050701),  # M n=29, F n=9
    "cmj::braking work sym. index":                               dict(mean_m=-2.08409048,   sd_m=4.770083015,    mean_f=2.207759722,     sd_f=0.8299883732),  # M n=8, F n=2
    "cmj::contact time":                                          dict(mean_m=1.066920613,   sd_m=0.2512970284,   mean_f=0.9711606019,    sd_f=0.1566413797),  # M n=29, F n=9
    "cmj::decel rfd":                                             dict(mean_m=2581.910919,   sd_m=1710.906422,    mean_f=2712.501896,     sd_f=2076.228172),  # M n=29, F n=9
    "cmj::decel rfd sym. index":                                  dict(mean_m=-3.585093643,  sd_m=15.07898737,    mean_f=11.09161507,     sd_f=51.59709565),  # M n=29, F n=9
    "cmj::deceleration duration":                                 dict(mean_m=None,          sd_m=None,           mean_f=0.1921875,       sd_f=0.03167249124),  # M n=1, F n=2
    "cmj::deceleration impulse":                                  dict(mean_m=None,          sd_m=None,           mean_f=78.86312272,     sd_f=22.90135447),  # M n=1, F n=2
    "cmj::displacement depth":                                    dict(mean_m=37.2882124,    sd_m=7.986220789,    mean_f=27.54538259,     sd_f=6.30060298),  # M n=29, F n=9
    "cmj::eccentric impulse":                                     dict(mean_m=0.3317185618,  sd_m=0.1405437972,   mean_f=0.2453091077,    sd_f=0.1497933135),  # M n=29, F n=9
    "cmj::eccentric impulse sym. index":                          dict(mean_m=3.931425487,   sd_m=1.763798194,    mean_f=5.960922156,     sd_f=4.601494754),  # M n=29, F n=9
    "cmj::eccentric rfd":                                         dict(mean_m=1222.188112,   sd_m=362.7780395,    mean_f=1619.77477,      sd_f=603.7494133),  # M n=8, F n=2
    "cmj::eccentric rfd sym. index":                              dict(mean_m=11.59461323,   sd_m=17.23594037,    mean_f=5.609823152,     sd_f=17.32733678),  # M n=8, F n=2
    "cmj::eccentric work":                                        dict(mean_m=280.7707813,   sd_m=79.05521092,    mean_f=166.0705859,     sd_f=50.32684144),  # M n=29, F n=9
    "cmj::eccentric work sym. index":                             dict(mean_m=4.385176127,   sd_m=1.875665061,    mean_f=2.941579204,     sd_f=1.87561997),  # M n=8, F n=2
    "cmj::flight threshold":                                      dict(mean_m=4.109009085,   sd_m=0.8169599875,   mean_f=3.836683959,     sd_f=0.7733690757),  # M n=29, F n=9
    "cmj::flight time":                                           dict(mean_m=0.4606658602,  sd_m=0.0423975968,   mean_f=0.3887725617,    sd_f=0.03609908745),  # M n=29, F n=9
    "cmj::force at min displacement":                             dict(mean_m=1340.839949,   sd_m=227.0022673,    mean_f=1085.649878,     sd_f=274.412153),  # M n=29, F n=9
    "cmj::force peak power":                                      dict(mean_m=1348.45904,    sd_m=94.37474633,    mean_f=1034.345812,     sd_f=152.8041543),  # M n=29, F n=9
    "cmj::initiation threshold":                                  dict(mean_m=725.0367476,   sd_m=63.3828061,     mean_f=580.497159,      sd_f=99.05277257),  # M n=29, F n=9
    "cmj::jump height ni":                                        dict(mean_m=24.44052944,   sd_m=5.202216618,    mean_f=17.65053399,     sd_f=4.074475689),  # M n=29, F n=9
    "cmj::jump momentum":                                         dict(mean_m=164.4654841,   sd_m=16.05642991,    mean_f=113.2211974,     sd_f=22.62451915),  # M n=29, F n=9
    "cmj::jump start time":                                       dict(mean_m=0.5260766557,  sd_m=0.0871563659,   mean_f=0.5002020463,    sd_f=0.03134990653),  # M n=29, F n=9
    "cmj::jump threshold time":                                   dict(mean_m=0.5260766557,  sd_m=0.0871563659,   mean_f=0.5002020463,    sd_f=0.03134990653),  # M n=29, F n=9
    "cmj::landing peak force time":                               dict(mean_m=2.11706531,    sd_m=0.2180233428,   mean_f=1.939294238,     sd_f=0.1398518871),  # M n=29, F n=9
    "cmj::landing rfd 0-20ms":                                    dict(mean_m=126896.7011,   sd_m=101459.9718,    mean_f=40109.08463,     sd_f=19642.94882),  # M n=12, F n=2
    "cmj::landing rfd 0-20ms sym. index":                         dict(mean_m=-12.24187639,  sd_m=21.6726364,     mean_f=36.26176345,     sd_f=34.65505687),  # M n=12, F n=2
    "cmj::landing rfd 0-40ms":                                    dict(mean_m=49219.15292,   sd_m=18904.72534,    mean_f=47521.11547,     sd_f=40775.07897),  # M n=12, F n=2
    "cmj::landing rfd 0-40ms sym. index":                         dict(mean_m=-1.899190142,  sd_m=13.44507978,    mean_f=14.96408454,     sd_f=24.23277333),  # M n=12, F n=2
    "cmj::landing rfd 0-60ms":                                    dict(mean_m=29947.90798,   sd_m=10934.5964,     mean_f=24040.11331,     sd_f=7661.853577),  # M n=12, F n=2
    "cmj::landing rfd 0-60ms sym. index":                         dict(mean_m=-6.363329928,  sd_m=16.58137204,    mean_f=20.98332565,     sd_f=31.1979323),  # M n=12, F n=2
    "cmj::landing rfd 0-80ms":                                    dict(mean_m=21940.78803,   sd_m=5590.924316,    mean_f=16878.55112,     sd_f=1660.802231),  # M n=12, F n=2
    "cmj::landing rfd 0-80ms sym. index":                         dict(mean_m=9.455564262,   sd_m=18.08555443,    mean_f=13.96738848,     sd_f=19.99851559),  # M n=12, F n=2
    "cmj::landing time":                                          dict(mean_m=2.053651298,   sd_m=0.2165047389,   mean_f=1.860137525,     sd_f=0.1411254059),  # M n=29, F n=9
    "cmj::left avg braking force":                                dict(mean_m=412.5531817,   sd_m=49.23507616,    mean_f=396.7914444,     sd_f=114.5500126),  # M n=8, F n=2
    "cmj::left avg braking power":                                dict(mean_m=-318.3833782,  sd_m=80.40277587,    mean_f=-298.1887901,    sd_f=88.0523039),  # M n=8, F n=2
    "cmj::left avg eccentric force":                              dict(mean_m=357.1393658,   sd_m=32.75655999,    mean_f=343.9483745,     sd_f=104.9824984),  # M n=8, F n=2
    "cmj::left avg eccentric power":                              dict(mean_m=225.4133903,   sd_m=60.72869952,    mean_f=216.3556353,     sd_f=59.32075924),  # M n=8, F n=2
    "cmj::left avg landing rfd":                                  dict(mean_m=38543.43815,   sd_m=36784.42477,    mean_f=12366.49236,     sd_f=8338.586345),  # M n=29, F n=9
    "cmj::left avg propulsive force":                             dict(mean_m=609.5008939,   sd_m=33.21430026,    mean_f=529.7212646,     sd_f=120.2239269),  # M n=8, F n=2
    "cmj::left avg propulsive power":                             dict(mean_m=747.7377534,   sd_m=80.61100159,    mean_f=589.2989445,     sd_f=142.6456572),  # M n=8, F n=2
    "cmj::left avg rfd":                                          dict(mean_m=580.0531199,   sd_m=259.6231759,    mean_f=487.9838159,     sd_f=237.1823149),  # M n=29, F n=9
    "cmj::left braking impulse":                                  dict(mean_m=202.7665661,   sd_m=61.53389317,    mean_f=137.7083878,     sd_f=39.09628457),  # M n=29, F n=9
    "cmj::left braking rfd":                                      dict(mean_m=1257.975083,   sd_m=661.125427,     mean_f=1171.344727,     sd_f=764.6668358),  # M n=29, F n=9
    "cmj::left braking work":                                     dict(mean_m=-133.6391372,  sd_m=38.56639509,    mean_f=-100.5139703,    sd_f=18.6760824),  # M n=8, F n=2
    "cmj::left decel rfd":                                        dict(mean_m=1254.590811,   sd_m=812.5833166,    mean_f=1324.83585,      sd_f=973.1264705),  # M n=29, F n=9
    "cmj::left eccentric impulse":                                dict(mean_m=254.2961154,   sd_m=76.44007305,    mean_f=183.9397707,     sd_f=43.22158813),  # M n=29, F n=9
    "cmj::left eccentric rfd":                                    dict(mean_m=722.5211407,   sd_m=165.7867736,    mean_f=828.0526254,     sd_f=172.1614428),  # M n=8, F n=2
    "cmj::left eccentric work":                                   dict(mean_m=139.0711634,   sd_m=38.00867926,    mean_f=103.5353132,     sd_f=20.15576051),  # M n=8, F n=2
    "cmj::left landing rfd 0-20ms":                               dict(mean_m=57293.47157,   sd_m=47692.09608,    mean_f=22791.08505,     sd_f=3717.210032),  # M n=12, F n=2
    "cmj::left landing rfd 0-40ms":                               dict(mean_m=23726.2486,    sd_m=8826.596108,    mean_f=24880.41937,     sd_f=17603.72789),  # M n=12, F n=2
    "cmj::left landing rfd 0-60ms":                               dict(mean_m=13210.68363,   sd_m=4176.604744,    mean_f=13972.35966,     sd_f=837.9953674),  # M n=12, F n=2
    "cmj::left landing rfd 0-80ms":                               dict(mean_m=11940.95898,   sd_m=3397.106725,    mean_f=9505.379273,     sd_f=487.650296),  # M n=12, F n=2
    "cmj::left net impulse":                                      dict(mean_m=92.72836909,   sd_m=35.14362154,    mean_f=50.46424426,     sd_f=19.75912634),  # M n=29, F n=9
    "cmj::left p1 impulse":                                       dict(mean_m=106.5461039,   sd_m=16.66582415,    mean_f=74.09639745,     sd_f=23.53045111),  # M n=29, F n=9
    "cmj::left p2 impulse":                                       dict(mean_m=112.1814794,   sd_m=20.66854477,    mean_f=84.17563078,     sd_f=16.31986867),  # M n=29, F n=9
    "cmj::left peak braking force":                               dict(mean_m=727.8600147,   sd_m=71.70340726,    mean_f=717.902409,      sd_f=163.2429865),  # M n=8, F n=2
    "cmj::left peak braking power":                               dict(mean_m=-512.4631571,  sd_m=154.3443224,    mean_f=-542.7603905,    sd_f=181.1188854),  # M n=8, F n=2
    "cmj::left peak eccentric force":                             dict(mean_m=729.5479314,   sd_m=69.86774134,    mean_f=717.902409,      sd_f=163.2429865),  # M n=8, F n=2
    "cmj::left peak eccentric power":                             dict(mean_m=512.4631571,   sd_m=154.3443224,    mean_f=542.7603905,     sd_f=181.1188854),  # M n=8, F n=2
    "cmj::left peak force":                                       dict(mean_m=749.2336154,   sd_m=69.42624867,    mean_f=589.4989251,     sd_f=112.8573278),  # M n=29, F n=9
    "cmj::left peak landing force":                               dict(mean_m=1978.658057,   sd_m=586.966733,     mean_f=1119.248446,     sd_f=317.1122355),  # M n=29, F n=9
    "cmj::left peak propulsive force":                            dict(mean_m=751.118242,    sd_m=55.96049841,    mean_f=715.835084,      sd_f=162.8810539),  # M n=8, F n=2
    "cmj::left peak propulsive power":                            dict(mean_m=1402.023678,   sd_m=185.5699863,    mean_f=1093.646777,     sd_f=263.7837121),  # M n=8, F n=2
    "cmj::left propulsive impulse":                               dict(mean_m=218.7276094,   sd_m=30.11119233,    mean_f=158.2721671,     sd_f=36.14349746),  # M n=29, F n=9
    "cmj::left propulsive rfd":                                   dict(mean_m=366.4563856,   sd_m=387.9322036,    mean_f=256.72775,       sd_f=50.26716041),  # M n=8, F n=2
    "cmj::left propulsive work":                                  dict(mean_m=258.5226778,   sd_m=45.0064464,     mean_f=205.3084408,     sd_f=52.86115032),  # M n=8, F n=2
    "cmj::left time to peak braking force":                       dict(mean_m=0.4172836458,  sd_m=0.07590273651,  mean_f=0.3348524306,    sd_f=0.04302793868),  # M n=8, F n=2
    "cmj::left time to peak braking power":                       dict(mean_m=0.2234890625,  sd_m=0.02806985172,  mean_f=0.2219184028,    sd_f=0.03283872638),  # M n=8, F n=2
    "cmj::left time to peak eccentric force":                     dict(mean_m=0.5933532813,  sd_m=0.09045953272,  mean_f=0.4742621528,    sd_f=0.04130927637),  # M n=8, F n=2
    "cmj::left time to peak eccentric power":                     dict(mean_m=0.4922245313,  sd_m=0.2423243249,   mean_f=0.361328125,     sd_f=0.03112006407),  # M n=8, F n=2
    "cmj::left time to peak force":                               dict(mean_m=0.8538658764,  sd_m=0.3120423684,   mean_f=0.7254048611,    sd_f=0.2394498047),  # M n=29, F n=9
    "cmj::left time to peak landing force":                       dict(mean_m=0.07189125862, sd_m=0.04202302784,  mean_f=0.08003447531,   sd_f=0.02195853818),  # M n=29, F n=9
    "cmj::left time to peak power":                               dict(mean_m=0.9669489583,  sd_m=0.2809137267,   mean_f=0.766015625,     sd_f=0.0406954684),  # M n=8, F n=2
    "cmj::left time to peak propulsive force":                    dict(mean_m=0.09953614583, sd_m=0.1019105954,   mean_f=0.004383680556,  sd_f=0.0007979503607),  # M n=8, F n=2
    "cmj::left time to peak propulsive power":                    dict(mean_m=0.2758267187,  sd_m=0.04816709496,  mean_f=0.2828559028,    sd_f=0.0003069039849),  # M n=8, F n=2
    "cmj::min braking velocity":                                  dict(mean_m=-1.027709776,  sd_m=0.2842759805,   mean_f=-0.8670407878,   sd_f=0.2839944604),  # M n=29, F n=9
    "cmj::min eccentric velocity":                                dict(mean_m=-1.027709841,  sd_m=0.2842726153,   mean_f=-0.8670385656,   sd_f=0.2839971684),  # M n=29, F n=9
    "cmj::min unweight force":                                    dict(mean_m=312.2497115,   sd_m=141.1051045,    mean_f=327.5239163,     sd_f=135.1866525),  # M n=29, F n=9
    "cmj::net impulse":                                           dict(mean_m=164.4657961,   sd_m=16.05627938,    mean_f=113.2211603,     sd_f=22.62448594),  # M n=29, F n=9
    "cmj::net impulse sym. index":                                dict(mean_m=12.31875345,   sd_m=40.10628194,    mean_f=-15.26643591,    sd_f=34.08739487),  # M n=29, F n=9
    "cmj::p1 avg force":                                          dict(mean_m=1289.53473,    sd_m=162.2597342,    mean_f=1045.415809,     sd_f=182.9536584),  # M n=29, F n=9
    "cmj::p1 avg power":                                          dict(mean_m=915.8409014,   sd_m=130.4614444,    mean_f=783.0070294,     sd_f=232.0722758),  # M n=8, F n=2
    "cmj::p1 avg velocity":                                       dict(mean_m=0.7140333689,  sd_m=0.07568634974,  mean_f=0.7146046816,    sd_f=0.01677646645),  # M n=8, F n=2
    "cmj::p1 duration":                                           dict(mean_m=0.1729521245,  sd_m=0.04427769551,  mean_f=0.1446179321,    sd_f=0.03244562632),  # M n=29, F n=9
    "cmj::p1 impulse":                                            dict(mean_m=87.24913749,   sd_m=10.84936943,    mean_f=61.21776615,     sd_f=18.00410355),  # M n=29, F n=9
    "cmj::p1 impulse sym. index":                                 dict(mean_m=-1.412953359,  sd_m=4.744219513,    mean_f=-1.602807796,    sd_f=6.887496777),  # M n=29, F n=9
    "cmj::p1 p2 duration ratio":                                  dict(mean_m=0.8988788106,  sd_m=0.2384801222,   mean_f=0.7384779682,    sd_f=0.1915582663),  # M n=29, F n=9
    "cmj::p1 p2 force ratio":                                     dict(mean_m=1.130472776,   sd_m=0.1288010836,   mean_f=1.213125018,     sd_f=0.1269443336),  # M n=29, F n=9
    "cmj::p1 p2 power ratio":                                     dict(mean_m=0.447263422,   sd_m=0.07456424354,  mean_f=0.5043405673,    sd_f=0.007197135962),  # M n=8, F n=2
    "cmj::p1 p2 velocity ratio":                                  dict(mean_m=0.3677468245,  sd_m=0.02502367388,  mean_f=0.4189282903,    sd_f=0.005017653666),  # M n=8, F n=2
    "cmj::p1 peak force":                                         dict(mean_m=1440.278835,   sd_m=134.8921836,    mean_f=1401.098932,     sd_f=392.3407926),  # M n=8, F n=2
    "cmj::p1 peak power":                                         dict(mean_m=1654.617585,   sd_m=245.960098,     mean_f=1240.791639,     sd_f=354.5109874),  # M n=8, F n=2
    "cmj::p1 peak velocity":                                      dict(mean_m=1.337209111,   sd_m=0.1482785762,   mean_f=1.22920002,      sd_f=0.02029906159),  # M n=8, F n=2
    "cmj::p2 avg force":                                          dict(mean_m=1142.814526,   sd_m=86.80997013,    mean_f=862.9146226,     sd_f=126.5352965),  # M n=29, F n=9
    "cmj::p2 avg power":                                          dict(mean_m=2065.231833,   sd_m=240.4683651,    mean_f=1547.506196,     sd_f=434.8577888),  # M n=8, F n=2
    "cmj::p2 avg velocity":                                       dict(mean_m=1.939585071,   sd_m=0.1651074185,   mean_f=1.705742201,     sd_f=0.02010471008),  # M n=8, F n=2
    "cmj::p2 duration":                                           dict(mean_m=0.1954669933,  sd_m=0.02889055114,  mean_f=0.1979074537,    sd_f=0.02098032253),  # M n=29, F n=9
    "cmj::p2 impulse":                                            dict(mean_m=77.54797165,   sd_m=12.9410288,     mean_f=52.24889774,     sd_f=10.08749003),  # M n=29, F n=9
    "cmj::p2 impulse sym. index":                                 dict(mean_m=-0.09038651345, sd_m=3.404999452,    mean_f=-1.673079613,    sd_f=4.494772125),  # M n=29, F n=9
    "cmj::p2 peak force":                                         dict(mean_m=1376.416956,   sd_m=116.1898812,    mean_f=1173.460032,     sd_f=306.8251369),  # M n=8, F n=2
    "cmj::p2 peak power":                                         dict(mean_m=2798.944663,   sd_m=346.8617555,    mean_f=2166.277286,     sd_f=575.7801004),  # M n=8, F n=2
    "cmj::p2 peak velocity":                                      dict(mean_m=2.342688758,   sd_m=0.1946732181,   mean_f=2.047431665,     sd_f=0.01118202184),  # M n=8, F n=2
    "cmj::peak braking force":                                    dict(mean_m=1349.394586,   sd_m=235.2355874,    mean_f=1092.614445,     sd_f=272.7141497),  # M n=29, F n=9
    "cmj::peak braking force sym. index":                         dict(mean_m=2.558973998,   sd_m=3.73090485,     mean_f=3.050920212,     sd_f=5.399702395),  # M n=8, F n=2
    "cmj::peak braking power":                                    dict(mean_m=-924.5323678,  sd_m=357.8475091,    mean_f=-644.1984145,    sd_f=313.5037725),  # M n=29, F n=9
    "cmj::peak braking power sym. index":                         dict(mean_m=-1.898909933,  sd_m=4.516190746,    mean_f=5.424623908,     sd_f=0.7865242215),  # M n=8, F n=2
    "cmj::peak eccentric force":                                  dict(mean_m=1349.394586,   sd_m=235.2355874,    mean_f=1092.614445,     sd_f=272.7141497),  # M n=29, F n=9
    "cmj::peak eccentric force sym. index":                       dict(mean_m=2.134973998,   sd_m=3.53605827,     mean_f=3.050920212,     sd_f=5.399702395),  # M n=8, F n=2
    "cmj::peak eccentric power":                                  dict(mean_m=924.5323678,   sd_m=357.8475091,    mean_f=644.1984145,     sd_f=313.5037725),  # M n=29, F n=9
    "cmj::peak eccentric power sym. index":                       dict(mean_m=4.694343815,   sd_m=1.6215538,      mean_f=5.846122073,     sd_f=0.1904358006),  # M n=8, F n=2
    "cmj::peak force":                                            dict(mean_m=1492.09754,    sd_m=141.8698389,    mean_f=1177.921617,     sd_f=222.6899919),  # M n=29, F n=9
    "cmj::peak force sym. index":                                 dict(mean_m=0.09944346461, sd_m=3.001634489,    mean_f=-0.5501337137,   sd_f=4.824401845),  # M n=29, F n=9
    "cmj::peak force time":                                       dict(mean_m=1.450729286,   sd_m=0.2608200978,   mean_f=1.323524176,     sd_f=0.1919084695),  # M n=29, F n=9
    "cmj::peak landing force":                                    dict(mean_m=3777.227016,   sd_m=1078.088914,    mean_f=2112.745733,     sd_f=622.7518547),  # M n=29, F n=9
    "cmj::peak landing force sym. index":                         dict(mean_m=-7.101921475,  sd_m=13.33440449,    mean_f=-1.262591965,    sd_f=13.4014221),  # M n=29, F n=9
    "cmj::peak power":                                            dict(mean_m=2863.459342,   sd_m=379.0030317,    mean_f=1935.65773,      sd_f=363.9362813),  # M n=29, F n=9
    "cmj::peak propulsive force":                                 dict(mean_m=1485.104582,   sd_m=133.9265471,    mean_f=1176.216151,     sd_f=221.1706014),  # M n=29, F n=9
    "cmj::peak propulsive force sym. index":                      dict(mean_m=1.684014343,   sd_m=2.511784672,    mean_f=2.965603552,     sd_f=5.563799542),  # M n=8, F n=2
    "cmj::peak propulsive power":                                 dict(mean_m=2863.459342,   sd_m=379.0030317,    mean_f=1935.65773,      sd_f=363.9362813),  # M n=29, F n=9
    "cmj::peak propulsive power sym. index":                      dict(mean_m=-0.0008353913979, sd_m=3.242381909,    mean_f=1.081941574,     sd_f=2.369081846),  # M n=8, F n=2
    "cmj::peak propulsive velocity":                              dict(mean_m=2.334973826,   sd_m=0.2229957905,   mean_f=2.041741759,     sd_f=0.1939596909),  # M n=29, F n=9
    "cmj::peak velocity":                                         dict(mean_m=2.334973826,   sd_m=0.2229957905,   mean_f=2.041741759,     sd_f=0.1939596909),  # M n=29, F n=9
    "cmj::propulsive duration":                                   dict(mean_m=0.3684190182,  sd_m=0.05731218686,  mean_f=0.3425241821,    sd_f=0.03963099572),  # M n=29, F n=9
    "cmj::propulsive impulse":                                    dict(mean_m=164.7971768,   sd_m=16.06776581,    mean_f=113.4665343,     sd_f=22.6978104),  # M n=29, F n=9
    "cmj::propulsive impulse sym. index":                         dict(mean_m=-0.7343574697, sd_m=3.831668002,    mean_f=-1.653515466,    sd_f=5.456573687),  # M n=29, F n=9
    "cmj::propulsive rfd":                                        dict(mean_m=627.4015276,   sd_m=574.2010836,    mean_f=405.66345,       sd_f=53.32299308),  # M n=8, F n=2
    "cmj::propulsive rfd sym. index":                             dict(mean_m=7.719346434,   sd_m=34.70040224,    mean_f=1.253065318,     sd_f=2.107962938),  # M n=8, F n=2
    "cmj::propulsive work":                                       dict(mean_m=522.3632315,   sd_m=63.99433323,    mean_f=343.7922026,     sd_f=83.50341326),  # M n=29, F n=9
    "cmj::propulsive work sym. index":                            dict(mean_m=0.4608051619,  sd_m=3.441376095,    mean_f=1.972506773,     sd_f=4.648557886),  # M n=8, F n=2
    "cmj::rel. avg. deceleration force":                          dict(mean_m=None,          sd_m=None,           mean_f=15.87427097,     sd_f=1.069816078),  # M n=1, F n=2
    "cmj::rel. avg. propulsive force":                            dict(mean_m=16.30911424,   sd_m=1.232501603,    mean_f=15.21807087,     sd_f=0.03539760262),  # M n=8, F n=2
    "cmj::rel. min unweight force":                               dict(mean_m=0.4261309535,  sd_m=0.1987485229,   mean_f=0.5552595391,    sd_f=0.2193575548),  # M n=29, F n=9
    "cmj::rel. propulsive impulse":                               dict(mean_m=2.200408252,   sd_m=0.21236591,     mean_f=1.887447809,     sd_f=0.01657736222),  # M n=8, F n=2
    "cmj::relative force at min displacement":                    dict(mean_m=1.799172334,   sd_m=0.2650376744,   mean_f=1.814545162,     sd_f=0.364077975),  # M n=29, F n=9
    "cmj::relative peak force":                                   dict(mean_m=1.991848526,   sd_m=0.1531230236,   mean_f=2.08684534,      sd_f=0.01436433745),  # M n=12, F n=2
    "cmj::relative peak landing force":                           dict(mean_m=5.031938683,   sd_m=1.216449612,    mean_f=3.47600437,      sd_f=0.6808445505),  # M n=29, F n=9
    "cmj::relative peak power":                                   dict(mean_m=37.94557311,   sd_m=5.886946681,    mean_f=31.67241704,     sd_f=3.916174478),  # M n=29, F n=9
    "cmj::right avg braking force":                               dict(mean_m=422.3464371,   sd_m=42.13480552,    mean_f=378.7694092,     sd_f=111.0835289),  # M n=8, F n=2
    "cmj::right avg braking power":                               dict(mean_m=-329.4081431,  sd_m=65.91666411,    mean_f=-285.1442711,    sd_f=81.38112643),  # M n=8, F n=2
    "cmj::right avg eccentric force":                             dict(mean_m=372.0818249,   sd_m=35.60029314,    mean_f=329.4332879,     sd_f=79.21497799),  # M n=8, F n=2
    "cmj::right avg eccentric power":                             dict(mean_m=234.416259,    sd_m=54.34549627,    mean_f=207.0247579,     sd_f=49.5155858),  # M n=8, F n=2
    "cmj::right avg landing rfd":                                 dict(mean_m=47315.35915,   sd_m=49447.96655,    mean_f=13580.81027,     sd_f=10036.65119),  # M n=29, F n=9
    "cmj::right avg propulsive force":                            dict(mean_m=598.0257045,   sd_m=46.32604901,    mean_f=515.1920964,     sd_f=163.25252),  # M n=8, F n=2
    "cmj::right avg propulsive power":                            dict(mean_m=740.9502905,   sd_m=84.87137468,    mean_f=575.4268958,     sd_f=190.7766121),  # M n=8, F n=2
    "cmj::right avg rfd":                                         dict(mean_m=522.4862047,   sd_m=267.3513661,    mean_f=496.1501187,     sd_f=252.0165898),  # M n=29, F n=9
    "cmj::right braking impulse":                                 dict(mean_m=206.4369306,   sd_m=62.84026423,    mean_f=145.6630517,     sd_f=57.08765524),  # M n=29, F n=9
    "cmj::right braking rfd":                                     dict(mean_m=1265.779208,   sd_m=650.2592567,    mean_f=1177.932209,     sd_f=785.5599208),  # M n=29, F n=9
    "cmj::right braking work":                                    dict(mean_m=-138.0916621,  sd_m=34.99682721,    mean_f=-96.55680732,    sd_f=16.61491161),  # M n=8, F n=2
    "cmj::right decel rfd":                                       dict(mean_m=1327.319589,   sd_m=918.8676368,    mean_f=1387.666046,     sd_f=1121.603894),  # M n=29, F n=9
    "cmj::right eccentric impulse":                               dict(mean_m=264.6209966,   sd_m=79.62469274,    mean_f=192.7631967,     sd_f=61.3341186),  # M n=29, F n=9
    "cmj::right eccentric rfd":                                   dict(mean_m=569.0520197,   sd_m=210.8894466,    mean_f=792.6155111,     sd_f=422.8769872),  # M n=8, F n=2
    "cmj::right eccentric work":                                  dict(mean_m=144.6059983,   sd_m=35.39830599,    mean_f=99.51315655,     sd_f=16.12793869),  # M n=8, F n=2
    "cmj::right landing rfd 0-20ms":                              dict(mean_m=69603.22972,   sd_m=54873.65879,    mean_f=17317.99958,     sd_f=15925.73879),  # M n=12, F n=2
    "cmj::right landing rfd 0-40ms":                              dict(mean_m=25492.9032,    sd_m=10743.7721,     mean_f=22640.69611,     sd_f=23171.35107),  # M n=12, F n=2
    "cmj::right landing rfd 0-60ms":                              dict(mean_m=16737.22435,   sd_m=7943.182045,    mean_f=10067.75366,     sd_f=6823.858209),  # M n=12, F n=2
    "cmj::right landing rfd 0-80ms":                              dict(mean_m=9999.82919,    sd_m=3493.806909,    mean_f=7373.171844,     sd_f=2148.452527),  # M n=12, F n=2
    "cmj::right net impulse":                                     dict(mean_m=78.87797685,   sd_m=25.17190484,    mean_f=64.29478645,     sd_f=18.12653448),  # M n=29, F n=9
    "cmj::right p1 impulse":                                      dict(mean_m=109.6148065,   sd_m=17.66054844,    mean_f=75.90702096,     sd_f=22.59816068),  # M n=29, F n=9
    "cmj::right p2 impulse":                                      dict(mean_m=112.0198327,   sd_m=18.70359415,    mean_f=86.85821831,     sd_f=15.23013679),  # M n=29, F n=9
    "cmj::right peak braking force":                              dict(mean_m=694.0524601,   sd_m=87.86957678,    mean_f=685.9020269,     sd_f=227.0815205),  # M n=8, F n=2
    "cmj::right peak braking power":                              dict(mean_m=-525.7324823,  sd_m=119.9776617,    mean_f=-488.328648,     sd_f=171.416652),  # M n=8, F n=2
    "cmj::right peak eccentric force":                            dict(mean_m=700.8707934,   sd_m=80.1383252,     mean_f=685.9020269,     sd_f=227.0815205),  # M n=8, F n=2
    "cmj::right peak eccentric power":                            dict(mean_m=525.7324823,   sd_m=119.9776617,    mean_f=488.328648,      sd_f=171.416652),  # M n=8, F n=2
    "cmj::right peak force":                                      dict(mean_m=748.5582518,   sd_m=78.48392706,    mean_f=595.5619643,     sd_f=113.2795769),  # M n=29, F n=9
    "cmj::right peak landing force":                              dict(mean_m=2265.678922,   sd_m=711.8716288,    mean_f=1178.779035,     sd_f=397.8319278),  # M n=29, F n=9
    "cmj::right peak propulsive force":                           dict(mean_m=727.7126736,   sd_m=70.91806491,    mean_f=685.4219602,     sd_f=229.3539731),  # M n=8, F n=2
    "cmj::right peak propulsive power":                           dict(mean_m=1399.433282,   sd_m=172.4407767,    mean_f=1078.300057,     sd_f=310.0597506),  # M n=8, F n=2
    "cmj::right propulsive impulse":                              dict(mean_m=221.6346111,   sd_m=28.04408433,    mean_f=162.7652578,     sd_f=33.52112171),  # M n=29, F n=9
    "cmj::right propulsive rfd":                                  dict(mean_m=319.1386028,   sd_m=251.2413853,    mean_f=213.5665714,     sd_f=73.82800887),  # M n=8, F n=2
    "cmj::right propulsive work":                                 dict(mean_m=254.6085755,   sd_m=37.09514224,    mean_f=201.0002208,     sd_f=69.39521758),  # M n=8, F n=2
    "cmj::right time to peak braking force":                      dict(mean_m=0.4157790104,  sd_m=0.07900806724,  mean_f=0.3388454861,    sd_f=0.04130927637),  # M n=8, F n=2
    "cmj::right time to peak braking power":                      dict(mean_m=0.2261536458,  sd_m=0.03710622998,  mean_f=0.2076822917,    sd_f=0.01565210323),  # M n=8, F n=2
    "cmj::right time to peak eccentric force":                    dict(mean_m=0.5756598958,  sd_m=0.109881958,    mean_f=0.4782552083,    sd_f=0.03959061405),  # M n=8, F n=2
    "cmj::right time to peak eccentric power":                    dict(mean_m=0.4948895313,  sd_m=0.2176291589,   mean_f=0.3470920139,    sd_f=0.01393344091),  # M n=8, F n=2
    "cmj::right time to peak force":                              dict(mean_m=0.843210954,   sd_m=0.3117620227,   mean_f=0.7330439043,    sd_f=0.2246295767),  # M n=29, F n=9
    "cmj::right time to peak landing force":                      dict(mean_m=0.06402995402, sd_m=0.02562720534,  mean_f=0.08893770062,   sd_f=0.04377910153),  # M n=29, F n=9
    "cmj::right time to peak power":                              dict(mean_m=0.9676872917,  sd_m=0.2802176405,   mean_f=0.7646701389,    sd_f=0.03621467022),  # M n=8, F n=2
    "cmj::right time to peak propulsive force":                   dict(mean_m=0.1142080729,  sd_m=0.09312588373,  mean_f=0.003645833333,  sd_f=0.0007365695637),  # M n=8, F n=2
    "cmj::right time to peak propulsive power":                   dict(mean_m=0.2765658854,  sd_m=0.04794640133,  mean_f=0.2815104167,    sd_f=0.004787702164),  # M n=8, F n=2
    "cmj::rsi":                                                   dict(mean_m=0.4655333896,  sd_m=0.116537815,    mean_f=0.4206788719,    sd_f=0.0743810747),  # M n=29, F n=9
    "cmj::takeoff time":                                          dict(mean_m=1.593003307,   sd_m=0.2223768317,   mean_f=1.471364037,     sd_f=0.1521103405),  # M n=29, F n=9
    "cmj::takeoff velocity":                                      dict(mean_m=2.174174395,   sd_m=0.2329431446,   mean_f=1.847587753,     sd_f=0.2151245159),  # M n=29, F n=9
    "cmj::time to peak braking force":                            dict(mean_m=0.4174073437,  sd_m=0.07807126402,  mean_f=0.3368055556,    sd_f=0.0446852202),  # M n=8, F n=2
    "cmj::time to peak braking force sym. index":                 dict(mean_m=0.3456914935,  sd_m=1.304255477,    mean_f=-0.5979222442,   sd_f=0.3507734495),  # M n=8, F n=2
    "cmj::time to peak braking power":                            dict(mean_m=0.2247418229,  sd_m=0.03338815981,  mean_f=0.2199652778,    sd_f=0.03265458399),  # M n=8, F n=2
    "cmj::time to peak braking power sym. index":                 dict(mean_m=-0.2516729654, sd_m=7.988863601,    mean_f=3.600846884,     sd_f=4.671166473),  # M n=8, F n=2
    "cmj::time to peak eccentric force":                          dict(mean_m=0.6861413542,  sd_m=0.2643991257,   mean_f=0.4762152778,    sd_f=0.04296655788),  # M n=8, F n=2
    "cmj::time to peak eccentric force sym. index":               dict(mean_m=4.372125582,   sd_m=11.72870725,    mean_f=-0.3870434807,   sd_f=0.1732833594),  # M n=8, F n=2
    "cmj::time to peak eccentric power":                          dict(mean_m=0.4934758333,  sd_m=0.2383322459,   mean_f=0.359375,        sd_f=0.03093592168),  # M n=8, F n=2
    "cmj::time to peak eccentric power sym. index":               dict(mean_m=3.078681086,   sd_m=2.912921837,    mean_f=2.735649857,     sd_f=1.343937309),  # M n=8, F n=2
    "cmj::time to peak force":                                    dict(mean_m=0.8539130517,  sd_m=0.3211892731,   mean_f=0.7412229012,    sd_f=0.236115672),  # M n=29, F n=9
    "cmj::time to peak landing force":                            dict(mean_m=0.06340708333, sd_m=0.02419105889,  mean_f=0.07915689815,   sd_f=0.02115752605),  # M n=29, F n=9
    "cmj::time to peak landing force sym. index":                 dict(mean_m=1.409383718,   sd_m=7.513383979,    mean_f=-0.9499908358,   sd_f=14.78538538),  # M n=29, F n=9
    "cmj::time to peak power":                                    dict(mean_m=0.9958148132,  sd_m=0.2502286627,   mean_f=0.8978878241,    sd_f=0.1549580111),  # M n=29, F n=9
    "cmj::time to peak power sym. index":                         dict(mean_m=-0.04662714733, sd_m=0.2144025316,   mean_f=0.08358594397,   sd_f=0.2900826615),  # M n=8, F n=2
    "cmj::time to peak propulsive force":                         dict(mean_m=0.10957125,    sd_m=0.1204009108,   mean_f=0.004383680556,  sd_f=0.0007979503607),  # M n=8, F n=2
    "cmj::time to peak propulsive force sym. index":              dict(mean_m=-9.655991549,  sd_m=45.69565188,    mean_f=-10.39215686,    sd_f=24.12481959),  # M n=8, F n=2
    "cmj::time to peak propulsive power":                         dict(mean_m=0.2756998958,  sd_m=0.0478832957,   mean_f=0.2818142361,    sd_f=0.00325318224),  # M n=8, F n=2
    "cmj::time to peak propulsive power sym. index":              dict(mean_m=-0.1722264359, sd_m=0.6838811024,   mean_f=0.2792582954,    sd_f=0.8370434813),  # M n=8, F n=2
    "cmj::time to peak si":                                       dict(mean_m=0.6420877988,  sd_m=4.484594886,    mean_f=-0.5651274437,   sd_f=4.574337591),  # M n=29, F n=9
    "cmj::time to takeoff":                                       dict(mean_m=1.066920613,   sd_m=0.2512970284,   mean_f=0.9711606019,    sd_f=0.1566413797),  # M n=29, F n=9
    "cmj::unweighted duration":                                   dict(mean_m=0.1987277768,  sd_m=0.1260668881,   mean_f=0.2039926235,    sd_f=0.08503862972),  # M n=29, F n=9
    "cmj::velocity peak power":                                   dict(mean_m=2.121077683,   sd_m=0.1938733167,   mean_f=1.866034314,     sd_f=0.1795664321),  # M n=29, F n=9
    "cmrj::avg braking force sym. index":                         dict(mean_m=-0.3088876575, sd_m=3.592502577,    mean_f=3.8140556,       sd_f=2.686240877),  # M n=6, F n=2
    "cmrj::avg braking power sym. index":                         dict(mean_m=-0.07757401762, sd_m=4.092558211,    mean_f=3.608895016,     sd_f=1.497781692),  # M n=6, F n=2
    "cmrj::avg eccentric force":                                  dict(mean_m=745.2024462,   sd_m=61.67684596,    mean_f=672.5492218,     sd_f=183.9992838),  # M n=6, F n=2
    "cmrj::avg eccentric force sym. index":                       dict(mean_m=-1.281749032,  sd_m=2.927714875,    mean_f=2.331419615,     sd_f=3.315338603),  # M n=6, F n=2
    "cmrj::avg eccentric power":                                  dict(mean_m=424.3482687,   sd_m=155.7213472,    mean_f=398.6373447,     sd_f=114.297504),  # M n=6, F n=2
    "cmrj::avg eccentric power sym. index":                       dict(mean_m=4.013452489,   sd_m=1.458027551,    mean_f=3.594610554,     sd_f=1.186592359),  # M n=6, F n=2
    "cmrj::avg eccentric velocity":                               dict(mean_m=-0.5603169845, sd_m=0.2017579139,   mean_f=-0.591824741,    sd_f=0.008007610789),  # M n=6, F n=2
    "cmrj::avg landing rfd":                                      dict(mean_m=46654.36282,   sd_m=15068.37643,    mean_f=27118.89641,     sd_f=26125.5282),  # M n=6, F n=2
    "cmrj::avg landing rfd sym. index":                           dict(mean_m=-7.830044046,  sd_m=32.80982327,    mean_f=29.0682832,      sd_f=29.64891071),  # M n=6, F n=2
    "cmrj::avg propulsive force sym. index":                      dict(mean_m=0.03461328643, sd_m=3.101503743,    mean_f=0.4093706708,    sd_f=3.256677373),  # M n=6, F n=2
    "cmrj::avg propulsive power sym. index":                      dict(mean_m=0.02058444946, sd_m=3.54980517,     mean_f=-0.7533580212,   sd_f=1.569986963),  # M n=6, F n=2
    "cmrj::avg. braking force":                                   dict(mean_m=828.408005,    sd_m=62.74533796,    mean_f=820.4736485,     sd_f=227.3958308),  # M n=6, F n=2
    "cmrj::avg. braking power":                                   dict(mean_m=-565.1980275,  sd_m=222.4162261,    mean_f=-606.8308826,    sd_f=151.2804069),  # M n=6, F n=2
    "cmrj::avg. braking velocity":                                dict(mean_m=-0.7273061136, sd_m=0.2715899397,   mean_f=-0.8335998109,   sd_f=0.01549351713),  # M n=6, F n=2
    "cmrj::avg. deceleration force":                              dict(mean_m=None,          sd_m=None,           mean_f=1137.738705,     sd_f=362.7964781),  # M n=0, F n=2
    "cmrj::avg. propulsive force":                                dict(mean_m=1191.803085,   sd_m=79.94723483,    mean_f=1048.638002,     sd_f=311.4478299),  # M n=6, F n=2
    "cmrj::avg. propulsive power":                                dict(mean_m=1352.269387,   sd_m=162.5897949,    mean_f=1141.712241,     sd_f=316.4075901),  # M n=6, F n=2
    "cmrj::avg. propulsive velocity":                             dict(mean_m=1.224920086,   sd_m=0.1042580011,   mean_f=1.193854729,     sd_f=0.02159018112),  # M n=6, F n=2
    "cmrj::avg. rfd":                                             dict(mean_m=1422.53845,    sd_m=510.270933,     mean_f=1630.972951,     sd_f=744.6605561),  # M n=6, F n=2
    "cmrj::avg. rfd sym. index":                                  dict(mean_m=8.01165469,    sd_m=9.642430065,    mean_f=4.763746332,     sd_f=23.88025355),  # M n=6, F n=2
    "cmrj::body mass":                                            dict(mean_m=74.38937067,   sd_m=7.129559212,    mean_f=68.55915619,     sd_f=18.76786731),  # M n=7, F n=2
    "cmrj::body weight":                                          dict(mean_m=729.5103029,   sd_m=69.91759691,    mean_f=672.3356491,     sd_f=184.0499059),  # M n=7, F n=2
    "cmrj::body weight sd":                                       dict(mean_m=7.466551327,   sd_m=0.7568757819,   mean_f=7.114828229,     sd_f=0.01069144874),  # M n=6, F n=2
    "cmrj::braking duration":                                     dict(mean_m=1.512789097,   sd_m=2.693782936,    mean_f=0.3025,          sd_f=0.03800698949),  # M n=6, F n=2
    "cmrj::braking end time":                                     dict(mean_m=2.255371069,   sd_m=2.754702291,    mean_f=0.9977083333,    sd_f=0.062461099),  # M n=6, F n=2
    "cmrj::braking impulse":                                      dict(mean_m=41.85660976,   sd_m=13.64845903,    mean_f=42.7186467,      sd_f=8.434565299),  # M n=6, F n=2
    "cmrj::braking impulse sym. index":                           dict(mean_m=-0.308346674,  sd_m=3.594853303,    mean_f=3.817199304,     sd_f=2.689341014),  # M n=6, F n=2
    "cmrj::braking rfd":                                          dict(mean_m=2684.406741,   sd_m=1160.481336,    mean_f=4297.818497,     sd_f=2077.841507),  # M n=6, F n=2
    "cmrj::braking rfd sym. index":                               dict(mean_m=4.337816333,   sd_m=8.457715527,    mean_f=7.129621574,     sd_f=13.91074067),  # M n=6, F n=2
    "cmrj::braking work":                                         dict(mean_m=-244.8651879,  sd_m=81.33807114,    mean_f=-179.4672099,    sd_f=25.42453562),  # M n=6, F n=2
    "cmrj::braking work sym. index":                              dict(mean_m=-0.07757401762, sd_m=4.092558211,    mean_f=3.608895016,     sd_f=1.497781692),  # M n=6, F n=2
    "cmrj::contact time":                                         dict(mean_m=2.067635648,   sd_m=2.838635624,    mean_f=0.8251041667,    sd_f=0.1171145606),  # M n=6, F n=2
    "cmrj::decel rfd":                                            dict(mean_m=2824.931551,   sd_m=1538.256151,    mean_f=4181.508992,     sd_f=1716.62511),  # M n=6, F n=2
    "cmrj::decel rfd sym. index":                                 dict(mean_m=-8.432914167,  sd_m=24.51134879,    mean_f=5.17073792,      sd_f=11.06445273),  # M n=6, F n=2
    "cmrj::deceleration duration":                                dict(mean_m=None,          sd_m=None,           mean_f=0.179375,        sd_f=0.02474873734),  # M n=0, F n=2
    "cmrj::deceleration impulse":                                 dict(mean_m=None,          sd_m=None,           mean_f=80.17035699,     sd_f=21.54784022),  # M n=0, F n=2
    "cmrj::displacement depth":                                   dict(mean_m=42.61999224,   sd_m=15.50569679,    mean_f=28.82627168,     sd_f=4.865237852),  # M n=6, F n=2
    "cmrj::eccentric impulse":                                    dict(mean_m=0.3153287789,  sd_m=0.1074812478,   mean_f=0.2623219111,    sd_f=0.1456278115),  # M n=6, F n=2
    "cmrj::eccentric impulse sym. index":                         dict(mean_m=2.982993124,   sd_m=0.5653186637,   mean_f=2.854838825,     sd_f=2.588524193),  # M n=6, F n=2
    "cmrj::eccentric rfd":                                        dict(mean_m=1471.424949,   sd_m=489.4998227,    mean_f=1634.94027,      sd_f=747.7670222),  # M n=6, F n=2
    "cmrj::eccentric rfd sym. index":                             dict(mean_m=5.649901547,   sd_m=11.29597507,    mean_f=4.727775987,     sd_f=24.2419489),  # M n=6, F n=2
    "cmrj::eccentric work":                                       dict(mean_m=319.4705241,   sd_m=122.9976393,    mean_f=188.9110526,     sd_f=20.21700443),  # M n=6, F n=2
    "cmrj::eccentric work sym. index":                            dict(mean_m=4.013452489,   sd_m=1.458027551,    mean_f=3.594610554,     sd_f=1.186592359),  # M n=6, F n=2
    "cmrj::flight threshold":                                     dict(mean_m=4.164960048,   sd_m=0.4614540527,   mean_f=3.737347813,     sd_f=0.725421435),  # M n=7, F n=2
    "cmrj::flight time":                                          dict(mean_m=0.4323059491,  sd_m=0.02545299451,  mean_f=0.3892708333,    sd_f=0.004566731295),  # M n=6, F n=2
    "cmrj::force at min displacement":                            dict(mean_m=1416.604223,   sd_m=149.3786123,    mean_f=1387.090001,     sd_f=388.9621904),  # M n=6, F n=2
    "cmrj::force peak power":                                     dict(mean_m=1359.411868,   sd_m=160.8042825,    mean_f=1141.256541,     sd_f=329.4080168),  # M n=6, F n=2
    "cmrj::initiation threshold":                                 dict(mean_m=725.1571065,   sd_m=61.72240862,    mean_f=652.3356491,     sd_f=184.0499059),  # M n=6, F n=2
    "cmrj::jump height ft":                                       dict(mean_m=22.98643503,   sd_m=2.693924456,    mean_f=18.60226854,     sd_f=0.4229945192),  # M n=6, F n=2
    "cmrj::jump height ni":                                       dict(mean_m=19.99513985,   sd_m=3.240849513,    mean_f=17.08549122,     sd_f=0.3370317853),  # M n=6, F n=2
    "cmrj::jump momentum":                                        dict(mean_m=149.8019217,   sd_m=18.30803777,    mean_f=125.2302135,     sd_f=33.06667787),  # M n=6, F n=2
    "cmrj::jump start time":                                      dict(mean_m=0.5264740787,  sd_m=0.09705668695,  mean_f=0.5108333333,    sd_f=0.0288735269),  # M n=6, F n=2
    "cmrj::jump threshold time":                                  dict(mean_m=0.5264740787,  sd_m=0.09705668695,  mean_f=0.5108333333,    sd_f=0.0288735269),  # M n=6, F n=2
    "cmrj::landing peak force time":                              dict(mean_m=3.091936463,   sd_m=2.761826721,    mean_f=1.811458333,     sd_f=0.1207974085),  # M n=6, F n=2
    "cmrj::landing rfd 0-20ms":                                   dict(mean_m=55486.41809,   sd_m=20434.33849,    mean_f=39243.22863,     sd_f=11643.9254),  # M n=6, F n=2
    "cmrj::landing rfd 0-20ms sym. index":                        dict(mean_m=15.49846063,   sd_m=29.54773695,    mean_f=-2.912264783,    sd_f=39.64820093),  # M n=6, F n=2
    "cmrj::landing rfd 0-40ms":                                   dict(mean_m=61644.1529,    sd_m=34743.20936,    mean_f=47335.45187,     sd_f=38060.71174),  # M n=6, F n=2
    "cmrj::landing rfd 0-40ms sym. index":                        dict(mean_m=3.528711974,   sd_m=12.13115275,    mean_f=-8.614493976,    sd_f=11.92246478),  # M n=6, F n=2
    "cmrj::landing rfd 0-60ms":                                   dict(mean_m=60910.56241,   sd_m=15153.97766,    mean_f=48898.20116,     sd_f=42153.05113),  # M n=6, F n=2
    "cmrj::landing rfd 0-60ms sym. index":                        dict(mean_m=-6.62241504,   sd_m=15.93231695,    mean_f=-3.843487609,    sd_f=7.88448304),  # M n=6, F n=2
    "cmrj::landing rfd 0-80ms":                                   dict(mean_m=41867.89466,   sd_m=9963.972234,    mean_f=30730.74265,     sd_f=20406.94972),  # M n=6, F n=2
    "cmrj::landing rfd 0-80ms sym. index":                        dict(mean_m=0.7284973407,  sd_m=4.614949734,    mean_f=-2.633538334,    sd_f=9.617342622),  # M n=6, F n=2
    "cmrj::landing time":                                         dict(mean_m=3.026392481,   sd_m=2.758971518,    mean_f=1.725208333,     sd_f=0.08367430244),  # M n=6, F n=2
    "cmrj::left avg braking force":                               dict(mean_m=413.0823293,   sd_m=37.91177029,    mean_f=424.5168014,     sd_f=106.6922856),  # M n=6, F n=2
    "cmrj::left avg braking power":                               dict(mean_m=-281.4016782,  sd_m=112.9486085,    mean_f=-313.8646985,    sd_f=73.44697821),  # M n=6, F n=2
    "cmrj::left avg eccentric force":                             dict(mean_m=367.809926,    sd_m=31.50146763,    mean_f=345.6419805,     sd_f=105.2944474),  # M n=6, F n=2
    "cmrj::left avg eccentric power":                             dict(mean_m=210.5300296,   sd_m=78.42943177,    mean_f=205.1687498,     sd_f=59.21577144),  # M n=6, F n=2
    "cmrj::left avg landing rfd":                                 dict(mean_m=17997.75212,   sd_m=14616.73613,    mean_f=18441.97794,     sd_f=16818.24587),  # M n=6, F n=2
    "cmrj::left avg propulsive force":                            dict(mean_m=595.4456481,   sd_m=30.99294113,    mean_f=524.179748,      sd_f=139.1426963),  # M n=6, F n=2
    "cmrj::left avg propulsive power":                            dict(mean_m=675.2781111,   sd_m=69.34621266,    mean_f=565.9622459,     sd_f=147.7592519),  # M n=6, F n=2
    "cmrj::left avg rfd":                                         dict(mean_m=813.7434342,   sd_m=377.4107004,    mean_f=819.363595,      sd_f=200.5312893),  # M n=6, F n=2
    "cmrj::left braking impulse":                                 dict(mean_m=592.7732675,   sd_m=1029.677336,    mean_f=125.5419587,     sd_f=16.80952055),  # M n=6, F n=2
    "cmrj::left braking rfd":                                     dict(mean_m=1731.833603,   sd_m=523.5533047,    mean_f=2343.469108,     sd_f=885.9358398),  # M n=6, F n=2
    "cmrj::left braking work":                                    dict(mean_m=-124.7550571,  sd_m=37.92361462,    mean_f=-92.81466218,    sd_f=11.7568177),  # M n=6, F n=2
    "cmrj::left decel rfd":                                       dict(mean_m=1423.374912,   sd_m=822.3545027,    mean_f=2147.810466,     sd_f=664.6755811),  # M n=6, F n=2
    "cmrj::left eccentric impulse":                               dict(mean_m=648.9643228,   sd_m=1071.759565,    mean_f=163.3249036,     sd_f=19.68425224),  # M n=6, F n=2
    "cmrj::left eccentric rfd":                                   dict(mean_m=830.5184566,   sd_m=367.871118,     mean_f=820.1028198,     sd_f=199.4858675),  # M n=6, F n=2
    "cmrj::left eccentric work":                                  dict(mean_m=160.0163415,   sd_m=64.92929748,    mean_f=97.20126746,     sd_f=10.58387088),  # M n=6, F n=2
    "cmrj::left landing rfd 0-20ms":                              dict(mean_m=30340.2595,    sd_m=12926.90703,    mean_f=20710.50947,     sd_f=12897.68628),  # M n=6, F n=2
    "cmrj::left landing rfd 0-40ms":                              dict(mean_m=31301.73818,   sd_m=15704.1346,     mean_f=22981.34324,     sd_f=19429.11676),  # M n=6, F n=2
    "cmrj::left landing rfd 0-60ms":                              dict(mean_m=28447.69997,   sd_m=9553.703323,    mean_f=24684.33914,     sd_f=21791.81606),  # M n=6, F n=2
    "cmrj::left landing rfd 0-80ms":                              dict(mean_m=21271.9791,    sd_m=5970.677361,    mean_f=15528.40457,     sd_f=11326.51873),  # M n=6, F n=2
    "cmrj::left net impulse":                                     dict(mean_m=104.9158434,   sd_m=65.98433353,    mean_f=57.10281177,     sd_f=5.629766016),  # M n=6, F n=2
    "cmrj::left p1 impulse":                                      dict(mean_m=110.5855862,   sd_m=16.75125216,    mean_f=99.91955787,     sd_f=16.8724839),  # M n=6, F n=2
    "cmrj::left p2 impulse":                                      dict(mean_m=91.92704832,   sd_m=19.80874424,    mean_f=75.39362065,     sd_f=16.67005171),  # M n=6, F n=2
    "cmrj::left peak braking force":                              dict(mean_m=1048.101792,   sd_m=787.0112833,    mean_f=717.2083112,     sd_f=153.4680207),  # M n=6, F n=2
    "cmrj::left peak braking power":                              dict(mean_m=-1148.891276,  sd_m=1440.558702,    mean_f=-561.0637622,    sd_f=160.6872996),  # M n=6, F n=2
    "cmrj::left peak eccentric force":                            dict(mean_m=1048.101792,   sd_m=787.0112833,    mean_f=717.2083112,     sd_f=153.4680207),  # M n=6, F n=2
    "cmrj::left peak eccentric power":                            dict(mean_m=1148.891276,   sd_m=1440.558702,    mean_f=561.0637622,     sd_f=160.6872996),  # M n=6, F n=2
    "cmrj::left peak force":                                      dict(mean_m=1080.685941,   sd_m=780.7973544,    mean_f=717.9088212,     sd_f=152.47735),  # M n=6, F n=2
    "cmrj::left peak landing force":                              dict(mean_m=2654.593554,   sd_m=528.7005598,    mean_f=1785.272281,     sd_f=1201.191349),  # M n=6, F n=2
    "cmrj::left peak propulsive force":                           dict(mean_m=746.5212684,   sd_m=49.48664269,    mean_f=712.6184312,     sd_f=152.5529114),  # M n=6, F n=2
    "cmrj::left peak propulsive power":                           dict(mean_m=1299.878041,   sd_m=190.9595941,    mean_f=1031.238218,     sd_f=271.079739),  # M n=6, F n=2
    "cmrj::left propulsive impulse":                              dict(mean_m=202.5126484,   sd_m=35.32748091,    mean_f=175.3131785,     sd_f=33.54253561),  # M n=6, F n=2
    "cmrj::left propulsive rfd":                                  dict(mean_m=265.8264671,   sd_m=233.7238466,    mean_f=72.2252,         sd_f=22.88819798),  # M n=6, F n=2
    "cmrj::left propulsive work":                                 dict(mean_m=230.2508386,   sd_m=46.10162418,    mean_f=189.2891171,     sd_f=35.6687042),  # M n=6, F n=2
    "cmrj::left rebound avg braking force":                       dict(mean_m=1170.956154,   sd_m=314.5007278,    mean_f=946.2381704,     sd_f=608.8409338),  # M n=4, F n=2
    "cmrj::left rebound avg braking power":                       dict(mean_m=-1341.987776,  sd_m=160.9024468,    mean_f=-975.4425993,    sd_f=627.9190159),  # M n=4, F n=2
    "cmrj::left rebound avg propulsive force":                    dict(mean_m=1015.143452,   sd_m=323.3846422,    mean_f=676.019194,      sd_f=280.9268453),  # M n=4, F n=2
    "cmrj::left rebound avg propulsive power":                    dict(mean_m=1343.158544,   sd_m=454.4984905,    mean_f=698.8828256,     sd_f=230.5856557),  # M n=4, F n=2
    "cmrj::left rebound braking impulse":                         dict(mean_m=121.3265341,   sd_m=26.03922062,    mean_f=103.3852936,     sd_f=10.55201145),  # M n=4, F n=2
    "cmrj::left rebound braking rfd":                             dict(mean_m=32040.88033,   sd_m=19655.41495,    mean_f=25459.96713,     sd_f=21782.56823),  # M n=4, F n=2
    "cmrj::left rebound braking work":                            dict(mean_m=-148.8355644,  sd_m=59.28279016,    mean_f=-106.4100319,    sd_f=11.98183473),  # M n=4, F n=2
    "cmrj::left rebound p1 impulse":                              dict(mean_m=100.4520338,   sd_m=5.766050573,    mean_f=82.07366727,     sd_f=14.1332305),  # M n=4, F n=2
    "cmrj::left rebound p2 impulse":                              dict(mean_m=40.86634713,   sd_m=16.27769835,    mean_f=32.37129155,     sd_f=11.32391658),  # M n=4, F n=2
    "cmrj::left rebound peak braking force":                      dict(mean_m=1967.204878,   sd_m=669.5191085,    mean_f=1676.949411,     sd_f=1125.054036),  # M n=4, F n=2
    "cmrj::left rebound peak braking power":                      dict(mean_m=-2615.638628,  sd_m=410.8879429,    mean_f=-1960.237082,    sd_f=1145.573367),  # M n=4, F n=2
    "cmrj::left rebound peak propulsive force":                   dict(mean_m=1702.770472,   sd_m=741.876416,     mean_f=1327.887081,     sd_f=929.2381655),  # M n=4, F n=2
    "cmrj::left rebound peak propulsive power":                   dict(mean_m=2438.262082,   sd_m=1061.085581,    mean_f=1202.397733,     sd_f=456.8937349),  # M n=4, F n=2
    "cmrj::left rebound propulsive impulse":                      dict(mean_m=141.318381,    sd_m=13.61761999,    mean_f=114.4449588,     sd_f=2.809313922),  # M n=4, F n=2
    "cmrj::left rebound propulsive rfd":                          dict(mean_m=3615.025377,   sd_m=4042.065754,    mean_f=795.4923429,     sd_f=256.4950249),  # M n=4, F n=2
    "cmrj::left rebound propulsive work":                         dict(mean_m=191.258814,    sd_m=32.61510693,    mean_f=122.0086184,     sd_f=5.662014483),  # M n=4, F n=2
    "cmrj::left rebound time to peak braking force":              dict(mean_m=0.07693142361, sd_m=0.03309970504,  mean_f=0.08572916667,   sd_f=0.03432414167),  # M n=4, F n=2
    "cmrj::left rebound time to peak braking power":              dict(mean_m=0.05423177084, sd_m=0.0229938479,   mean_f=0.06864583333,   sd_f=0.02990472429),  # M n=4, F n=2
    "cmrj::left rebound time to peak propulsive force":           dict(mean_m=0.01163194444, sd_m=0.004272032916, mean_f=0.01020833333,   sd_f=0.01031197389),  # M n=4, F n=2
    "cmrj::left rebound time to peak propulsive power":           dict(mean_m=0.08786892361, sd_m=0.05645486914,  mean_f=0.1039583333,    sd_f=0.0727730729),  # M n=4, F n=2
    "cmrj::left time to peak braking force":                      dict(mean_m=0.4958623611,  sd_m=0.2476011052,   mean_f=0.2871875,       sd_f=0.04286834861),  # M n=6, F n=2
    "cmrj::left time to peak braking power":                      dict(mean_m=0.3628044444,  sd_m=0.2820358534,   mean_f=0.1753125,       sd_f=0.0195927504),  # M n=6, F n=2
    "cmrj::left time to peak eccentric force":                    dict(mean_m=0.7119065046,  sd_m=0.376510135,    mean_f=0.4715625,       sd_f=0.09619598502),  # M n=6, F n=2
    "cmrj::left time to peak eccentric power":                    dict(mean_m=0.5788481713,  sd_m=0.4144303895,   mean_f=0.3596875,       sd_f=0.07292038681),  # M n=6, F n=2
    "cmrj::left time to peak force":                              dict(mean_m=0.8080000463,  sd_m=0.3876352703,   mean_f=0.4740625,       sd_f=0.09973151893),  # M n=6, F n=2
    "cmrj::left time to peak landing force":                      dict(mean_m=0.4018518056,  sd_m=0.199285085,    mean_f=0.2282291667,    sd_f=0.0693848529),  # M n=6, F n=2
    "cmrj::left time to peak power":                              dict(mean_m=1.347467315,   sd_m=1.253649562,    mean_f=0.7564583333,    sd_f=0.1172618745),  # M n=6, F n=2
    "cmrj::left time to peak propulsive force":                   dict(mean_m=0.1323500926,  sd_m=0.1121526319,   mean_f=0.003229166667,  sd_f=0.002504336517),  # M n=6, F n=2
    "cmrj::left time to peak propulsive power":                   dict(mean_m=0.2665501852,  sd_m=0.04591363757,  mean_f=0.2695833333,    sd_f=0.02592724864),  # M n=6, F n=2
    "cmrj::min braking velocity":                                 dict(mean_m=-1.285192629,  sd_m=0.3013727812,   mean_f=-1.173852144,    sd_f=0.00487954258),  # M n=6, F n=2
    "cmrj::min eccentric velocity":                               dict(mean_m=-1.285193601,  sd_m=0.3013840202,   mean_f=-1.173852144,    sd_f=0.00487954258),  # M n=6, F n=2
    "cmrj::min unweight force":                                   dict(mean_m=263.1718471,   sd_m=59.56411356,    mean_f=154.3018313,     sd_f=82.35563438),  # M n=6, F n=2
    "cmrj::net impulse":                                          dict(mean_m=149.8019772,   sd_m=18.30803479,    mean_f=125.2302135,     sd_f=33.06667787),  # M n=6, F n=2
    "cmrj::net impulse sym. index":                               dict(mean_m=3.145018442,   sd_m=19.23381938,    mean_f=-4.471396856,    sd_f=34.13477069),  # M n=6, F n=2
    "cmrj::p1 avg force":                                         dict(mean_m=1306.137216,   sd_m=95.90401294,    mean_f=1180.210757,     sd_f=356.4849081),  # M n=6, F n=2
    "cmrj::p1 avg power":                                         dict(mean_m=840.9273079,   sd_m=158.7796528,    mean_f=783.6776202,     sd_f=213.3046746),  # M n=6, F n=2
    "cmrj::p1 avg velocity":                                      dict(mean_m=0.657416984,   sd_m=0.093581984,    mean_f=0.7071701849,    sd_f=0.02735061594),  # M n=6, F n=2
    "cmrj::p1 duration":                                          dict(mean_m=0.1699083102,  sd_m=0.02467463281,  mean_f=0.1694791667,    sd_f=0.01281631041),  # M n=6, F n=2
    "cmrj::p1 impulse":                                           dict(mean_m=93.57705347,   sd_m=12.14353699,    mean_f=84.53798884,     sd_f=22.25766576),  # M n=6, F n=2
    "cmrj::p1 impulse sym. index":                                dict(mean_m=0.02109588385, sd_m=2.961833887,    mean_f=1.99398061,      sd_f=6.071661274),  # M n=6, F n=2
    "cmrj::p1 p2 duration ratio":                                 dict(mean_m=1.006206652,   sd_m=0.002601308649, mean_f=1.004353371,     sd_f=0.001388367359),  # M n=6, F n=2
    "cmrj::p1 p2 force ratio":                                    dict(mean_m=1.227270761,   sd_m=0.1840590859,   mean_f=1.287429316,     sd_f=0.01308745823),  # M n=6, F n=2
    "cmrj::p1 p2 power ratio":                                    dict(mean_m=0.4548450736,  sd_m=0.1109585427,   mean_f=0.5231200164,    sd_f=0.00539041678),  # M n=6, F n=2
    "cmrj::p1 p2 velocity ratio":                                 dict(mean_m=0.3647725836,  sd_m=0.04022756272,  mean_f=0.4200847402,    sd_f=0.01241283566),  # M n=6, F n=2
    "cmrj::p1 peak force":                                        dict(mean_m=1440.234851,   sd_m=143.8799831,    mean_f=1388.765941,     sd_f=388.0632031),  # M n=6, F n=2
    "cmrj::p1 peak power":                                        dict(mean_m=1543.518464,   sd_m=250.9712008,    mean_f=1272.971527,     sd_f=404.7147706),  # M n=6, F n=2
    "cmrj::p1 peak velocity":                                     dict(mean_m=1.230887001,   sd_m=0.1631582026,   mean_f=1.231214224,     sd_f=0.01452797901),  # M n=6, F n=2
    "cmrj::p2 avg force":                                         dict(mean_m=1077.139593,   sd_m=119.4971591,    mean_f=916.3708585,     sd_f=266.2659331),  # M n=6, F n=2
    "cmrj::p2 avg power":                                         dict(mean_m=1868.087144,   sd_m=258.4187019,    mean_f=1502.15926,      sd_f=421.213322),  # M n=6, F n=2
    "cmrj::p2 avg velocity":                                      dict(mean_m=1.796055585,   sd_m=0.1376350536,   mean_f=1.682866017,     sd_f=0.01501390301),  # M n=6, F n=2
    "cmrj::p2 duration":                                          dict(mean_m=0.1688945139,  sd_m=0.02489243367,  mean_f=0.16875,         sd_f=0.01296362432),  # M n=6, F n=2
    "cmrj::p2 impulse":                                           dict(mean_m=56.54007199,   sd_m=14.82689349,    mean_f=40.95454662,     sd_f=10.95463992),  # M n=6, F n=2
    "cmrj::p2 impulse sym. index":                                dict(mean_m=0.06648964846, sd_m=3.602888156,    mean_f=-1.66240137,     sd_f=0.402300423),  # M n=6, F n=2
    "cmrj::p2 peak force":                                        dict(mean_m=1393.852775,   sd_m=132.4000611,    mean_f=1174.792561,     sd_f=348.0009371),  # M n=6, F n=2
    "cmrj::p2 peak power":                                        dict(mean_m=2612.754626,   sd_m=384.3160936,    mean_f=2091.90781,      sd_f=548.5093479),  # M n=6, F n=2
    "cmrj::p2 peak velocity":                                     dict(mean_m=2.153177166,   sd_m=0.1534029792,   mean_f=1.996156356,     sd_f=0.03962452295),  # M n=6, F n=2
    "cmrj::peak braking force":                                   dict(mean_m=1848.252701,   sd_m=974.8344228,    mean_f=1392.719681,     sd_f=390.5715372),  # M n=6, F n=2
    "cmrj::peak braking force sym. index":                        dict(mean_m=1.617360758,   sd_m=5.246393015,    mean_f=3.83696033,      sd_f=7.061904076),  # M n=6, F n=2
    "cmrj::peak braking power":                                   dict(mean_m=-1815.997038,  sd_m=1744.787877,    mean_f=-1069.084674,    sd_f=350.3224113),  # M n=6, F n=2
    "cmrj::peak braking power sym. index":                        dict(mean_m=3.319144898,   sd_m=7.648195329,    mean_f=5.209292923,     sd_f=4.236959753),  # M n=6, F n=2
    "cmrj::peak eccentric force":                                 dict(mean_m=1848.252701,   sd_m=974.8344228,    mean_f=1392.719681,     sd_f=390.5715372),  # M n=6, F n=2
    "cmrj::peak eccentric force sym. index":                      dict(mean_m=1.617360758,   sd_m=5.246393015,    mean_f=3.83696033,      sd_f=7.061904076),  # M n=6, F n=2
    "cmrj::peak eccentric power":                                 dict(mean_m=1815.997038,   sd_m=1744.787877,    mean_f=1069.084674,     sd_f=350.3224113),  # M n=6, F n=2
    "cmrj::peak eccentric power sym. index":                      dict(mean_m=6.708693761,   sd_m=5.195771045,    mean_f=5.883013561,     sd_f=3.284174889),  # M n=6, F n=2
    "cmrj::peak force":                                           dict(mean_m=1905.988382,   sd_m=954.0549824,    mean_f=1394.395621,     sd_f=389.6725499),  # M n=6, F n=2
    "cmrj::peak force sym. index":                                dict(mean_m=1.979123419,   sd_m=5.128328473,    mean_f=3.772319565,     sd_f=7.084454836),  # M n=6, F n=2
    "cmrj::peak force time":                                      dict(mean_m=1.468198037,   sd_m=0.4781538224,   mean_f=1.185729167,     sd_f=0.1831111935),  # M n=6, F n=2
    "cmrj::peak landing force":                                   dict(mean_m=4673.736133,   sd_m=707.5679653,    mean_f=3334.742061,     sd_f=2477.705927),  # M n=6, F n=2
    "cmrj::peak landing force sym. index":                        dict(mean_m=0.824024308,   sd_m=6.041559757,    mean_f=1.219331396,     sd_f=1.943881625),  # M n=6, F n=2
    "cmrj::peak power":                                           dict(mean_m=2640.148376,   sd_m=390.7757078,    mean_f=2091.90781,      sd_f=548.5093479),  # M n=6, F n=2
    "cmrj::peak propulsive force":                                dict(mean_m=1489.77021,    sd_m=114.0745574,    mean_f=1388.765941,     sd_f=388.0632031),  # M n=6, F n=2
    "cmrj::peak propulsive force sym. index":                     dict(mean_m=0.1788659621,  sd_m=2.40485256,     mean_f=3.515123638,     sd_f=6.918600574),  # M n=6, F n=2
    "cmrj::peak propulsive power":                                dict(mean_m=2612.754626,   sd_m=384.3160936,    mean_f=2091.90781,      sd_f=548.5093479),  # M n=6, F n=2
    "cmrj::peak propulsive power sym. index":                     dict(mean_m=-0.69975264,   sd_m=3.087773021,    mean_f=-1.968118816,    sd_f=0.7227929537),  # M n=6, F n=2
    "cmrj::peak propulsive velocity":                             dict(mean_m=2.153179249,   sd_m=0.1534052335,   mean_f=1.996156356,     sd_f=0.03962452295),  # M n=6, F n=2
    "cmrj::peak velocity":                                        dict(mean_m=2.160720499,   sd_m=0.1564670577,   mean_f=1.996156356,     sd_f=0.03962452295),  # M n=6, F n=2
    "cmrj::propulsive duration":                                  dict(mean_m=0.3388024074,  sd_m=0.04956628992,  mean_f=0.3382291667,    sd_f=0.02577993473),  # M n=6, F n=2
    "cmrj::propulsive impulse":                                   dict(mean_m=150.1172088,   sd_m=18.26653603,    mean_f=125.4925355,     sd_f=33.21230568),  # M n=6, F n=2
    "cmrj::propulsive impulse sym. index":                        dict(mean_m=0.03517169658, sd_m=3.102075871,    mean_f=0.4039518715,    sd_f=3.247290656),  # M n=6, F n=2
    "cmrj::propulsive rfd":                                       dict(mean_m=438.0649602,   sd_m=298.7413223,    mean_f=193.1990905,     sd_f=78.67138451),  # M n=6, F n=2
    "cmrj::propulsive rfd sym. index":                            dict(mean_m=-7.035622744,  sd_m=39.24234508,    mean_f=-57.48579423,    sd_f=9.077759427),  # M n=6, F n=2
    "cmrj::propulsive work":                                      dict(mean_m=459.8909142,   sd_m=91.03058,       mean_f=381.9164751,     sd_f=77.87214209),  # M n=6, F n=2
    "cmrj::propulsive work sym. index":                           dict(mean_m=0.02058444946, sd_m=3.54980517,     mean_f=-0.7533580212,   sd_f=1.569986963),  # M n=6, F n=2
    "cmrj::rebound avg braking force":                            dict(mean_m=2238.890428,   sd_m=554.6517625,    mean_f=1871.243673,     sd_f=1118.659066),  # M n=7, F n=2
    "cmrj::rebound avg braking force sym. index":                 dict(mean_m=1.519861111,   sd_m=11.88981246,    mean_f=None,            sd_f=None),  # M n=3, F n=0
    "cmrj::rebound avg braking force symmetry index":             dict(mean_m=0.0800990813,  sd_m=6.407656361,    mean_f=-1.163822245,    sd_f=6.571956646),  # M n=4, F n=2
    "cmrj::rebound avg braking power":                            dict(mean_m=-2525.626272,  sd_m=444.3008141,    mean_f=-1926.355737,    sd_f=1113.012289),  # M n=7, F n=2
    "cmrj::rebound avg braking power sym. index":                 dict(mean_m=3.825388889,   sd_m=15.47802655,    mean_f=None,            sd_f=None),  # M n=3, F n=0
    "cmrj::rebound avg braking power symmetry index":             dict(mean_m=0.483443083,   sd_m=7.71923823,     mean_f=-1.897986817,    sd_f=9.205533883),  # M n=4, F n=2
    "cmrj::rebound avg braking velocity":                         dict(mean_m=-1.412780138,  sd_m=0.1391777493,   mean_f=-1.251688191,    sd_f=0.08536875011),  # M n=7, F n=2
    "cmrj::rebound avg propulsive force":                         dict(mean_m=1837.752056,   sd_m=470.3142235,    mean_f=1365.332839,     sd_f=561.8041211),  # M n=7, F n=2
    "cmrj::rebound avg propulsive force sym. index":              dict(mean_m=0.8807222222,  sd_m=3.875223658,    mean_f=None,            sd_f=None),  # M n=3, F n=0
    "cmrj::rebound avg propulsive force symmetry index":          dict(mean_m=0.7461999492,  sd_m=3.201563802,    mean_f=-1.088120828,    sd_f=0.5205222572),  # M n=4, F n=2
    "cmrj::rebound avg propulsive power":                         dict(mean_m=2262.188709,   sd_m=801.1880494,    mean_f=1440.805101,     sd_f=489.7617684),  # M n=7, F n=2
    "cmrj::rebound avg propulsive power sym. index":              dict(mean_m=1.544,         sd_m=3.353302402,    mean_f=None,            sd_f=None),  # M n=3, F n=0
    "cmrj::rebound avg propulsive power symmetry index":          dict(mean_m=0.3744797279,  sd_m=3.437854629,    mean_f=-2.835068886,    sd_f=0.7004582941),  # M n=4, F n=2
    "cmrj::rebound avg propulsive velocity":                      dict(mean_m=1.513551362,   sd_m=0.2113101643,   mean_f=1.294142937,     sd_f=0.01631887293),  # M n=7, F n=2
    "cmrj::rebound braking impulse":                              dict(mean_m=152.659277,    sd_m=18.54386594,    mean_f=125.210778,      sd_f=32.85586675),  # M n=7, F n=2
    "cmrj::rebound braking impulse sym. index":                   dict(mean_m=1.523916667,   sd_m=11.94148496,    mean_f=None,            sd_f=None),  # M n=3, F n=0
    "cmrj::rebound braking impulse symmetry index":               dict(mean_m=0.08465209858, sd_m=6.430753675,    mean_f=-1.17707767,     sd_f=6.570941582),  # M n=4, F n=2
    "cmrj::rebound braking rfd":                                  dict(mean_m=64940.23579,   sd_m=30897.03695,    mean_f=49048.49367,     sd_f=46586.98797),  # M n=7, F n=2
    "cmrj::rebound braking rfd sym. index":                       dict(mean_m=-2.94125,      sd_m=22.32402322,    mean_f=None,            sd_f=None),  # M n=3, F n=0
    "cmrj::rebound braking rfd symmetry index":                   dict(mean_m=0.7830763637,  sd_m=4.407586831,    mean_f=1.182326175,     sd_f=2.293401415),  # M n=4, F n=2
    "cmrj::rebound braking work":                                 dict(mean_m=-274.5206429,  sd_m=87.77027328,    mean_f=-217.5041453,    sd_f=1.797045422),  # M n=7, F n=2
    "cmrj::rebound braking work sym. index":                      dict(mean_m=3.825388889,   sd_m=15.47802655,    mean_f=None,            sd_f=None),  # M n=3, F n=0
    "cmrj::rebound braking work symmetry index":                  dict(mean_m=0.483443083,   sd_m=7.71923823,     mean_f=-1.897986817,    sd_f=9.205533883),  # M n=4, F n=2
    "cmrj::rebound flight time":                                  dict(mean_m=0.401487619,   sd_m=0.07644822071,  mean_f=0.3305208333,    sd_f=0.002798964342),  # M n=7, F n=2
    "cmrj::rebound force at min displacement":                    dict(mean_m=3095.32435,    sd_m=985.3102892,    mean_f=2540.255791,     sd_f=1721.833229),  # M n=7, F n=2
    "cmrj::rebound jump momentum":                                dict(mean_m=149.9675685,   sd_m=27.69872291,    mean_f=113.9653942,     sd_f=19.08844472),  # M n=7, F n=2
    "cmrj::rebound min braking velocity":                         dict(mean_m=-2.135600443,  sd_m=0.2740745351,   mean_f=-1.903544387,    sd_f=0.03705608462),  # M n=7, F n=2
    "cmrj::rebound p1 avg force":                                 dict(mean_m=2718.013053,   sd_m=834.9939119,    mean_f=1974.086138,     sd_f=1057.642033),  # M n=7, F n=2
    "cmrj::rebound p1 avg power":                                 dict(mean_m=2542.696556,   sd_m=1131.092216,    mean_f=1565.766672,     sd_f=909.5610714),  # M n=7, F n=2
    "cmrj::rebound p1 avg velocity":                              dict(mean_m=0.9644465406,  sd_m=0.1258163481,   mean_f=0.8356238453,    sd_f=0.07888084516),  # M n=7, F n=2
    "cmrj::rebound p1 duration":                                  dict(mean_m=0.07308998016, sd_m=0.02250662841,  mean_f=0.09270833333,   sd_f=0.03564996688),  # M n=7, F n=2
    "cmrj::rebound p1 impulse":                                   dict(mean_m=132.7435198,   sd_m=19.80939656,    mean_f=103.8886011,     sd_f=33.09072264),  # M n=7, F n=2
    "cmrj::rebound p1 impulse sym. index":                        dict(mean_m=0.0145,        sd_m=4.279990975,    mean_f=None,            sd_f=None),  # M n=3, F n=0
    "cmrj::rebound p1 impulse symmetry index":                    dict(mean_m=1.354028851,   sd_m=3.752726779,    mean_f=0.7701815582,    sd_f=1.395263139),  # M n=4, F n=2
    "cmrj::rebound p1 p2 duration ratio":                         dict(mean_m=1.009457835,   sd_m=0.006062904628, mean_f=1.007281024,     sd_f=0.007899950835),  # M n=7, F n=2
    "cmrj::rebound p1 p2 force ratio":                            dict(mean_m=2.925485969,   sd_m=0.7480187429,   mean_f=2.645137288,     sd_f=1.298666179),  # M n=7, F n=2
    "cmrj::rebound p1 p2 power ratio":                            dict(mean_m=1.335047095,   sd_m=0.3877067481,   mean_f=1.22577991,      sd_f=0.7067700367),  # M n=7, F n=2
    "cmrj::rebound p1 p2 velocity ratio":                         dict(mean_m=0.4706889519,  sd_m=0.03893895749,  mean_f=0.4810687934,    sd_f=0.07920995588),  # M n=7, F n=2
    "cmrj::rebound p1 peak force":                                dict(mean_m=3159.161933,   sd_m=993.4093263,    mean_f=2555.590801,     sd_f=1736.801223),  # M n=7, F n=2
    "cmrj::rebound p1 peak power":                                dict(mean_m=3960.307603,   sd_m=1686.00037,     mean_f=2315.870629,     sd_f=1076.941939),  # M n=7, F n=2
    "cmrj::rebound p1 peak velocity":                             dict(mean_m=1.786621688,   sd_m=0.2315575272,   mean_f=1.505922879,     sd_f=0.06753001656),  # M n=7, F n=2
    "cmrj::rebound p2 avg force":                                 dict(mean_m=953.5858118,   sd_m=190.2085731,    mean_f=749.8368667,     sd_f=55.81711488),  # M n=7, F n=2
    "cmrj::rebound p2 avg power":                                 dict(mean_m=2005.885283,   sd_m=642.2250738,    mean_f=1322.20437,      sd_f=72.88858674),  # M n=7, F n=2
    "cmrj::rebound p2 avg velocity":                              dict(mean_m=2.071923564,   sd_m=0.3139911221,   mean_f=1.758571303,     sd_f=0.1062622077),  # M n=7, F n=2
    "cmrj::rebound p2 duration":                                  dict(mean_m=0.07244551587, sd_m=0.0225200035,   mean_f=0.0921875,       sd_f=0.03609190862),  # M n=7, F n=2
    "cmrj::rebound p2 impulse":                                   dict(mean_m=17.27282401,   sd_m=16.29971116,    mean_f=10.09622863,     sd_f=13.79146681),  # M n=7, F n=2
    "cmrj::rebound p2 impulse sym. index":                        dict(mean_m=4.056055556,   sd_m=2.331789193,    mean_f=None,            sd_f=None),  # M n=3, F n=0
    "cmrj::rebound p2 impulse symmetry index":                    dict(mean_m=-2.058094061,  sd_m=4.624656679,    mean_f=-6.923269835,    sd_f=4.701931034),  # M n=4, F n=2
    "cmrj::rebound p2 peak force":                                dict(mean_m=2100.901602,   sd_m=628.4161798,    mean_f=1416.782791,     sd_f=496.6512298),  # M n=7, F n=2
    "cmrj::rebound p2 peak power":                                dict(mean_m=3950.56086,    sd_m=1667.828947,    mean_f=2289.080622,     sd_f=744.4962801),  # M n=7, F n=2
    "cmrj::rebound p2 peak velocity":                             dict(mean_m=2.195411171,   sd_m=0.358089958,    mean_f=1.882269537,     sd_f=0.1766588513),  # M n=7, F n=2
    "cmrj::rebound peak braking force":                           dict(mean_m=4075.878594,   sd_m=1042.177487,    mean_f=3209.696391,     sd_f=2338.275203),  # M n=7, F n=2
    "cmrj::rebound peak braking force sym. index":                dict(mean_m=-0.8921666667, sd_m=13.2299212,     mean_f=None,            sd_f=None),  # M n=3, F n=0
    "cmrj::rebound peak braking force symmetry index":            dict(mean_m=-0.8177766325, sd_m=4.623914525,    mean_f=2.079964014,     sd_f=1.182255032),  # M n=4, F n=2
    "cmrj::rebound peak braking power":                           dict(mean_m=-5382.585512,  sd_m=1067.027535,    mean_f=-3906.980448,    sd_f=2400.955617),  # M n=7, F n=2
    "cmrj::rebound peak braking power sym. index":                dict(mean_m=1.417555556,   sd_m=24.65876549,    mean_f=None,            sd_f=None),  # M n=3, F n=0
    "cmrj::rebound peak braking power symmetry index":            dict(mean_m=-0.5238387731, sd_m=6.887096291,    mean_f=-2.849744062,    sd_f=1.110986598),  # M n=4, F n=2
    "cmrj::rebound peak propulsive force":                        dict(mean_m=3159.161933,   sd_m=993.4093263,    mean_f=2555.590801,     sd_f=1736.801223),  # M n=7, F n=2
    "cmrj::rebound peak propulsive force sym. index":             dict(mean_m=-0.02286111111, sd_m=5.105193085,    mean_f=None,            sd_f=None),  # M n=3, F n=0
    "cmrj::rebound peak propulsive force symmetry index":         dict(mean_m=0.344585781,   sd_m=3.53005876,     mean_f=2.007597699,     sd_f=3.774265644),  # M n=4, F n=2
    "cmrj::rebound peak propulsive power":                        dict(mean_m=4037.894842,   sd_m=1665.889404,    mean_f=2420.012915,     sd_f=929.6625052),  # M n=7, F n=2
    "cmrj::rebound peak propulsive power sym. index":             dict(mean_m=0.08588888889, sd_m=3.272947811,    mean_f=None,            sd_f=None),  # M n=3, F n=0
    "cmrj::rebound peak propulsive power symmetry index":         dict(mean_m=0.5908863812,  sd_m=4.05059787,     mean_f=-0.7799195532,   sd_f=0.09507459805),  # M n=4, F n=2
    "cmrj::rebound peak propulsive velocity":                     dict(mean_m=2.195410933,   sd_m=0.3580885501,   mean_f=1.882269537,     sd_f=0.1766588513),  # M n=7, F n=2
    "cmrj::rebound propulsive impulse sym. index":                dict(mean_m=0.8853333333,  sd_m=3.869679132,    mean_f=None,            sd_f=None),  # M n=3, F n=0
    "cmrj::rebound propulsive impulse symmetry index":            dict(mean_m=0.7534139472,  sd_m=3.209751882,    mean_f=-1.110290113,    sd_f=0.4899375288),  # M n=4, F n=2
    "cmrj::rebound propulsive rfd":                               dict(mean_m=7223.507673,   sd_m=6793.454715,    mean_f=819.4482246,     sd_f=796.0571026),  # M n=7, F n=2
    "cmrj::rebound propulsive rfd sym. index":                    dict(mean_m=-13.61311111,  sd_m=34.12883968,    mean_f=None,            sd_f=None),  # M n=3, F n=0
    "cmrj::rebound propulsive rfd symmetry index":                dict(mean_m=6.96657416,    sd_m=32.81808668,    mean_f=8.629531534,     sd_f=6.867491878),  # M n=4, F n=2
    "cmrj::rebound propulsive work":                              dict(mean_m=318.2070629,   sd_m=90.30968895,    mean_f=251.1306166,     sd_f=8.767066259),  # M n=7, F n=2
    "cmrj::rebound propulsive work sym. index":                   dict(mean_m=1.544,         sd_m=3.353302402,    mean_f=None,            sd_f=None),  # M n=3, F n=0
    "cmrj::rebound propulsive work symmetry index":               dict(mean_m=0.3744797279,  sd_m=3.437854629,    mean_f=-2.835068886,    sd_f=0.7004582941),  # M n=4, F n=2
    "cmrj::rebound relative force at min displacement":           dict(mean_m=4.227120748,   sd_m=1.258667655,    mean_f=3.561181284,     sd_f=1.586141967),  # M n=7, F n=2
    "cmrj::rebound rsi":                                          dict(mean_m=1.680766965,   sd_m=0.5689898991,   mean_f=1.177308078,     sd_f=0.558871692),  # M n=7, F n=2
    "cmrj::rebound time to peak braking force":                   dict(mean_m=0.07502458334, sd_m=0.02921576574,  mean_f=0.08625,         sd_f=0.03712310601),  # M n=7, F n=2
    "cmrj::rebound time to peak braking force sym. index":        dict(mean_m=2.376416667,   sd_m=10.11140768,    mean_f=None,            sd_f=None),  # M n=3, F n=0
    "cmrj::rebound time to peak braking force symmetry index":    dict(mean_m=-1.240628786,  sd_m=2.432251218,    mean_f=0.7109230868,    sd_f=1.430107762),  # M n=4, F n=2
    "cmrj::rebound time to peak braking power":                   dict(mean_m=0.05447646825, sd_m=0.01457310945,  mean_f=0.0621875,       sd_f=0.01988737822),  # M n=7, F n=2
    "cmrj::rebound time to peak braking power sym. index":        dict(mean_m=1.197277778,   sd_m=16.25835877,    mean_f=None,            sd_f=None),  # M n=3, F n=0
    "cmrj::rebound time to peak braking power symmetry index":    dict(mean_m=12.04106705,   sd_m=15.90642192,    mean_f=8.565439931,     sd_f=13.49324434),  # M n=4, F n=2
    "cmrj::rebound time to peak propulsive force":                dict(mean_m=0.007216865079, sd_m=0.00513525786,  mean_f=0.0078125,       sd_f=0.005745242597),  # M n=7, F n=2
    "cmrj::rebound time to peak propulsive force sym. index":     dict(mean_m=-13.61619444,  sd_m=17.96297738,    mean_f=None,            sd_f=None),  # M n=3, F n=0
    "cmrj::rebound time to peak propulsive force symmetry index": dict(mean_m=11.66895604,   sd_m=27.87502348,    mean_f=-4.949494949,    sd_f=0.7142492739),  # M n=4, F n=2
    "cmrj::rebound time to peak propulsive power":                dict(mean_m=0.07590563492, sd_m=0.04237022584,  mean_f=0.1055208333,    sd_f=0.07292038681),  # M n=7, F n=2
    "cmrj::rebound time to peak propulsive power sym. index":     dict(mean_m=1.483027778,   sd_m=1.841713956,    mean_f=None,            sd_f=None),  # M n=3, F n=0
    "cmrj::rebound time to peak propulsive power symmetry index": dict(mean_m=-1.249358937,  sd_m=2.615173022,    mean_f=-2.644777553,    sd_f=1.698595862),  # M n=4, F n=2
    "cmrj::rebound time to takeoff":                              dict(mean_m=0.2584947024,  sd_m=0.09223160583,  mean_f=0.32125,         sd_f=0.1490816797),  # M n=7, F n=2
    "cmrj::rel. avg. deceleration force":                         dict(mean_m=None,          sd_m=None,           mean_f=16.4881946,      sd_f=0.7781702767),  # M n=0, F n=2
    "cmrj::rel. avg. propulsive force":                           dict(mean_m=15.72244346,   sd_m=0.9210749415,   mean_f=15.2447312,      sd_f=0.3694958554),  # M n=6, F n=2
    "cmrj::rel. min unweight force":                              dict(mean_m=0.3528211431,  sd_m=0.07594130792,  mean_f=0.2558503476,    sd_f=0.1925547241),  # M n=6, F n=2
    "cmrj::rel. propulsive impulse":                              dict(mean_m=1.974121576,   sd_m=0.1596148872,   mean_f=1.832795629,     sd_f=0.01728927118),  # M n=6, F n=2
    "cmrj::relative force at min displacement":                   dict(mean_m=1.907142944,   sd_m=0.2112626581,   mean_f=2.061111659,     sd_f=0.01428476784),  # M n=6, F n=2
    "cmrj::relative peak force":                                  dict(mean_m=2.565139865,   sd_m=1.28302465,     mean_f=2.072251468,     sd_f=0.01229284919),  # M n=6, F n=2
    "cmrj::relative peak landing force":                          dict(mean_m=6.261720101,   sd_m=0.6896387198,   mean_f=4.629053972,     sd_f=2.418086935),  # M n=6, F n=2
    "cmrj::relative peak power":                                  dict(mean_m=34.65790787,   sd_m=3.556905258,    mean_f=30.5623699,      sd_f=0.3660205843),  # M n=6, F n=2
    "cmrj::right avg braking force":                              dict(mean_m=415.3248423,   sd_m=31.08320384,    mean_f=395.9568471,     sd_f=120.7035452),  # M n=6, F n=2
    "cmrj::right avg braking power":                              dict(mean_m=-283.7959326,  sd_m=110.7130694,    mean_f=-292.966184,     sd_f=77.83342873),  # M n=6, F n=2
    "cmrj::right avg eccentric force":                            dict(mean_m=377.3925202,   sd_m=33.82319051,    mean_f=326.9072413,     sd_f=78.70483643),  # M n=6, F n=2
    "cmrj::right avg eccentric power":                            dict(mean_m=213.8176835,   sd_m=78.09577377,    mean_f=193.468595,      sd_f=55.08173252),  # M n=6, F n=2
    "cmrj::right avg landing rfd":                                dict(mean_m=20344.22064,   sd_m=6371.738834,    mean_f=8024.805477,     sd_f=5104.699476),  # M n=6, F n=2
    "cmrj::right avg propulsive force":                           dict(mean_m=596.356881,    sd_m=54.23683163,    mean_f=524.458254,      sd_f=172.3051336),  # M n=6, F n=2
    "cmrj::right avg propulsive power":                           dict(mean_m=676.9911372,   sd_m=98.21337801,    mean_f=575.7499951,     sd_f=168.6483382),  # M n=6, F n=2
    "cmrj::right avg rfd":                                        dict(mean_m=669.5096999,   sd_m=280.4044578,    mean_f=827.2136504,     sd_f=557.2607596),  # M n=6, F n=2
    "cmrj::right braking impulse":                                dict(mean_m=575.962928,    sd_m=983.7828199,    mean_f=117.0508724,     sd_f=21.7451036),  # M n=6, F n=2
    "cmrj::right braking rfd":                                    dict(mean_m=1562.146337,   sd_m=436.3974703,    mean_f=2163.756559,     sd_f=1337.534285),  # M n=6, F n=2
    "cmrj::right braking work":                                   dict(mean_m=-120.1097141,  sd_m=44.76622825,    mean_f=-86.65254772,    sd_f=13.66771792),  # M n=6, F n=2
    "cmrj::right decel rfd":                                      dict(mean_m=1401.557055,   sd_m=723.4389477,    mean_f=2033.698525,     sd_f=1051.949529),  # M n=6, F n=2
    "cmrj::right eccentric impulse":                              dict(mean_m=638.4208102,   sd_m=1027.072291,    mean_f=155.3417989,     sd_f=8.366811337),  # M n=6, F n=2
    "cmrj::right eccentric rfd":                                  dict(mean_m=709.7919119,   sd_m=254.9171754,    mean_f=830.5348583,     sd_f=562.6419693),  # M n=6, F n=2
    "cmrj::right eccentric work":                                 dict(mean_m=159.4555715,   sd_m=58.32334803,    mean_f=91.70978511,     sd_f=9.633133544),  # M n=6, F n=2
    "cmrj::right landing rfd 0-20ms":                             dict(mean_m=25146.16025,   sd_m=11056.92657,    mean_f=18532.71916,     sd_f=1253.760881),  # M n=6, F n=2
    "cmrj::right landing rfd 0-40ms":                             dict(mean_m=30342.41431,   sd_m=19658.12227,    mean_f=24354.10863,     sd_f=18631.59498),  # M n=6, F n=2
    "cmrj::right landing rfd 0-60ms":                             dict(mean_m=32462.86285,   sd_m=7685.401314,    mean_f=24213.86201,     sd_f=20361.23507),  # M n=6, F n=2
    "cmrj::right landing rfd 0-80ms":                             dict(mean_m=20595.91681,   sd_m=4151.318114,    mean_f=15202.33808,     sd_f=9080.430987),  # M n=6, F n=2
    "cmrj::right net impulse":                                    dict(mean_m=92.59530046,   sd_m=56.37265956,    mean_f=68.12740178,     sd_f=38.69644389),  # M n=6, F n=2
    "cmrj::right p1 impulse":                                     dict(mean_m=110.5092883,   sd_m=16.84602911,    mean_f=97.38458589,     sd_f=27.95979924),  # M n=6, F n=2
    "cmrj::right p2 impulse":                                     dict(mean_m=91.38092986,   sd_m=18.38127427,    mean_f=77.82334365,     sd_f=16.62611387),  # M n=6, F n=2
    "cmrj::right peak braking force":                             dict(mean_m=929.3971287,   sd_m=498.7734556,    mean_f=677.2439302,     sd_f=237.2817639),  # M n=6, F n=2
    "cmrj::right peak braking power":                             dict(mean_m=-853.4845434,  sd_m=751.517089,     mean_f=-513.1163913,    sd_f=187.6287877),  # M n=6, F n=2
    "cmrj::right peak eccentric force":                           dict(mean_m=929.3971287,   sd_m=498.7734556,    mean_f=677.2439302,     sd_f=237.2817639),  # M n=6, F n=2
    "cmrj::right peak eccentric power":                           dict(mean_m=853.4845434,   sd_m=751.517089,     mean_f=513.1163913,     sd_f=187.6287877),  # M n=6, F n=2
    "cmrj::right peak force":                                     dict(mean_m=957.9207995,   sd_m=483.6111449,    mean_f=678.7687102,     sd_f=237.0189182),  # M n=6, F n=2
    "cmrj::right peak landing force":                             dict(mean_m=2564.999906,   sd_m=391.6927293,    mean_f=1762.93351,      sd_f=1259.821668),  # M n=6, F n=2
    "cmrj::right peak propulsive force":                          dict(mean_m=745.0732495,   sd_m=68.67518736,    mean_f=676.9443702,     sd_f=235.2849227),  # M n=6, F n=2
    "cmrj::right peak propulsive power":                          dict(mean_m=1317.108759,   sd_m=203.1686154,    mean_f=1069.414582,     sd_f=267.6349652),  # M n=6, F n=2
    "cmrj::right propulsive impulse":                             dict(mean_m=201.8902042,   sd_m=33.67681232,    mean_f=175.2079295,     sd_f=44.58591311),  # M n=6, F n=2
    "cmrj::right propulsive rfd":                                 dict(mean_m=261.2807556,   sd_m=106.8238315,    mean_f=229.6455543,     sd_f=28.70989296),  # M n=6, F n=2
    "cmrj::right propulsive work":                                dict(mean_m=229.6388255,   sd_m=46.61326393,    mean_f=192.6273579,     sd_f=42.20343789),  # M n=6, F n=2
    "cmrj::right rebound avg braking force":                      dict(mean_m=1188.028969,   sd_m=396.9541383,    mean_f=925.0055029,     sd_f=509.8181325),  # M n=4, F n=2
    "cmrj::right rebound avg braking power":                      dict(mean_m=-1338.752783,  sd_m=325.6596339,    mean_f=-950.9131373,    sd_f=485.0932726),  # M n=4, F n=2
    "cmrj::right rebound avg propulsive force":                   dict(mean_m=991.0793125,   sd_m=271.9511542,    mean_f=689.3136455,     sd_f=280.8772759),  # M n=4, F n=2
    "cmrj::right rebound avg propulsive power":                   dict(mean_m=1325.163989,   sd_m=425.1444213,    mean_f=741.9222751,     sd_f=259.1761127),  # M n=4, F n=2
    "cmrj::right rebound braking impulse":                        dict(mean_m=120.7862492,   sd_m=26.83176917,    mean_f=106.3866023,     sd_f=4.600420299),  # M n=4, F n=2
    "cmrj::right rebound braking rfd":                            dict(mean_m=33277.5745,    sd_m=22417.89565,    mean_f=24699.47082,     sd_f=23172.00954),  # M n=4, F n=2
    "cmrj::right rebound braking work":                           dict(mean_m=-145.903894,   sd_m=56.67942649,    mean_f=-111.0941134,    sd_f=10.18478931),  # M n=4, F n=2
    "cmrj::right rebound p1 impulse":                             dict(mean_m=97.85992235,   sd_m=1.790716614,    mean_f=80.86293058,     sd_f=12.04812039),  # M n=4, F n=2
    "cmrj::right rebound p2 impulse":                             dict(mean_m=41.36477824,   sd_m=13.14950967,    mean_f=36.38217537,     sd_f=9.769874266),  # M n=4, F n=2
    "cmrj::right rebound peak braking force":                     dict(mean_m=2017.019626,   sd_m=725.5192366,    mean_f=1611.39895,      sd_f=1124.918082),  # M n=4, F n=2
    "cmrj::right rebound peak braking power":                     dict(mean_m=-2681.825076,  sd_m=811.461756,     mean_f=-1999.632807,    sd_f=1197.792035),  # M n=4, F n=2
    "cmrj::right rebound peak propulsive force":                  dict(mean_m=1668.744292,   sd_m=622.8543839,    mean_f=1239.97184,      sd_f=795.31396),  # M n=4, F n=2
    "cmrj::right rebound peak propulsive power":                  dict(mean_m=2367.863501,   sd_m=880.0362309,    mean_f=1224.881004,     sd_f=468.5299683),  # M n=4, F n=2
    "cmrj::right rebound propulsive impulse":                     dict(mean_m=139.2247006,   sd_m=13.43009832,    mean_f=117.245106,      sd_f=2.278246124),  # M n=4, F n=2
    "cmrj::right rebound propulsive rfd":                         dict(mean_m=2603.640267,   sd_m=2365.232984,    mean_f=529.7285707,     sd_f=193.7832719),  # M n=4, F n=2
    "cmrj::right rebound propulsive work":                        dict(mean_m=188.7393794,   sd_m=26.50275553,    mean_f=129.1219982,     sd_f=3.105051775),  # M n=4, F n=2
    "cmrj::right rebound time to peak braking force":             dict(mean_m=0.07962239584, sd_m=0.03645015995,  mean_f=0.08322916667,   sd_f=0.03373488602),  # M n=4, F n=2
    "cmrj::right rebound time to peak braking power":             dict(mean_m=0.04207899306, sd_m=0.007949978331, mean_f=0.05729166667,   sd_f=0.0126689965),  # M n=4, F n=2
    "cmrj::right rebound time to peak propulsive force":          dict(mean_m=0.008094618056, sd_m=0.008350608721, mean_f=0.01114583333,   sd_f=0.009280776503),  # M n=4, F n=2
    "cmrj::right rebound time to peak propulsive power":          dict(mean_m=0.08812934028, sd_m=0.05139443002,  mean_f=0.1079166667,    sd_f=0.07306770072),  # M n=4, F n=2
    "cmrj::right time to peak braking force":                     dict(mean_m=0.524609838,   sd_m=0.304936573,    mean_f=0.2960416667,    sd_f=0.04213177905),  # M n=6, F n=2
    "cmrj::right time to peak braking power":                     dict(mean_m=0.4068577315,  sd_m=0.3954306765,   mean_f=0.1772916667,    sd_f=0.02062394778),  # M n=6, F n=2
    "cmrj::right time to peak eccentric force":                   dict(mean_m=0.7406535648,  sd_m=0.4349209932,   mean_f=0.4804166667,    sd_f=0.09545941546),  # M n=6, F n=2
    "cmrj::right time to peak eccentric power":                   dict(mean_m=0.6229020139,  sd_m=0.5280614446,   mean_f=0.3616666667,    sd_f=0.0739515842),  # M n=6, F n=2
    "cmrj::right time to peak force":                             dict(mean_m=0.8618922685,  sd_m=0.4109011711,   mean_f=0.4841666667,    sd_f=0.09575404329),  # M n=6, F n=2
    "cmrj::right time to peak landing force":                     dict(mean_m=0.3418260648,  sd_m=0.1357890887,   mean_f=0.4528125,       sd_f=0.07527740941),  # M n=6, F n=2
    "cmrj::right time to peak power":                             dict(mean_m=1.37884838,    sd_m=1.329133856,    mean_f=0.7590625,       sd_f=0.1191769554),  # M n=6, F n=2
    "cmrj::right time to peak propulsive force":                  dict(mean_m=0.1418112963,  sd_m=0.1137559946,   mean_f=0.005,           sd_f=0.001767766953),  # M n=6, F n=2
    "cmrj::right time to peak propulsive power":                  dict(mean_m=0.2662041667,  sd_m=0.04816471114,  mean_f=0.2721875,       sd_f=0.02784232951),  # M n=6, F n=2
    "cmrj::rsi":                                                  dict(mean_m=0.433235387,   sd_m=0.1389351626,   mean_f=0.4784511859,    sd_f=0.07454894478),  # M n=6, F n=2
    "cmrj::rsi modified":                                         dict(mean_m=0.1975809749,  sd_m=0.06989192782,  mean_f=0.2095879278,    sd_f=0.02597228135),  # M n=6, F n=2
    "cmrj::takeoff time":                                         dict(mean_m=2.594132644,   sd_m=2.767455488,    mean_f=1.3359375,       sd_f=0.08824103374),  # M n=6, F n=2
    "cmrj::takeoff velocity":                                     dict(mean_m=1.969976539,   sd_m=0.1607820564,   mean_f=1.829122727,     sd_f=0.01840609886),  # M n=6, F n=2
    "cmrj::time to peak braking force":                           dict(mean_m=0.4997976852,  sd_m=0.2468107092,   mean_f=0.29375,         sd_f=0.03977475644),  # M n=6, F n=2
    "cmrj::time to peak braking force sym. index":                dict(mean_m=-1.349782343,  sd_m=1.992338061,    mean_f=-1.668884387,    sd_f=0.361067611),  # M n=6, F n=2
    "cmrj::time to peak braking power":                           dict(mean_m=0.363802037,   sd_m=0.2820740002,   mean_f=0.1769791667,    sd_f=0.0207712617),  # M n=6, F n=2
    "cmrj::time to peak braking power sym. index":                dict(mean_m=-0.8820012037, sd_m=4.147627428,    mean_f=0.2751504074,    sd_f=0.2723325611),  # M n=6, F n=2
    "cmrj::time to peak eccentric force":                         dict(mean_m=0.715841412,   sd_m=0.3756776924,   mean_f=0.478125,        sd_f=0.09310239286),  # M n=6, F n=2
    "cmrj::time to peak eccentric force sym. index":              dict(mean_m=-1.065135605,  sd_m=1.637224978,    mean_f=-1.019668976,    sd_f=0.2962731687),  # M n=6, F n=2
    "cmrj::time to peak eccentric power":                         dict(mean_m=0.5798467361,  sd_m=0.4145913767,   mean_f=0.3613541667,    sd_f=0.07409889811),  # M n=6, F n=2
    "cmrj::time to peak eccentric power sym. index":              dict(mean_m=2.517655864,   sd_m=2.45913231,     mean_f=1.773995231,     sd_f=0.8953261665),  # M n=6, F n=2
    "cmrj::time to peak force":                                   dict(mean_m=0.8144671065,  sd_m=0.3851712042,   mean_f=0.4810416667,    sd_f=0.09487015981),  # M n=6, F n=2
    "cmrj::time to peak landing force":                           dict(mean_m=0.2136136111,  sd_m=0.1756915116,   mean_f=0.2784375,       sd_f=0.01193242693),  # M n=6, F n=2
    "cmrj::time to peak landing force sym. index":                dict(mean_m=8.678298392,   sd_m=29.54750433,    mean_f=-28.57426781,    sd_f=28.32592411),  # M n=6, F n=2
    "cmrj::time to peak power":                                   dict(mean_m=1.347525255,   sd_m=1.252853791,    mean_f=0.7572916667,    sd_f=0.1172618745),  # M n=6, F n=2
    "cmrj::time to peak power sym. index":                        dict(mean_m=-1.165092014,  sd_m=2.852776599,    mean_f=-0.1681492765,   sd_f=0.09477752992),  # M n=6, F n=2
    "cmrj::time to peak propulsive force":                        dict(mean_m=0.1356484028,  sd_m=0.1120923396,   mean_f=0.002916666667,  sd_f=0.001767766953),  # M n=6, F n=2
    "cmrj::time to peak propulsive force sym. index":             dict(mean_m=-16.00399681,  sd_m=22.76778748,    mean_f=-52.86842105,    sd_f=2.642346393),  # M n=6, F n=2
    "cmrj::time to peak propulsive power":                        dict(mean_m=0.266694375,   sd_m=0.04757530731,  mean_f=0.2704166667,    sd_f=0.02592724864),  # M n=6, F n=2
    "cmrj::time to peak propulsive power sym. index":             dict(mean_m=0.1278980357,  sd_m=0.9323514974,   mean_f=-0.4759307503,   sd_f=0.2690753352),  # M n=6, F n=2
    "cmrj::time to peak si":                                      dict(mean_m=-2.925316729,  sd_m=5.217038816,    mean_f=-1.202918228,    sd_f=0.6491141095),  # M n=6, F n=2
    "cmrj::time to takeoff":                                      dict(mean_m=2.067635648,   sd_m=2.838635624,    mean_f=0.8251041667,    sd_f=0.1171145606),  # M n=6, F n=2
    "cmrj::unweighted duration":                                  dict(mean_m=0.2160446991,  sd_m=0.1354259755,   mean_f=0.184375,        sd_f=0.05332763641),  # M n=6, F n=2
    "cmrj::velocity peak power":                                  dict(mean_m=1.949283646,   sd_m=0.1469544127,   mean_f=1.840112522,     sd_f=0.05048159144),  # M n=6, F n=2
    "dj::avg braking force sym. index":                           dict(mean_m=None,          sd_m=None,           mean_f=None,            sd_f=None),  # M n=1, F n=0
    "dj::avg braking power sym. index":                           dict(mean_m=None,          sd_m=None,           mean_f=None,            sd_f=None),  # M n=1, F n=0
    "dj::avg landing rfd":                                        dict(mean_m=None,          sd_m=None,           mean_f=None,            sd_f=None),  # M n=1, F n=0
    "dj::avg landing rfd sym. index":                             dict(mean_m=None,          sd_m=None,           mean_f=None,            sd_f=None),  # M n=1, F n=0
    "dj::avg propulsive force sym. index":                        dict(mean_m=None,          sd_m=None,           mean_f=None,            sd_f=None),  # M n=1, F n=0
    "dj::avg propulsive power sym. index":                        dict(mean_m=None,          sd_m=None,           mean_f=None,            sd_f=None),  # M n=1, F n=0
    "dj::avg. braking force":                                     dict(mean_m=None,          sd_m=None,           mean_f=None,            sd_f=None),  # M n=1, F n=0
    "dj::avg. braking power":                                     dict(mean_m=None,          sd_m=None,           mean_f=None,            sd_f=None),  # M n=1, F n=0
    "dj::avg. braking velocity":                                  dict(mean_m=None,          sd_m=None,           mean_f=None,            sd_f=None),  # M n=1, F n=0
    "dj::avg. propulsive force":                                  dict(mean_m=None,          sd_m=None,           mean_f=None,            sd_f=None),  # M n=1, F n=0
    "dj::avg. propulsive power":                                  dict(mean_m=None,          sd_m=None,           mean_f=None,            sd_f=None),  # M n=1, F n=0
    "dj::avg. propulsive velocity":                               dict(mean_m=None,          sd_m=None,           mean_f=None,            sd_f=None),  # M n=1, F n=0
    "dj::body mass":                                              dict(mean_m=None,          sd_m=None,           mean_f=None,            sd_f=None),  # M n=1, F n=0
    "dj::body weight":                                            dict(mean_m=None,          sd_m=None,           mean_f=None,            sd_f=None),  # M n=1, F n=0
    "dj::braking end time":                                       dict(mean_m=None,          sd_m=None,           mean_f=None,            sd_f=None),  # M n=1, F n=0
    "dj::braking impulse":                                        dict(mean_m=None,          sd_m=None,           mean_f=None,            sd_f=None),  # M n=1, F n=0
    "dj::braking impulse sym. index":                             dict(mean_m=None,          sd_m=None,           mean_f=None,            sd_f=None),  # M n=1, F n=0
    "dj::braking rfd":                                            dict(mean_m=None,          sd_m=None,           mean_f=None,            sd_f=None),  # M n=1, F n=0
    "dj::braking rfd sym. index":                                 dict(mean_m=None,          sd_m=None,           mean_f=None,            sd_f=None),  # M n=1, F n=0
    "dj::braking work":                                           dict(mean_m=None,          sd_m=None,           mean_f=None,            sd_f=None),  # M n=1, F n=0
    "dj::braking work sym. index":                                dict(mean_m=None,          sd_m=None,           mean_f=None,            sd_f=None),  # M n=1, F n=0
    "dj::contact time":                                           dict(mean_m=0.6795453,     sd_m=0.230528902,    mean_f=0.492447,        sd_f=0.1804647816),  # M n=5, F n=5
    "dj::flight threshold":                                       dict(mean_m=4.100833333,   sd_m=0.8168552078,   mean_f=3.616333333,     sd_f=0.3790945902),  # M n=5, F n=5
    "dj::flight time":                                            dict(mean_m=0.4168710667,  sd_m=0.04747289328,  mean_f=0.3858511667,    sd_f=0.03478029051),  # M n=5, F n=5
    "dj::force peak power":                                       dict(mean_m=None,          sd_m=None,           mean_f=None,            sd_f=None),  # M n=1, F n=0
    "dj::initiation threshold":                                   dict(mean_m=10.0,          sd_m=0.0,            mean_f=10.0,            sd_f=0.0),  # M n=5, F n=5
    "dj::jump height ft":                                         dict(mean_m=21.55295667,   sd_m=4.783238661,    mean_f=18.38935,        sd_f=3.300743096),  # M n=5, F n=5
    "dj::jump momentum":                                          dict(mean_m=None,          sd_m=None,           mean_f=None,            sd_f=None),  # M n=1, F n=0
    "dj::jump start time":                                        dict(mean_m=-0.003470953333, sd_m=0.0008854626265, mean_f=-0.00506965,     sd_f=0.001001158767),  # M n=5, F n=5
    "dj::jump threshold time":                                    dict(mean_m=0.4965290467,  sd_m=0.0008854626265, mean_f=0.49493035,      sd_f=0.001001158767),  # M n=5, F n=5
    "dj::landing peak force time":                                dict(mean_m=1.66877878,    sd_m=0.2590177157,   mean_f=1.46059135,      sd_f=0.1418753962),  # M n=5, F n=5
    "dj::landing rfd 0-20ms":                                     dict(mean_m=32980.5705,    sd_m=14423.45845,    mean_f=26491.43083,     sd_f=3877.954435),  # M n=5, F n=5
    "dj::landing rfd 0-20ms sym. index":                          dict(mean_m=22.9519,       sd_m=31.32000659,    mean_f=15.63631667,     sd_f=43.7860939),  # M n=5, F n=5
    "dj::landing rfd 0-40ms":                                     dict(mean_m=29474.6932,    sd_m=3876.709158,    mean_f=23096.37867,     sd_f=4681.593669),  # M n=5, F n=5
    "dj::landing rfd 0-40ms sym. index":                          dict(mean_m=13.78975667,   sd_m=4.180841933,    mean_f=-1.5859,         sd_f=29.59948834),  # M n=5, F n=5
    "dj::landing rfd 0-60ms":                                     dict(mean_m=43046.3538,    sd_m=16221.33487,    mean_f=23504.04283,     sd_f=5360.608382),  # M n=5, F n=5
    "dj::landing rfd 0-60ms sym. index":                          dict(mean_m=5.614386667,   sd_m=6.635505133,    mean_f=-9.514566667,    sd_f=22.62569296),  # M n=5, F n=5
    "dj::landing rfd 0-80ms":                                     dict(mean_m=24586.60583,   sd_m=2726.101471,    mean_f=18600.7575,      sd_f=7021.892624),  # M n=5, F n=5
    "dj::landing rfd 0-80ms sym. index":                          dict(mean_m=9.89909,       sd_m=3.219072677,    mean_f=-6.621733333,    sd_f=23.26235617),  # M n=5, F n=5
    "dj::landing time":                                           dict(mean_m=1.594558447,   sd_m=0.2524950337,   mean_f=1.37574685,      sd_f=0.1493417895),  # M n=5, F n=5
    "dj::left avg braking force":                                 dict(mean_m=None,          sd_m=None,           mean_f=None,            sd_f=None),  # M n=1, F n=0
    "dj::left avg braking power":                                 dict(mean_m=None,          sd_m=None,           mean_f=None,            sd_f=None),  # M n=1, F n=0
    "dj::left avg landing rfd":                                   dict(mean_m=None,          sd_m=None,           mean_f=None,            sd_f=None),  # M n=1, F n=0
    "dj::left avg propulsive force":                              dict(mean_m=None,          sd_m=None,           mean_f=None,            sd_f=None),  # M n=1, F n=0
    "dj::left avg propulsive power":                              dict(mean_m=None,          sd_m=None,           mean_f=None,            sd_f=None),  # M n=1, F n=0
    "dj::left braking impulse":                                   dict(mean_m=None,          sd_m=None,           mean_f=None,            sd_f=None),  # M n=1, F n=0
    "dj::left braking rfd":                                       dict(mean_m=None,          sd_m=None,           mean_f=None,            sd_f=None),  # M n=1, F n=0
    "dj::left braking work":                                      dict(mean_m=None,          sd_m=None,           mean_f=None,            sd_f=None),  # M n=1, F n=0
    "dj::left landing rfd 0-20ms":                                dict(mean_m=19121.51943,   sd_m=6187.214836,    mean_f=14697.06733,     sd_f=5755.944092),  # M n=5, F n=5
    "dj::left landing rfd 0-40ms":                                dict(mean_m=16746.09407,   sd_m=2113.565583,    mean_f=11668.52367,     sd_f=4835.069431),  # M n=5, F n=5
    "dj::left landing rfd 0-60ms":                                dict(mean_m=22140.24493,   sd_m=7562.912806,    mean_f=10379.7255,      sd_f=3261.815377),  # M n=5, F n=5
    "dj::left landing rfd 0-80ms":                                dict(mean_m=13483.45703,   sd_m=1796.527372,    mean_f=8950.404167,     sd_f=4437.376056),  # M n=5, F n=5
    "dj::left p1 impulse":                                        dict(mean_m=None,          sd_m=None,           mean_f=None,            sd_f=None),  # M n=1, F n=0
    "dj::left p2 impulse":                                        dict(mean_m=None,          sd_m=None,           mean_f=None,            sd_f=None),  # M n=1, F n=0
    "dj::left peak braking force":                                dict(mean_m=None,          sd_m=None,           mean_f=None,            sd_f=None),  # M n=1, F n=0
    "dj::left peak braking power":                                dict(mean_m=None,          sd_m=None,           mean_f=None,            sd_f=None),  # M n=1, F n=0
    "dj::left peak landing force":                                dict(mean_m=2242.284533,   sd_m=857.6879708,    mean_f=1037.088833,     sd_f=395.7337959),  # M n=5, F n=5
    "dj::left peak propulsive force":                             dict(mean_m=None,          sd_m=None,           mean_f=None,            sd_f=None),  # M n=1, F n=0
    "dj::left peak propulsive power":                             dict(mean_m=None,          sd_m=None,           mean_f=None,            sd_f=None),  # M n=1, F n=0
    "dj::left propulsive impulse":                                dict(mean_m=None,          sd_m=None,           mean_f=None,            sd_f=None),  # M n=1, F n=0
    "dj::left propulsive rfd":                                    dict(mean_m=None,          sd_m=None,           mean_f=None,            sd_f=None),  # M n=1, F n=0
    "dj::left propulsive work":                                   dict(mean_m=None,          sd_m=None,           mean_f=None,            sd_f=None),  # M n=1, F n=0
    "dj::left time to peak braking force":                        dict(mean_m=None,          sd_m=None,           mean_f=None,            sd_f=None),  # M n=1, F n=0
    "dj::left time to peak braking power":                        dict(mean_m=None,          sd_m=None,           mean_f=None,            sd_f=None),  # M n=1, F n=0
    "dj::left time to peak landing force":                        dict(mean_m=0.0754064,     sd_m=0.01631822761,  mean_f=0.07718783333,   sd_f=0.006893734212),  # M n=5, F n=5
    "dj::left time to peak propulsive force":                     dict(mean_m=None,          sd_m=None,           mean_f=None,            sd_f=None),  # M n=1, F n=0
    "dj::left time to peak propulsive power":                     dict(mean_m=None,          sd_m=None,           mean_f=None,            sd_f=None),  # M n=1, F n=0
    "dj::min braking velocity":                                   dict(mean_m=None,          sd_m=None,           mean_f=None,            sd_f=None),  # M n=1, F n=0
    "dj::net impulse":                                            dict(mean_m=None,          sd_m=None,           mean_f=None,            sd_f=None),  # M n=1, F n=0
    "dj::p1 avg force":                                           dict(mean_m=None,          sd_m=None,           mean_f=None,            sd_f=None),  # M n=1, F n=0
    "dj::p1 avg power":                                           dict(mean_m=None,          sd_m=None,           mean_f=None,            sd_f=None),  # M n=1, F n=0
    "dj::p1 avg velocity":                                        dict(mean_m=None,          sd_m=None,           mean_f=None,            sd_f=None),  # M n=1, F n=0
    "dj::p1 duration":                                            dict(mean_m=None,          sd_m=None,           mean_f=None,            sd_f=None),  # M n=1, F n=0
    "dj::p1 impulse":                                             dict(mean_m=None,          sd_m=None,           mean_f=None,            sd_f=None),  # M n=1, F n=0
    "dj::p1 impulse sym. index":                                  dict(mean_m=None,          sd_m=None,           mean_f=None,            sd_f=None),  # M n=1, F n=0
    "dj::p1 p2 duration ratio":                                   dict(mean_m=None,          sd_m=None,           mean_f=None,            sd_f=None),  # M n=1, F n=0
    "dj::p1 p2 force ratio":                                      dict(mean_m=None,          sd_m=None,           mean_f=None,            sd_f=None),  # M n=1, F n=0
    "dj::p1 p2 power ratio":                                      dict(mean_m=None,          sd_m=None,           mean_f=None,            sd_f=None),  # M n=1, F n=0
    "dj::p1 p2 velocity ratio":                                   dict(mean_m=None,          sd_m=None,           mean_f=None,            sd_f=None),  # M n=1, F n=0
    "dj::p1 peak force":                                          dict(mean_m=None,          sd_m=None,           mean_f=None,            sd_f=None),  # M n=1, F n=0
    "dj::p1 peak power":                                          dict(mean_m=None,          sd_m=None,           mean_f=None,            sd_f=None),  # M n=1, F n=0
    "dj::p1 peak velocity":                                       dict(mean_m=None,          sd_m=None,           mean_f=None,            sd_f=None),  # M n=1, F n=0
    "dj::p2 avg force":                                           dict(mean_m=None,          sd_m=None,           mean_f=None,            sd_f=None),  # M n=1, F n=0
    "dj::p2 avg power":                                           dict(mean_m=None,          sd_m=None,           mean_f=None,            sd_f=None),  # M n=1, F n=0
    "dj::p2 avg velocity":                                        dict(mean_m=None,          sd_m=None,           mean_f=None,            sd_f=None),  # M n=1, F n=0
    "dj::p2 duration":                                            dict(mean_m=None,          sd_m=None,           mean_f=None,            sd_f=None),  # M n=1, F n=0
    "dj::p2 impulse":                                             dict(mean_m=None,          sd_m=None,           mean_f=None,            sd_f=None),  # M n=1, F n=0
    "dj::p2 impulse sym. index":                                  dict(mean_m=None,          sd_m=None,           mean_f=None,            sd_f=None),  # M n=1, F n=0
    "dj::p2 peak force":                                          dict(mean_m=None,          sd_m=None,           mean_f=None,            sd_f=None),  # M n=1, F n=0
    "dj::p2 peak power":                                          dict(mean_m=None,          sd_m=None,           mean_f=None,            sd_f=None),  # M n=1, F n=0
    "dj::p2 peak velocity":                                       dict(mean_m=None,          sd_m=None,           mean_f=None,            sd_f=None),  # M n=1, F n=0
    "dj::peak braking force":                                     dict(mean_m=None,          sd_m=None,           mean_f=None,            sd_f=None),  # M n=1, F n=0
    "dj::peak braking force sym. index":                          dict(mean_m=None,          sd_m=None,           mean_f=None,            sd_f=None),  # M n=1, F n=0
    "dj::peak braking power":                                     dict(mean_m=None,          sd_m=None,           mean_f=None,            sd_f=None),  # M n=1, F n=0
    "dj::peak braking power sym. index":                          dict(mean_m=None,          sd_m=None,           mean_f=None,            sd_f=None),  # M n=1, F n=0
    "dj::peak force":                                             dict(mean_m=None,          sd_m=None,           mean_f=None,            sd_f=None),  # M n=1, F n=0
    "dj::peak force time":                                        dict(mean_m=0.9528775467,  sd_m=0.3070480167,   mean_f=0.8099991833,    sd_f=0.1942274497),  # M n=5, F n=5
    "dj::peak landing force":                                     dict(mean_m=3819.637633,   sd_m=1117.046231,    mean_f=2023.346667,     sd_f=487.9441822),  # M n=5, F n=5
    "dj::peak landing force sym. index":                          dict(mean_m=0.4380666667,  sd_m=4.860994728,    mean_f=-7.465183333,    sd_f=19.95757423),  # M n=5, F n=5
    "dj::peak power":                                             dict(mean_m=None,          sd_m=None,           mean_f=None,            sd_f=None),  # M n=1, F n=0
    "dj::peak propulsive force":                                  dict(mean_m=None,          sd_m=None,           mean_f=None,            sd_f=None),  # M n=1, F n=0
    "dj::peak propulsive force sym. index":                       dict(mean_m=None,          sd_m=None,           mean_f=None,            sd_f=None),  # M n=1, F n=0
    "dj::peak propulsive power":                                  dict(mean_m=None,          sd_m=None,           mean_f=None,            sd_f=None),  # M n=1, F n=0
    "dj::peak propulsive power sym. index":                       dict(mean_m=None,          sd_m=None,           mean_f=None,            sd_f=None),  # M n=1, F n=0
    "dj::peak propulsive velocity":                               dict(mean_m=None,          sd_m=None,           mean_f=None,            sd_f=None),  # M n=1, F n=0
    "dj::peak velocity":                                          dict(mean_m=None,          sd_m=None,           mean_f=None,            sd_f=None),  # M n=1, F n=0
    "dj::propulsive impulse":                                     dict(mean_m=None,          sd_m=None,           mean_f=None,            sd_f=None),  # M n=1, F n=0
    "dj::propulsive impulse sym. index":                          dict(mean_m=None,          sd_m=None,           mean_f=None,            sd_f=None),  # M n=1, F n=0
    "dj::propulsive rfd":                                         dict(mean_m=None,          sd_m=None,           mean_f=None,            sd_f=None),  # M n=1, F n=0
    "dj::propulsive rfd sym. index":                              dict(mean_m=None,          sd_m=None,           mean_f=None,            sd_f=None),  # M n=1, F n=0
    "dj::propulsive work":                                        dict(mean_m=None,          sd_m=None,           mean_f=None,            sd_f=None),  # M n=1, F n=0
    "dj::propulsive work sym. index":                             dict(mean_m=None,          sd_m=None,           mean_f=None,            sd_f=None),  # M n=1, F n=0
    "dj::rel. avg. propulsive force":                             dict(mean_m=None,          sd_m=None,           mean_f=None,            sd_f=None),  # M n=1, F n=0
    "dj::rel. propulsive impulse":                                dict(mean_m=None,          sd_m=None,           mean_f=None,            sd_f=None),  # M n=1, F n=0
    "dj::relative peak force":                                    dict(mean_m=None,          sd_m=None,           mean_f=None,            sd_f=None),  # M n=1, F n=0
    "dj::relative peak landing force":                            dict(mean_m=None,          sd_m=None,           mean_f=None,            sd_f=None),  # M n=1, F n=0
    "dj::relative peak power":                                    dict(mean_m=None,          sd_m=None,           mean_f=None,            sd_f=None),  # M n=1, F n=0
    "dj::right avg braking force":                                dict(mean_m=None,          sd_m=None,           mean_f=None,            sd_f=None),  # M n=1, F n=0
    "dj::right avg braking power":                                dict(mean_m=None,          sd_m=None,           mean_f=None,            sd_f=None),  # M n=1, F n=0
    "dj::right avg landing rfd":                                  dict(mean_m=None,          sd_m=None,           mean_f=None,            sd_f=None),  # M n=1, F n=0
    "dj::right avg propulsive force":                             dict(mean_m=None,          sd_m=None,           mean_f=None,            sd_f=None),  # M n=1, F n=0
    "dj::right avg propulsive power":                             dict(mean_m=None,          sd_m=None,           mean_f=None,            sd_f=None),  # M n=1, F n=0
    "dj::right braking impulse":                                  dict(mean_m=None,          sd_m=None,           mean_f=None,            sd_f=None),  # M n=1, F n=0
    "dj::right braking rfd":                                      dict(mean_m=None,          sd_m=None,           mean_f=None,            sd_f=None),  # M n=1, F n=0
    "dj::right braking work":                                     dict(mean_m=None,          sd_m=None,           mean_f=None,            sd_f=None),  # M n=1, F n=0
    "dj::right landing rfd 0-20ms":                               dict(mean_m=13859.05007,   sd_m=10388.49505,    mean_f=11794.364,       sd_f=6333.061822),  # M n=5, F n=5
    "dj::right landing rfd 0-40ms":                               dict(mean_m=12728.59847,   sd_m=1904.882171,    mean_f=11427.854,       sd_f=2529.792172),  # M n=5, F n=5
    "dj::right landing rfd 0-60ms":                               dict(mean_m=20906.10897,   sd_m=8760.949915,    mean_f=13124.31733,     sd_f=4264.595737),  # M n=5, F n=5
    "dj::right landing rfd 0-80ms":                               dict(mean_m=11103.14873,   sd_m=1121.993537,    mean_f=9650.353,        sd_f=3280.045945),  # M n=5, F n=5
    "dj::right p1 impulse":                                       dict(mean_m=None,          sd_m=None,           mean_f=None,            sd_f=None),  # M n=1, F n=0
    "dj::right p2 impulse":                                       dict(mean_m=None,          sd_m=None,           mean_f=None,            sd_f=None),  # M n=1, F n=0
    "dj::right peak braking force":                               dict(mean_m=None,          sd_m=None,           mean_f=None,            sd_f=None),  # M n=1, F n=0
    "dj::right peak braking power":                               dict(mean_m=None,          sd_m=None,           mean_f=None,            sd_f=None),  # M n=1, F n=0
    "dj::right peak landing force":                               dict(mean_m=2141.633333,   sd_m=731.7270853,    mean_f=1198.810333,     sd_f=225.8852822),  # M n=5, F n=5
    "dj::right peak propulsive force":                            dict(mean_m=None,          sd_m=None,           mean_f=None,            sd_f=None),  # M n=1, F n=0
    "dj::right peak propulsive power":                            dict(mean_m=None,          sd_m=None,           mean_f=None,            sd_f=None),  # M n=1, F n=0
    "dj::right propulsive impulse":                               dict(mean_m=None,          sd_m=None,           mean_f=None,            sd_f=None),  # M n=1, F n=0
    "dj::right propulsive rfd":                                   dict(mean_m=None,          sd_m=None,           mean_f=None,            sd_f=None),  # M n=1, F n=0
    "dj::right propulsive work":                                  dict(mean_m=None,          sd_m=None,           mean_f=None,            sd_f=None),  # M n=1, F n=0
    "dj::right time to peak braking force":                       dict(mean_m=None,          sd_m=None,           mean_f=None,            sd_f=None),  # M n=1, F n=0
    "dj::right time to peak braking power":                       dict(mean_m=None,          sd_m=None,           mean_f=None,            sd_f=None),  # M n=1, F n=0
    "dj::right time to peak landing force":                       dict(mean_m=0.07678116667, sd_m=0.02166365501,  mean_f=0.09826466667,   sd_f=0.01540453421),  # M n=5, F n=5
    "dj::right time to peak propulsive force":                    dict(mean_m=None,          sd_m=None,           mean_f=None,            sd_f=None),  # M n=1, F n=0
    "dj::right time to peak propulsive power":                    dict(mean_m=None,          sd_m=None,           mean_f=None,            sd_f=None),  # M n=1, F n=0
    "dj::rsi":                                                    dict(mean_m=0.7132011333,  sd_m=0.3422324564,   mean_f=0.9402826667,    sd_f=0.5172975235),  # M n=5, F n=5
    "dj::rsi exponential":                                        dict(mean_m=0.2923863333,  sd_m=0.1171333813,   mean_f=0.3753955,       sd_f=0.2410939153),  # M n=5, F n=5
    "dj::rsi modified":                                           dict(mean_m=0.3584141,     sd_m=0.1435851458,   mean_f=0.4601715,       sd_f=0.2955394924),  # M n=5, F n=5
    "dj::takeoff time":                                           dict(mean_m=1.17762038,    sd_m=0.2301071003,   mean_f=0.9898956833,    sd_f=0.180610468),  # M n=5, F n=5
    "dj::takeoff velocity":                                       dict(mean_m=None,          sd_m=None,           mean_f=None,            sd_f=None),  # M n=1, F n=0
    "dj::time to peak braking force":                             dict(mean_m=None,          sd_m=None,           mean_f=None,            sd_f=None),  # M n=1, F n=0
    "dj::time to peak braking force sym. index":                  dict(mean_m=None,          sd_m=None,           mean_f=None,            sd_f=None),  # M n=1, F n=0
    "dj::time to peak braking power":                             dict(mean_m=None,          sd_m=None,           mean_f=None,            sd_f=None),  # M n=1, F n=0
    "dj::time to peak braking power sym. index":                  dict(mean_m=None,          sd_m=None,           mean_f=None,            sd_f=None),  # M n=1, F n=0
    "dj::time to peak force":                                     dict(mean_m=None,          sd_m=None,           mean_f=None,            sd_f=None),  # M n=1, F n=0
    "dj::time to peak landing force":                             dict(mean_m=0.074267,      sd_m=0.01931402465,  mean_f=0.08484416667,   sd_f=0.009186407569),  # M n=5, F n=5
    "dj::time to peak landing force sym. index":                  dict(mean_m=-0.2294033333, sd_m=5.377922294,    mean_f=-9.773433333,    sd_f=7.486294946),  # M n=5, F n=5
    "dj::time to peak power":                                     dict(mean_m=None,          sd_m=None,           mean_f=None,            sd_f=None),  # M n=1, F n=0
    "dj::time to peak propulsive force":                          dict(mean_m=None,          sd_m=None,           mean_f=None,            sd_f=None),  # M n=1, F n=0
    "dj::time to peak propulsive force sym. index":               dict(mean_m=None,          sd_m=None,           mean_f=None,            sd_f=None),  # M n=1, F n=0
    "dj::time to peak propulsive power":                          dict(mean_m=None,          sd_m=None,           mean_f=None,            sd_f=None),  # M n=1, F n=0
    "dj::time to peak propulsive power sym. index":               dict(mean_m=None,          sd_m=None,           mean_f=None,            sd_f=None),  # M n=1, F n=0
    "dj::time to takeoff":                                        dict(mean_m=1.1811044,     sd_m=0.2307441303,   mean_f=0.994967,        sd_f=0.1807839374),  # M n=5, F n=5
    "dj::velocity peak power":                                    dict(mean_m=None,          sd_m=None,           mean_f=None,            sd_f=None),  # M n=1, F n=0
    "imtp::body mass":                                            dict(mean_m=75.61144116,   sd_m=8.767707926,    mean_f=68.50641672,     sd_f=18.41371651),  # M n=4, F n=2
    "imtp::end of rise force":                                    dict(mean_m=1403.048537,   sd_m=266.4200832,    mean_f=1124.577754,     sd_f=332.6720504),  # M n=4, F n=2
    "imtp::end of rise force net":                                dict(mean_m=661.5535975,   sd_m=182.4221884,    mean_f=452.7593028,     sd_f=152.0951773),  # M n=4, F n=2
    "imtp::end of rise force relative":                           dict(mean_m=187.9690801,   sd_m=16.3361127,     mean_f=166.7621988,     sd_f=4.69443588),  # M n=4, F n=2
    "imtp::end of rise force relative net":                       dict(mean_m=87.9690801,    sd_m=16.3361127,     mean_f=66.76219877,     sd_f=4.69443588),  # M n=4, F n=2
    "imtp::force 100ms":                                          dict(mean_m=1127.544399,   sd_m=249.8293879,    mean_f=916.67283,       sd_f=202.1954466),  # M n=4, F n=2
    "imtp::force 100ms left":                                     dict(mean_m=587.7686947,   sd_m=111.9333442,    mean_f=459.70251,       sd_f=111.3423902),  # M n=4, F n=2
    "imtp::force 100ms left net":                                 dict(mean_m=217.0212249,   sd_m=71.51467189,    mean_f=123.7932843,     sd_f=21.05395366),  # M n=4, F n=2
    "imtp::force 100ms left relative":                            dict(mean_m=78.79528685,   sd_m=6.803437017,    mean_f=68.68021927,     sd_f=1.887147061),  # M n=4, F n=2
    "imtp::force 100ms left relative net":                        dict(mean_m=28.79528685,   sd_m=6.803437017,    mean_f=18.68021927,     sd_f=1.887147061),  # M n=4, F n=2
    "imtp::force 100ms net":                                      dict(mean_m=386.0494598,   sd_m=182.3052073,    mean_f=244.8543785,     sd_f=21.61857362),  # M n=4, F n=2
    "imtp::force 100ms net si":                                   dict(mean_m=None,          sd_m=None,           mean_f=-7.074871833,    sd_f=0.8791187645),  # M n=1, F n=2
    "imtp::force 100ms relative":                                 dict(mean_m=151.0841421,   sd_m=20.94338061,    mean_f=137.3637519,     sd_f=6.82501665),  # M n=4, F n=2
    "imtp::force 100ms relative net":                             dict(mean_m=51.08414207,   sd_m=20.94338061,    mean_f=37.36375188,     sd_f=6.82501665),  # M n=4, F n=2
    "imtp::force 100ms relative net si":                          dict(mean_m=None,          sd_m=None,           mean_f=-7.074871833,    sd_f=0.8791187645),  # M n=1, F n=2
    "imtp::force 100ms relative si":                              dict(mean_m=None,          sd_m=None,           mean_f=0.8704648291,    sd_f=3.227151218),  # M n=1, F n=2
    "imtp::force 100ms right":                                    dict(mean_m=539.7757046,   sd_m=145.4700598,    mean_f=456.97032,       sd_f=90.85305647),  # M n=4, F n=2
    "imtp::force 100ms right net":                                dict(mean_m=169.0282348,   sd_m=118.2645185,    mean_f=121.0610943,     sd_f=0.5646199612),  # M n=4, F n=2
    "imtp::force 100ms right relative":                           dict(mean_m=72.28885522,   sd_m=14.76655395,    mean_f=68.68353262,     sd_f=4.937869588),  # M n=4, F n=2
    "imtp::force 100ms right relative net":                       dict(mean_m=22.28885522,   sd_m=14.76655395,    mean_f=18.68353262,     sd_f=4.937869588),  # M n=4, F n=2
    "imtp::force 100ms si":                                       dict(mean_m=4.756071955,   sd_m=6.814676143,    mean_f=0.8704648291,    sd_f=3.227151218),  # M n=4, F n=2
    "imtp::force 150ms":                                          dict(mean_m=1237.230976,   sd_m=274.2320965,    mean_f=989.3849888,     sd_f=220.9992995),  # M n=4, F n=2
    "imtp::force 150ms left":                                     dict(mean_m=646.017418,    sd_m=124.6028213,    mean_f=487.620765,      sd_f=105.3549758),  # M n=4, F n=2
    "imtp::force 150ms left net":                                 dict(mean_m=275.2699483,   sd_m=81.95691964,    mean_f=151.7115392,     sd_f=15.06653925),  # M n=4, F n=2
    "imtp::force 150ms left relative":                            dict(mean_m=86.52313788,   sd_m=7.266091797,    mean_f=73.11585031,     sd_f=3.970617411),  # M n=4, F n=2
    "imtp::force 150ms left relative net":                        dict(mean_m=36.52313788,   sd_m=7.266091797,    mean_f=23.11585031,     sd_f=3.970617411),  # M n=4, F n=2
    "imtp::force 150ms net":                                      dict(mean_m=495.7360362,   sd_m=198.518479,     mean_f=317.5665372,     sd_f=40.42242644),  # M n=4, F n=2
    "imtp::force 150ms net si":                                   dict(mean_m=None,          sd_m=None,           mean_f=-5.760773101,    sd_f=1.24200092),  # M n=1, F n=2
    "imtp::force 150ms relative":                                 dict(mean_m=165.5411385,   sd_m=21.34391829,    mean_f=148.2023023,     sd_f=6.939342577),  # M n=4, F n=2
    "imtp::force 150ms relative net":                             dict(mean_m=65.54113848,   sd_m=21.34391829,    mean_f=48.20230234,     sd_f=6.939342577),  # M n=4, F n=2
    "imtp::force 150ms relative net si":                          dict(mean_m=None,          sd_m=None,           mean_f=-5.760773101,    sd_f=1.24200092),  # M n=1, F n=2
    "imtp::force 150ms relative si":                              dict(mean_m=None,          sd_m=None,           mean_f=-1.310527691,    sd_f=0.6017573244),  # M n=1, F n=2
    "imtp::force 150ms right":                                    dict(mean_m=591.2135577,   sd_m=162.2698783,    mean_f=501.7642238,     sd_f=115.6443237),  # M n=4, F n=2
    "imtp::force 150ms right net":                                dict(mean_m=220.466088,    sd_m=131.3149331,    mean_f=165.854998,      sd_f=25.35588719),  # M n=4, F n=2
    "imtp::force 150ms right relative":                           dict(mean_m=79.01800061,   sd_m=15.90471735,    mean_f=75.08645203,     sd_f=2.968725165),  # M n=4, F n=2
    "imtp::force 150ms right relative net":                       dict(mean_m=29.01800061,   sd_m=15.90471735,    mean_f=25.08645203,     sd_f=2.968725165),  # M n=4, F n=2
    "imtp::force 150ms si":                                       dict(mean_m=4.923483363,   sd_m=7.715303264,    mean_f=-1.310527691,    sd_f=0.6017573244),  # M n=4, F n=2
    "imtp::force 200ms":                                          dict(mean_m=1312.306495,   sd_m=275.5653605,    mean_f=1036.639578,     sd_f=215.919648),  # M n=4, F n=2
    "imtp::force 200ms left":                                     dict(mean_m=682.887409,    sd_m=122.8943974,    mean_f=497.5611116,     sd_f=97.59815016),  # M n=4, F n=2
    "imtp::force 200ms left net":                                 dict(mean_m=312.1399393,   sd_m=81.06849003,    mean_f=161.6518859,     sd_f=7.309713646),  # M n=4, F n=2
    "imtp::force 200ms left relative":                            dict(mean_m=91.57120141,   sd_m=7.081007982,    mean_f=74.81190753,     sd_f=5.581099034),  # M n=4, F n=2
    "imtp::force 200ms left relative net":                        dict(mean_m=41.57120141,   sd_m=7.081007982,    mean_f=24.81190753,     sd_f=5.581099034),  # M n=4, F n=2
    "imtp::force 200ms net":                                      dict(mean_m=570.8115559,   sd_m=197.7168825,    mean_f=364.8211268,     sd_f=35.34277493),  # M n=4, F n=2
    "imtp::force 200ms net si":                                   dict(mean_m=None,          sd_m=None,           mean_f=-11.00912801,    sd_f=4.019278352),  # M n=1, F n=2
    "imtp::force 200ms relative":                                 dict(mean_m=175.685959,    sd_m=20.21363309,    mean_f=155.6051694,     sd_f=9.685250699),  # M n=4, F n=2
    "imtp::force 200ms relative net":                             dict(mean_m=75.68595903,   sd_m=20.21363309,    mean_f=55.60516943,     sd_f=9.685250699),  # M n=4, F n=2
    "imtp::force 200ms relative net si":                          dict(mean_m=None,          sd_m=None,           mean_f=-11.00912801,    sd_f=4.019278352),  # M n=1, F n=2
    "imtp::force 200ms relative si":                              dict(mean_m=None,          sd_m=None,           mean_f=-4.058068126,    sd_f=1.542216228),  # M n=1, F n=2
    "imtp::force 200ms right":                                    dict(mean_m=629.4190863,   sd_m=170.2968727,    mean_f=539.0784667,     sd_f=118.3214978),  # M n=4, F n=2
    "imtp::force 200ms right net":                                dict(mean_m=258.6716166,   sd_m=138.2382239,    mean_f=203.1692409,     sd_f=28.03306128),  # M n=4, F n=2
    "imtp::force 200ms right relative":                           dict(mean_m=84.11475762,   sd_m=16.35591644,    mean_f=80.79326191,     sd_f=4.104151666),  # M n=4, F n=2
    "imtp::force 200ms right relative net":                       dict(mean_m=34.11475762,   sd_m=16.35591644,    mean_f=30.79326191,     sd_f=4.104151666),  # M n=4, F n=2
    "imtp::force 200ms si":                                       dict(mean_m=4.825335759,   sd_m=8.603854848,    mean_f=-4.058068126,    sd_f=1.542216228),  # M n=4, F n=2
    "imtp::force 250ms":                                          dict(mean_m=1386.387906,   sd_m=289.9115921,    mean_f=1095.386461,     sd_f=247.4227157),  # M n=4, F n=2
    "imtp::force 250ms left":                                     dict(mean_m=716.310686,    sd_m=132.0291175,    mean_f=533.1834887,     sd_f=112.7246487),  # M n=4, F n=2
    "imtp::force 250ms left net":                                 dict(mean_m=345.5632163,   sd_m=94.37110213,    mean_f=197.2742629,     sd_f=22.43621223),  # M n=4, F n=2
    "imtp::force 250ms left relative":                            dict(mean_m=96.09049735,   sd_m=9.812018279,    mean_f=79.99906923,     sd_f=4.723771557),  # M n=4, F n=2
    "imtp::force 250ms left relative net":                        dict(mean_m=46.09049735,   sd_m=9.812018279,    mean_f=29.99906923,     sd_f=4.723771557),  # M n=4, F n=2
    "imtp::force 250ms net":                                      dict(mean_m=644.8929669,   sd_m=213.142539,     mean_f=423.5680091,     sd_f=66.84584267),  # M n=4, F n=2
    "imtp::force 250ms net si":                                   dict(mean_m=None,          sd_m=None,           mean_f=-4.924394668,    sd_f=2.486763333),  # M n=1, F n=2
    "imtp::force 250ms relative":                                 dict(mean_m=185.6000201,   sd_m=22.39126488,    mean_f=164.0235243,     sd_f=7.258781808),  # M n=4, F n=2
    "imtp::force 250ms relative net":                             dict(mean_m=85.60002014,   sd_m=22.39126488,    mean_f=64.02352432,     sd_f=7.258781808),  # M n=4, F n=2
    "imtp::force 250ms relative net si":                          dict(mean_m=None,          sd_m=None,           mean_f=-4.924394668,    sd_f=2.486763333),  # M n=1, F n=2
    "imtp::force 250ms relative si":                              dict(mean_m=None,          sd_m=None,           mean_f=-2.950833751,    sd_f=2.006302099),  # M n=1, F n=2
    "imtp::force 250ms right":                                    dict(mean_m=670.0772203,   sd_m=177.0418899,    mean_f=562.2029719,     sd_f=134.698067),  # M n=4, F n=2
    "imtp::force 250ms right net":                                dict(mean_m=299.3297506,   sd_m=143.3880019,    mean_f=226.2937462,     sd_f=44.40963044),  # M n=4, F n=2
    "imtp::force 250ms right relative":                           dict(mean_m=89.50952279,   sd_m=16.69586042,    mean_f=84.02445508,     sd_f=2.53501025),  # M n=4, F n=2
    "imtp::force 250ms right relative net":                       dict(mean_m=39.50952279,   sd_m=16.69586042,    mean_f=34.02445508,     sd_f=2.53501025),  # M n=4, F n=2
    "imtp::force 250ms si":                                       dict(mean_m=4.100380732,   sd_m=8.403827391,    mean_f=-2.950833751,    sd_f=2.006302099),  # M n=4, F n=2
    "imtp::force 50ms":                                           dict(mean_m=1035.635827,   sd_m=224.4747453,    mean_f=832.6060216,     sd_f=204.8586926),  # M n=4, F n=2
    "imtp::force 50ms left":                                      dict(mean_m=537.2730598,   sd_m=104.3905454,    mean_f=423.357861,      sd_f=122.2685019),  # M n=4, F n=2
    "imtp::force 50ms left net":                                  dict(mean_m=166.5255901,   sd_m=66.99511522,    mean_f=87.44863523,     sd_f=31.98006543),  # M n=4, F n=2
    "imtp::force 50ms left relative":                             dict(mean_m=72.07119329,   sd_m=7.009299988,    mean_f=62.84081616,     sd_f=1.308764462),  # M n=4, F n=2
    "imtp::force 50ms left relative net":                         dict(mean_m=22.07119329,   sd_m=7.009299988,    mean_f=12.84081616,     sd_f=1.308764462),  # M n=4, F n=2
    "imtp::force 50ms net":                                       dict(mean_m=294.1408872,   sd_m=156.1324939,    mean_f=160.7875701,     sd_f=24.2818196),  # M n=4, F n=2
    "imtp::force 50ms net si":                                    dict(mean_m=None,          sd_m=None,           mean_f=-13.33369762,    sd_f=0.6262642269),  # M n=1, F n=2
    "imtp::force 50ms relative":                                  dict(mean_m=138.8237693,   sd_m=17.86149071,    mean_f=124.3261896,     sd_f=2.924250261),  # M n=4, F n=2
    "imtp::force 50ms relative net":                              dict(mean_m=38.82376931,   sd_m=17.86149071,    mean_f=24.32618955,     sd_f=2.924250261),  # M n=4, F n=2
    "imtp::force 50ms relative net si":                           dict(mean_m=None,          sd_m=None,           mean_f=-13.33369762,    sd_f=0.6262642269),  # M n=1, F n=2
    "imtp::force 50ms relative si":                               dict(mean_m=None,          sd_m=None,           mean_f=2.091110096,     sd_f=5.331149496),  # M n=1, F n=2
    "imtp::force 50ms right":                                     dict(mean_m=498.3627668,   sd_m=121.5506715,    mean_f=409.2481606,     sd_f=82.59019068),  # M n=4, F n=2
    "imtp::force 50ms right net":                                 dict(mean_m=127.6152971,   sd_m=90.43134657,    mean_f=73.33893489,     sd_f=7.698245827),  # M n=4, F n=2
    "imtp::force 50ms right relative":                            dict(mean_m=66.75257602,   sd_m=10.92622839,    mean_f=61.4853734,      sd_f=4.233014722),  # M n=4, F n=2
    "imtp::force 50ms right relative net":                        dict(mean_m=16.75257602,   sd_m=10.92622839,    mean_f=11.4853734,      sd_f=4.233014722),  # M n=4, F n=2
    "imtp::force 50ms si":                                        dict(mean_m=4.082464938,   sd_m=3.764786017,    mean_f=2.091110096,     sd_f=5.331149496),  # M n=4, F n=2
    "imtp::force at max rfd":                                     dict(mean_m=1225.342528,   sd_m=161.5538737,    mean_f=1071.08509,      sd_f=406.0466508),  # M n=4, F n=2
    "imtp::force at max rfd left":                                dict(mean_m=639.402808,    sd_m=121.8965309,    mean_f=559.2387505,     sd_f=251.2010304),  # M n=4, F n=2
    "imtp::force at max rfd left net":                            dict(mean_m=268.6553383,   sd_m=118.6851911,    mean_f=223.3295247,     sd_f=160.9125939),  # M n=4, F n=2
    "imtp::force at max rfd left relative":                       dict(mean_m=86.6580565,    sd_m=16.54909118,    mean_f=81.14876473,     sd_f=15.57937688),  # M n=4, F n=2
    "imtp::force at max rfd left relative net":                   dict(mean_m=36.6580565,    sd_m=16.54909118,    mean_f=31.14876473,     sd_f=15.57937688),  # M n=4, F n=2
    "imtp::force at max rfd net":                                 dict(mean_m=483.8475888,   sd_m=149.3122284,    mean_f=399.2666382,     sd_f=225.4697777),  # M n=4, F n=2
    "imtp::force at max rfd net si":                              dict(mean_m=None,          sd_m=None,           mean_f=-3.877230184,    sd_f=8.665912563),  # M n=1, F n=2
    "imtp::force at max rfd relative":                            dict(mean_m=166.0408601,   sd_m=21.52640453,    mean_f=156.9785868,     sd_f=18.24594534),  # M n=4, F n=2
    "imtp::force at max rfd relative net":                        dict(mean_m=66.04086009,   sd_m=21.52640453,    mean_f=56.97858678,     sd_f=18.24594534),  # M n=4, F n=2
    "imtp::force at max rfd relative net si":                     dict(mean_m=None,          sd_m=None,           mean_f=-3.877230184,    sd_f=8.665912563),  # M n=1, F n=2
    "imtp::force at max rfd relative si":                         dict(mean_m=None,          sd_m=None,           mean_f=5.230449452,     sd_f=11.09383652),  # M n=1, F n=2
    "imtp::force at max rfd right":                               dict(mean_m=585.9397202,   sd_m=48.22888258,    mean_f=511.8463392,     sd_f=154.8456204),  # M n=4, F n=2
    "imtp::force at max rfd right net":                           dict(mean_m=215.1922505,   sd_m=34.581187,      mean_f=175.9371135,     sd_f=64.55718387),  # M n=4, F n=2
    "imtp::force at max rfd right relative":                      dict(mean_m=79.38280358,   sd_m=5.880112616,    mean_f=75.82982205,     sd_f=2.666568456),  # M n=4, F n=2
    "imtp::force at max rfd right relative net":                  dict(mean_m=29.38280358,   sd_m=5.880112616,    mean_f=25.82982205,     sd_f=2.666568456),  # M n=4, F n=2
    "imtp::force at max rfd si":                                  dict(mean_m=4.25300491,    sd_m=6.745453067,    mean_f=5.230449452,     sd_f=11.09383652),  # M n=4, F n=2
    "imtp::impulse 100ms":                                        dict(mean_m=101.4524843,   sd_m=20.76446275,    mean_f=83.04253855,     sd_f=20.95551359),  # M n=4, F n=2
    "imtp::impulse 150ms":                                        dict(mean_m=160.3212542,   sd_m=33.71312418,    mean_f=130.8089622,     sd_f=31.64994418),  # M n=4, F n=2
    "imtp::impulse 200ms":                                        dict(mean_m=224.1897796,   sd_m=47.38007018,    mean_f=181.2969695,     sd_f=42.49050005),  # M n=4, F n=2
    "imtp::impulse 250ms":                                        dict(mean_m=291.4024769,   sd_m=61.0302376,     mean_f=234.6282806,     sd_f=53.84999895),  # M n=4, F n=2
    "imtp::impulse 50ms":                                         dict(mean_m=47.52856966,   sd_m=9.158803018,    mean_f=39.49016017,     sd_f=10.93490149),  # M n=4, F n=2
    "imtp::impulse at max rfd":                                   dict(mean_m=373.6196125,   sd_m=416.9591476,    mean_f=1034.512611,     sd_f=1269.359283),  # M n=4, F n=2
    "imtp::max rfd":                                              dict(mean_m=6578.919946,   sd_m=3035.370091,    mean_f=4890.702907,     sd_f=2611.22497),  # M n=4, F n=2
    "imtp::max rfd left":                                         dict(mean_m=None,          sd_m=None,           mean_f=2886.691759,     sd_f=1564.632581),  # M n=1, F n=2
    "imtp::max rfd right":                                        dict(mean_m=None,          sd_m=None,           mean_f=3177.625778,     sd_f=2445.421136),  # M n=1, F n=2
    "imtp::max rfd si":                                           dict(mean_m=None,          sd_m=None,           mean_f=1.75572933,      sd_f=11.0336956),  # M n=1, F n=2
    "imtp::onset force":                                          dict(mean_m=893.8543866,   sd_m=119.7531573,    mean_f=774.0791978,     sd_f=215.042041),  # M n=4, F n=2
    "imtp::onset force net":                                      dict(mean_m=152.3594472,   sd_m=61.52323396,    mean_f=102.2607463,     sd_f=34.46516799),  # M n=4, F n=2
    "imtp::onset force relative":                                 dict(mean_m=120.587022,    sd_m=8.07267477,     mean_f=115.0766479,     sd_f=1.07770614),  # M n=4, F n=2
    "imtp::onset force relative net":                             dict(mean_m=20.58702204,   sd_m=8.07267477,     mean_f=15.07664788,     sd_f=1.07770614),  # M n=4, F n=2
    "imtp::onset time":                                           dict(mean_m=1.205664062,   sd_m=0.4286168349,   mean_f=0.8217013889,    sd_f=0.0812681752),  # M n=4, F n=2
    "imtp::peak force left":                                      dict(mean_m=979.4840125,   sd_m=267.9272925,    mean_f=732.0187038,     sd_f=242.9431581),  # M n=4, F n=2
    "imtp::peak force left net":                                  dict(mean_m=608.7365428,   sd_m=230.4792958,    mean_f=396.1094781,     sd_f=152.6547216),  # M n=4, F n=2
    "imtp::peak force left relative":                             dict(mean_m=130.4705047,   sd_m=26.12387,       mean_f=108.0022535,     sd_f=7.132293816),  # M n=4, F n=2
    "imtp::peak force left relative net":                         dict(mean_m=80.47050467,   sd_m=26.12387,       mean_f=58.00225353,     sd_f=7.132293816),  # M n=4, F n=2
    "imtp::peak force net":                                       dict(mean_m=1189.331082,   sd_m=405.6895436,    mean_f=765.1847478,     sd_f=275.9435694),  # M n=4, F n=2
    "imtp::peak force net si":                                    dict(mean_m=None,          sd_m=None,           mean_f=3.144428427,     sd_f=3.064260944),  # M n=1, F n=2
    "imtp::peak force relative":                                  dict(mean_m=257.3275264,   sd_m=42.0133004,     mean_f=212.4391285,     sd_f=10.85181671),  # M n=4, F n=2
    "imtp::peak force relative net":                              dict(mean_m=157.3275264,   sd_m=42.0133004,     mean_f=112.4391285,     sd_f=10.85181671),  # M n=4, F n=2
    "imtp::peak force relative net si":                           dict(mean_m=None,          sd_m=None,           mean_f=3.144428427,     sd_f=3.064260944),  # M n=1, F n=2
    "imtp::peak force relative si":                               dict(mean_m=None,          sd_m=None,           mean_f=1.666778461,     sd_f=1.622399396),  # M n=1, F n=2
    "imtp::peak force right":                                     dict(mean_m=951.3420091,   sd_m=242.7594012,    mean_f=704.9844955,     sd_f=213.5772843),  # M n=4, F n=2
    "imtp::peak force right net":                                 dict(mean_m=580.5945394,   sd_m=203.1918018,    mean_f=369.0752698,     sd_f=123.2888478),  # M n=4, F n=2
    "imtp::peak force right relative":                            dict(mean_m=126.8570217,   sd_m=20.68669492,    mean_f=104.436875,      sd_f=3.719522897),  # M n=4, F n=2
    "imtp::peak force right relative net":                        dict(mean_m=76.85702171,   sd_m=20.68669492,    mean_f=54.436875,       sd_f=3.719522897),  # M n=4, F n=2
    "imtp::peak force si":                                        dict(mean_m=1.2518409,     sd_m=7.855606722,    mean_f=1.666778461,     sd_f=1.622399396),  # M n=4, F n=2
    "imtp::rfd 100ms":                                            dict(mean_m=2336.900126,   sd_m=1446.513665,    mean_f=1425.936322,     sd_f=128.4659437),  # M n=4, F n=2
    "imtp::rfd 100ms left":                                       dict(mean_m=None,          sd_m=None,           mean_f=478.6492213,     sd_f=403.4231634),  # M n=1, F n=2
    "imtp::rfd 100ms right":                                      dict(mean_m=None,          sd_m=None,           mean_f=947.2871006,     sd_f=274.9572197),  # M n=1, F n=2
    "imtp::rfd 100ms si":                                         dict(mean_m=None,          sd_m=None,           mean_f=93.79859946,     sd_f=169.6571579),  # M n=1, F n=2
    "imtp::rfd 150ms":                                            dict(mean_m=2289.17726,    sd_m=1143.08825,     mean_f=1435.371939,     sd_f=39.71505631),  # M n=4, F n=2
    "imtp::rfd 150ms left":                                       dict(mean_m=None,          sd_m=None,           mean_f=505.2211808,     sd_f=308.8648717),  # M n=1, F n=2
    "imtp::rfd 150ms right":                                      dict(mean_m=None,          sd_m=None,           mean_f=930.1507587,     sd_f=348.579928),  # M n=1, F n=2
    "imtp::rfd 150ms si":                                         dict(mean_m=None,          sd_m=None,           mean_f=495.3503941,     sd_f=721.7712849),  # M n=1, F n=2
    "imtp::rfd 200ms":                                            dict(mean_m=2092.260544,   sd_m=877.5043845,    mean_f=1312.801903,     sd_f=4.388034668),  # M n=4, F n=2
    "imtp::rfd 200ms left":                                       dict(mean_m=None,          sd_m=None,           mean_f=428.6176189,     sd_f=270.4327818),  # M n=1, F n=2
    "imtp::rfd 200ms right":                                      dict(mean_m=None,          sd_m=None,           mean_f=884.1842837,     sd_f=274.8208165),  # M n=1, F n=2
    "imtp::rfd 200ms si":                                         dict(mean_m=None,          sd_m=None,           mean_f=1107.200325,     sd_f=1596.544946),  # M n=1, F n=2
    "imtp::rfd 250ms":                                            dict(mean_m=1970.134079,   sd_m=815.9803817,    mean_f=1285.229051,     sd_f=129.5226987),  # M n=4, F n=2
    "imtp::rfd 250ms left":                                       dict(mean_m=None,          sd_m=None,           mean_f=485.3836032,     sd_f=155.8402311),  # M n=1, F n=2
    "imtp::rfd 250ms right":                                      dict(mean_m=None,          sd_m=None,           mean_f=799.8454478,     sd_f=285.3629298),  # M n=1, F n=2
    "imtp::rfd 250ms si":                                         dict(mean_m=None,          sd_m=None,           mean_f=-400.5394956,    sd_f=548.8353899),  # M n=1, F n=2
    "imtp::rfd 50ms":                                             dict(mean_m=2835.6288,     sd_m=2197.806306,    mean_f=1170.536476,     sd_f=203.6669679),  # M n=4, F n=2
    "imtp::rfd 50ms left":                                        dict(mean_m=None,          sd_m=None,           mean_f=230.4054623,     sd_f=588.3240916),  # M n=1, F n=2
    "imtp::rfd 50ms right":                                       dict(mean_m=None,          sd_m=None,           mean_f=940.1310136,     sd_f=384.6571237),  # M n=1, F n=2
    "imtp::rfd 50ms si":                                          dict(mean_m=None,          sd_m=None,           mean_f=-443.0035877,    sd_f=595.0290178),  # M n=1, F n=2
    "imtp::rfd impulse":                                          dict(mean_m=486.7024503,   sd_m=333.604297,     mean_f=1070.128969,     sd_f=1219.793413),  # M n=4, F n=2
    "imtp::steadiness rsme force":                                dict(mean_m=222.2822953,   sd_m=107.3294751,    mean_f=170.3985365,     sd_f=122.3414751),  # M n=4, F n=2
    "imtp::steadiness rsme rfd":                                  dict(mean_m=1172.726018,   sd_m=357.2253186,    mean_f=1371.188091,     sd_f=915.3075407),  # M n=4, F n=2
    "imtp::system weight":                                        dict(mean_m=741.4949394,   sd_m=85.98184294,    mean_f=671.8184515,     sd_f=180.576873),  # M n=4, F n=2
    "imtp::time to force end of rise":                            dict(mean_m=0.6416883681,  sd_m=0.2742220921,   mean_f=0.5569878472,    sd_f=0.1575645058),  # M n=4, F n=2
    "imtp::time to peak force":                                   dict(mean_m=1.643424479,   sd_m=0.1679089381,   mean_f=2.118185764,     sd_f=0.6375623382),  # M n=4, F n=2
    "imtp::time to peak rfd":                                     dict(mean_m=0.2881293403,  sd_m=0.2637101095,   mean_f=0.7021267361,    sd_f=0.6972244729),  # M n=4, F n=2
    "sj::avg braking force sym. index":                           dict(mean_m=None,          sd_m=None,           mean_f=None,            sd_f=None),  # M n=1, F n=0
    "sj::avg braking power sym. index":                           dict(mean_m=None,          sd_m=None,           mean_f=None,            sd_f=None),  # M n=1, F n=0
    "sj::avg eccentric force":                                    dict(mean_m=None,          sd_m=None,           mean_f=None,            sd_f=None),  # M n=1, F n=0
    "sj::avg eccentric force sym. index":                         dict(mean_m=None,          sd_m=None,           mean_f=None,            sd_f=None),  # M n=1, F n=0
    "sj::avg eccentric power":                                    dict(mean_m=None,          sd_m=None,           mean_f=None,            sd_f=None),  # M n=1, F n=0
    "sj::avg eccentric power sym. index":                         dict(mean_m=None,          sd_m=None,           mean_f=None,            sd_f=None),  # M n=1, F n=0
    "sj::avg eccentric velocity":                                 dict(mean_m=None,          sd_m=None,           mean_f=None,            sd_f=None),  # M n=1, F n=0
    "sj::avg landing rfd":                                        dict(mean_m=66455.22483,   sd_m=59481.54858,    mean_f=24592.46452,     sd_f=14561.91258),  # M n=27, F n=9
    "sj::avg landing rfd sym. index":                             dict(mean_m=1.941948333,   sd_m=17.12381183,    mean_f=-10.51419501,    sd_f=27.0343544),  # M n=27, F n=9
    "sj::avg propulsive force sym. index":                        dict(mean_m=1.509201002,   sd_m=2.902780245,    mean_f=1.316526312,     sd_f=2.97018552),  # M n=7, F n=2
    "sj::avg propulsive power sym. index":                        dict(mean_m=1.645403656,   sd_m=3.902927212,    mean_f=0.1633876971,    sd_f=1.06862291),  # M n=7, F n=2
    "sj::avg. braking force":                                     dict(mean_m=None,          sd_m=None,           mean_f=None,            sd_f=None),  # M n=1, F n=0
    "sj::avg. braking power":                                     dict(mean_m=None,          sd_m=None,           mean_f=None,            sd_f=None),  # M n=1, F n=0
    "sj::avg. braking velocity":                                  dict(mean_m=None,          sd_m=None,           mean_f=None,            sd_f=None),  # M n=1, F n=0
    "sj::avg. deceleration force":                                dict(mean_m=None,          sd_m=None,           mean_f=None,            sd_f=None),  # M n=1, F n=0
    "sj::avg. propulsive force":                                  dict(mean_m=1103.981251,   sd_m=115.6970527,    mean_f=872.6906517,     sd_f=159.5629918),  # M n=27, F n=9
    "sj::avg. propulsive velocity":                               dict(mean_m=0.9043906923,  sd_m=0.2164830142,   mean_f=0.8829883677,    sd_f=0.1553736904),  # M n=27, F n=9
    "sj::avg. rfd":                                               dict(mean_m=2577.588271,   sd_m=1131.941334,    mean_f=2317.386525,     sd_f=1465.498323),  # M n=27, F n=9
    "sj::avg. rfd sym. index":                                    dict(mean_m=3.275115309,   sd_m=7.197301885,    mean_f=0.0320884763,    sd_f=8.132098173),  # M n=27, F n=9
    "sj::body mass":                                              dict(mean_m=75.76320071,   sd_m=5.842504793,    mean_f=61.1036917,      sd_f=10.00188568),  # M n=27, F n=9
    "sj::body weight":                                            dict(mean_m=742.9830432,   sd_m=57.2953489,     mean_f=599.2225519,     sd_f=98.08481633),  # M n=27, F n=9
    "sj::body weight sd":                                         dict(mean_m=7.241847483,   sd_m=1.174356915,    mean_f=7.009421562,     sd_f=0.0239365289),  # M n=27, F n=9
    "sj::braking duration":                                       dict(mean_m=None,          sd_m=None,           mean_f=None,            sd_f=None),  # M n=1, F n=0
    "sj::braking end time":                                       dict(mean_m=None,          sd_m=None,           mean_f=None,            sd_f=None),  # M n=1, F n=0
    "sj::braking impulse":                                        dict(mean_m=None,          sd_m=None,           mean_f=None,            sd_f=None),  # M n=1, F n=0
    "sj::braking impulse sym. index":                             dict(mean_m=None,          sd_m=None,           mean_f=None,            sd_f=None),  # M n=1, F n=0
    "sj::braking rfd":                                            dict(mean_m=None,          sd_m=None,           mean_f=None,            sd_f=None),  # M n=1, F n=0
    "sj::braking rfd sym. index":                                 dict(mean_m=None,          sd_m=None,           mean_f=None,            sd_f=None),  # M n=1, F n=0
    "sj::braking work":                                           dict(mean_m=None,          sd_m=None,           mean_f=None,            sd_f=None),  # M n=1, F n=0
    "sj::braking work sym. index":                                dict(mean_m=None,          sd_m=None,           mean_f=None,            sd_f=None),  # M n=1, F n=0
    "sj::contact time":                                           dict(mean_m=0.5536702521,  sd_m=0.2910460394,   mean_f=0.4235436049,    sd_f=0.09010963073),  # M n=27, F n=9
    "sj::decel rfd":                                              dict(mean_m=None,          sd_m=None,           mean_f=None,            sd_f=None),  # M n=1, F n=0
    "sj::decel rfd sym. index":                                   dict(mean_m=None,          sd_m=None,           mean_f=None,            sd_f=None),  # M n=1, F n=0
    "sj::deceleration duration":                                  dict(mean_m=None,          sd_m=None,           mean_f=None,            sd_f=None),  # M n=1, F n=0
    "sj::deceleration impulse":                                   dict(mean_m=None,          sd_m=None,           mean_f=None,            sd_f=None),  # M n=1, F n=0
    "sj::displacement depth":                                     dict(mean_m=None,          sd_m=None,           mean_f=None,            sd_f=None),  # M n=1, F n=0
    "sj::eccentric impulse":                                      dict(mean_m=None,          sd_m=None,           mean_f=None,            sd_f=None),  # M n=1, F n=0
    "sj::eccentric impulse sym. index":                           dict(mean_m=None,          sd_m=None,           mean_f=None,            sd_f=None),  # M n=1, F n=0
    "sj::eccentric rfd":                                          dict(mean_m=None,          sd_m=None,           mean_f=None,            sd_f=None),  # M n=1, F n=0
    "sj::eccentric rfd sym. index":                               dict(mean_m=None,          sd_m=None,           mean_f=None,            sd_f=None),  # M n=1, F n=0
    "sj::eccentric work":                                         dict(mean_m=None,          sd_m=None,           mean_f=None,            sd_f=None),  # M n=1, F n=0
    "sj::eccentric work sym. index":                              dict(mean_m=None,          sd_m=None,           mean_f=None,            sd_f=None),  # M n=1, F n=0
    "sj::flight threshold":                                       dict(mean_m=4.639361827,   sd_m=1.603406866,    mean_f=4.079162014,     sd_f=1.243226378),  # M n=27, F n=9
    "sj::flight time":                                            dict(mean_m=0.4256321091,  sd_m=0.0545236893,   mean_f=0.3649106358,    sd_f=0.04339469498),  # M n=27, F n=9
    "sj::force at min displacement":                              dict(mean_m=None,          sd_m=None,           mean_f=None,            sd_f=None),  # M n=1, F n=0
    "sj::force peak power":                                       dict(mean_m=1426.161179,   sd_m=124.1471959,    mean_f=1120.476382,     sd_f=186.1460847),  # M n=27, F n=9
    "sj::initiation threshold":                                   dict(mean_m=761.5015618,   sd_m=60.64756734,    mean_f=619.2225519,     sd_f=98.08481633),  # M n=27, F n=9
    "sj::jump height ni":                                         dict(mean_m=22.74195755,   sd_m=4.780110693,    mean_f=16.68299108,     sd_f=4.793616252),  # M n=27, F n=9
    "sj::jump momentum":                                          dict(mean_m=158.5285033,   sd_m=18.87356223,    mean_f=109.6261079,     sd_f=25.31793426),  # M n=27, F n=9
    "sj::jump start time":                                        dict(mean_m=0.5787138745,  sd_m=0.1004295513,   mean_f=0.5962735556,    sd_f=0.09205373372),  # M n=27, F n=9
    "sj::jump threshold time":                                    dict(mean_m=0.5787138745,  sd_m=0.1004295513,   mean_f=0.5962735556,    sd_f=0.09205373372),  # M n=27, F n=9
    "sj::landing peak force time":                                dict(mean_m=1.621789975,   sd_m=0.289669497,    mean_f=1.460799861,     sd_f=0.1554393235),  # M n=27, F n=9
    "sj::landing rfd 0-20ms":                                     dict(mean_m=91186.0055,    sd_m=77590.06594,    mean_f=51933.67368,     sd_f=22205.17808),  # M n=11, F n=2
    "sj::landing rfd 0-20ms sym. index":                          dict(mean_m=8.747025829,   sd_m=27.46967303,    mean_f=-1.222824309,    sd_f=11.45799795),  # M n=11, F n=2
    "sj::landing rfd 0-40ms":                                     dict(mean_m=49529.64941,   sd_m=24664.28338,    mean_f=38297.02821,     sd_f=25472.27639),  # M n=11, F n=2
    "sj::landing rfd 0-40ms sym. index":                          dict(mean_m=6.481921379,   sd_m=21.08530671,    mean_f=-1.144306991,    sd_f=12.8102625),  # M n=11, F n=2
    "sj::landing rfd 0-60ms":                                     dict(mean_m=33157.10647,   sd_m=12775.40795,    mean_f=26480.74393,     sd_f=12314.83408),  # M n=11, F n=2
    "sj::landing rfd 0-60ms sym. index":                          dict(mean_m=6.471960744,   sd_m=17.88794839,    mean_f=2.795205673,     sd_f=7.468879681),  # M n=11, F n=2
    "sj::landing rfd 0-80ms":                                     dict(mean_m=22592.01287,   sd_m=5459.541469,    mean_f=17391.96286,     sd_f=2626.929903),  # M n=11, F n=2
    "sj::landing rfd 0-80ms sym. index":                          dict(mean_m=6.713995407,   sd_m=20.65225128,    mean_f=-3.73606799,     sd_f=13.76551237),  # M n=11, F n=2
    "sj::landing time":                                           dict(mean_m=1.558024384,   sd_m=0.2786957827,   mean_f=1.384727944,     sd_f=0.1595076544),  # M n=27, F n=9
    "sj::left avg braking force":                                 dict(mean_m=None,          sd_m=None,           mean_f=None,            sd_f=None),  # M n=1, F n=0
    "sj::left avg braking power":                                 dict(mean_m=None,          sd_m=None,           mean_f=None,            sd_f=None),  # M n=1, F n=0
    "sj::left avg eccentric force":                               dict(mean_m=None,          sd_m=None,           mean_f=None,            sd_f=None),  # M n=1, F n=0
    "sj::left avg eccentric power":                               dict(mean_m=None,          sd_m=None,           mean_f=None,            sd_f=None),  # M n=1, F n=0
    "sj::left avg landing rfd":                                   dict(mean_m=38705.8312,    sd_m=30166.38542,    mean_f=12330.94638,     sd_f=7868.112017),  # M n=27, F n=9
    "sj::left avg propulsive force":                              dict(mean_m=559.994377,    sd_m=36.42217062,    mean_f=482.7275617,     sd_f=131.4789062),  # M n=7, F n=2
    "sj::left avg propulsive power":                              dict(mean_m=579.5715332,   sd_m=134.6721833,    mean_f=459.1464304,     sd_f=149.0578793),  # M n=7, F n=2
    "sj::left avg rfd":                                           dict(mean_m=1326.748146,   sd_m=559.8801556,    mean_f=1171.859356,     sd_f=752.8596072),  # M n=27, F n=9
    "sj::left braking impulse":                                   dict(mean_m=None,          sd_m=None,           mean_f=None,            sd_f=None),  # M n=1, F n=0
    "sj::left braking rfd":                                       dict(mean_m=None,          sd_m=None,           mean_f=None,            sd_f=None),  # M n=1, F n=0
    "sj::left braking work":                                      dict(mean_m=None,          sd_m=None,           mean_f=None,            sd_f=None),  # M n=1, F n=0
    "sj::left decel rfd":                                         dict(mean_m=None,          sd_m=None,           mean_f=None,            sd_f=None),  # M n=1, F n=0
    "sj::left eccentric impulse":                                 dict(mean_m=None,          sd_m=None,           mean_f=None,            sd_f=None),  # M n=1, F n=0
    "sj::left eccentric rfd":                                     dict(mean_m=None,          sd_m=None,           mean_f=None,            sd_f=None),  # M n=1, F n=0
    "sj::left eccentric work":                                    dict(mean_m=None,          sd_m=None,           mean_f=None,            sd_f=None),  # M n=1, F n=0
    "sj::left landing rfd 0-20ms":                                dict(mean_m=42412.40807,   sd_m=32485.5178,     mean_f=23188.07032,     sd_f=9402.78562),  # M n=11, F n=2
    "sj::left landing rfd 0-40ms":                                dict(mean_m=25558.79503,   sd_m=11547.68991,    mean_f=19411.90505,     sd_f=14562.31693),  # M n=11, F n=2
    "sj::left landing rfd 0-60ms":                                dict(mean_m=16983.43498,   sd_m=6403.736675,    mean_f=13898.65531,     sd_f=7276.688807),  # M n=11, F n=2
    "sj::left landing rfd 0-80ms":                                dict(mean_m=11842.72887,   sd_m=2981.910343,    mean_f=8403.845195,     sd_f=2508.774894),  # M n=11, F n=2
    "sj::left net impulse":                                       dict(mean_m=81.52155246,   sd_m=12.5758124,     mean_f=54.11953353,     sd_f=14.89648153),  # M n=27, F n=9
    "sj::left p1 impulse":                                        dict(mean_m=163.4438322,   sd_m=92.5156367,     mean_f=94.91025958,     sd_f=19.17524142),  # M n=27, F n=9
    "sj::left p2 impulse":                                        dict(mean_m=110.7142904,   sd_m=23.36149862,    mean_f=83.48325254,     sd_f=22.72201317),  # M n=27, F n=9
    "sj::left peak braking force":                                dict(mean_m=None,          sd_m=None,           mean_f=None,            sd_f=None),  # M n=1, F n=0
    "sj::left peak braking power":                                dict(mean_m=None,          sd_m=None,           mean_f=None,            sd_f=None),  # M n=1, F n=0
    "sj::left peak eccentric force":                              dict(mean_m=None,          sd_m=None,           mean_f=None,            sd_f=None),  # M n=1, F n=0
    "sj::left peak eccentric power":                              dict(mean_m=None,          sd_m=None,           mean_f=None,            sd_f=None),  # M n=1, F n=0
    "sj::left peak force":                                        dict(mean_m=778.9680291,   sd_m=73.03420802,    mean_f=595.2582782,     sd_f=115.0965168),  # M n=27, F n=9
    "sj::left peak landing force":                                dict(mean_m=2203.158993,   sd_m=720.8758495,    mean_f=1142.516095,     sd_f=429.7805767),  # M n=27, F n=9
    "sj::left peak propulsive force":                             dict(mean_m=748.4766212,   sd_m=36.42664515,    mean_f=620.4156684,     sd_f=170.9141821),  # M n=7, F n=2
    "sj::left peak propulsive power":                             dict(mean_m=1396.357393,   sd_m=155.9267918,    mean_f=1127.268391,     sd_f=329.5692561),  # M n=7, F n=2
    "sj::left propulsive impulse":                                dict(mean_m=274.1581318,   sd_m=89.16900245,    mean_f=178.3934325,     sd_f=39.3840174),  # M n=27, F n=9
    "sj::left propulsive rfd":                                    dict(mean_m=1358.362646,   sd_m=410.1825976,    mean_f=738.2507669,     sd_f=329.7591101),  # M n=7, F n=2
    "sj::left propulsive work":                                   dict(mean_m=228.4251297,   sd_m=31.1626978,     mean_f=210.8985137,     sd_f=52.92524469),  # M n=7, F n=2
    "sj::left time to peak braking force":                        dict(mean_m=None,          sd_m=None,           mean_f=None,            sd_f=None),  # M n=1, F n=0
    "sj::left time to peak braking power":                        dict(mean_m=None,          sd_m=None,           mean_f=None,            sd_f=None),  # M n=1, F n=0
    "sj::left time to peak eccentric force":                      dict(mean_m=None,          sd_m=None,           mean_f=None,            sd_f=None),  # M n=1, F n=0
    "sj::left time to peak eccentric power":                      dict(mean_m=None,          sd_m=None,           mean_f=None,            sd_f=None),  # M n=1, F n=0
    "sj::left time to peak force":                                dict(mean_m=0.4247767644,  sd_m=0.2912027943,   mean_f=0.3130665185,    sd_f=0.1058363117),  # M n=27, F n=9
    "sj::left time to peak landing force":                        dict(mean_m=0.06507721193, sd_m=0.02583297058,  mean_f=0.080557,        sd_f=0.01846041773),  # M n=27, F n=9
    "sj::left time to peak power":                                dict(mean_m=0.4165079762,  sd_m=0.1705274409,   mean_f=0.3966145833,    sd_f=0.03793333253),  # M n=7, F n=2
    "sj::left time to peak propulsive force":                     dict(mean_m=0.2825716071,  sd_m=0.1354070871,   mean_f=0.3739583333,    sd_f=0.0427210347),  # M n=7, F n=2
    "sj::left time to peak propulsive power":                     dict(mean_m=0.3407143254,  sd_m=0.09103428553,  mean_f=0.3966145833,    sd_f=0.03793333253),  # M n=7, F n=2
    "sj::min braking velocity":                                   dict(mean_m=None,          sd_m=None,           mean_f=None,            sd_f=None),  # M n=1, F n=0
    "sj::min eccentric velocity":                                 dict(mean_m=None,          sd_m=None,           mean_f=None,            sd_f=None),  # M n=1, F n=0
    "sj::min unweight force":                                     dict(mean_m=None,          sd_m=None,           mean_f=None,            sd_f=None),  # M n=1, F n=0
    "sj::net impulse":                                            dict(mean_m=158.5284755,   sd_m=18.87375128,    mean_f=109.6253561,     sd_f=25.31829244),  # M n=27, F n=9
    "sj::net impulse sym. index":                                 dict(mean_m=-0.1632456611, sd_m=8.511626796,    mean_f=-2.229356907,    sd_f=6.86668988),  # M n=27, F n=9
    "sj::p1 avg force":                                           dict(mean_m=1061.263069,   sd_m=141.7616559,    mean_f=858.9371096,     sd_f=164.8549039),  # M n=27, F n=9
    "sj::p1 avg power":                                           dict(mean_m=411.0548706,   sd_m=285.7568388,    mean_f=373.4600945,     sd_f=117.6405421),  # M n=7, F n=2
    "sj::p1 avg velocity":                                        dict(mean_m=0.3381537293,  sd_m=0.1971183021,   mean_f=0.3751169167,    sd_f=0.0006952188402),  # M n=7, F n=2
    "sj::p1 duration":                                            dict(mean_m=0.3505392027,  sd_m=0.2971368458,   mean_f=0.2343168395,    sd_f=0.06953483156),  # M n=27, F n=9
    "sj::p1 impulse":                                             dict(mean_m=75.63812837,   sd_m=14.54937046,    mean_f=53.81727709,     sd_f=11.57518137),  # M n=27, F n=9
    "sj::p1 impulse sym. index":                                  dict(mean_m=-0.6575733325, sd_m=4.506905116,    mean_f=-1.110788553,    sd_f=6.283894262),  # M n=27, F n=9
    "sj::p1 p2 duration ratio":                                   dict(mean_m=2.041046066,   sd_m=1.916252169,    mean_f=1.259223067,     sd_f=0.3742088431),  # M n=27, F n=9
    "sj::p1 p2 force ratio":                                      dict(mean_m=0.8840607486,  sd_m=0.110376057,    mean_f=0.9551002767,    sd_f=0.05827163104),  # M n=27, F n=9
    "sj::p1 p2 power ratio":                                      dict(mean_m=0.2059284465,  sd_m=0.10507288,     mean_f=0.2563302103,    sd_f=0.006424906549),  # M n=7, F n=2
    "sj::p1 p2 velocity ratio":                                   dict(mean_m=0.1884686697,  sd_m=0.0695120559,   mean_f=0.2462195859,    sd_f=0.01229344301),  # M n=7, F n=2
    "sj::p1 peak force":                                          dict(mean_m=1260.228257,   sd_m=141.158552,     mean_f=1045.179625,     sd_f=330.6789843),  # M n=7, F n=2
    "sj::p1 peak power":                                          dict(mean_m=1127.735078,   sd_m=470.5443888,    mean_f=878.9416438,     sd_f=313.1094928),  # M n=7, F n=2
    "sj::p1 peak velocity":                                       dict(mean_m=0.8846505598,  sd_m=0.3192124839,   mean_f=0.9028274361,    sd_f=0.02544848583),  # M n=7, F n=2
    "sj::p2 avg force":                                           dict(mean_m=1202.237542,   sd_m=94.07212642,    mean_f=897.4738477,     sd_f=153.5161105),  # M n=27, F n=9
    "sj::p2 avg power":                                           dict(mean_m=1878.801449,   sd_m=302.6877032,    mean_f=1465.352166,     sd_f=498.915536),  # M n=7, F n=2
    "sj::p2 avg velocity":                                        dict(mean_m=1.695561974,   sd_m=0.2748198863,   mean_f=1.526112017,     sd_f=0.07939200611),  # M n=7, F n=2
    "sj::p2 duration":                                            dict(mean_m=0.1834804424,  sd_m=0.03835450993,  mean_f=0.1892267654,    sd_f=0.03603029625),  # M n=27, F n=9
    "sj::p2 impulse":                                             dict(mean_m=82.90289106,   sd_m=12.67142933,    mean_f=55.80905674,     sd_f=13.9477748),  # M n=27, F n=9
    "sj::p2 impulse sym. index":                                  dict(mean_m=0.4892826249,  sd_m=3.639329128,    mean_f=-1.84434509,     sd_f=4.053632579),  # M n=27, F n=9
    "sj::p2 peak force":                                          dict(mean_m=1468.355877,   sd_m=103.2780733,    mean_f=1235.804142,     sd_f=346.6429334),  # M n=7, F n=2
    "sj::p2 peak power":                                          dict(mean_m=2784.953844,   sd_m=334.767345,     mean_f=2259.821092,     sd_f=658.3217138),  # M n=7, F n=2
    "sj::p2 peak velocity":                                       dict(mean_m=2.284505347,   sd_m=0.2109500588,   mean_f=2.078896029,     sd_f=0.04878919831),  # M n=7, F n=2
    "sj::peak braking force":                                     dict(mean_m=None,          sd_m=None,           mean_f=None,            sd_f=None),  # M n=1, F n=0
    "sj::peak braking force sym. index":                          dict(mean_m=None,          sd_m=None,           mean_f=None,            sd_f=None),  # M n=1, F n=0
    "sj::peak braking power":                                     dict(mean_m=None,          sd_m=None,           mean_f=None,            sd_f=None),  # M n=1, F n=0
    "sj::peak braking power sym. index":                          dict(mean_m=None,          sd_m=None,           mean_f=None,            sd_f=None),  # M n=1, F n=0
    "sj::peak eccentric force":                                   dict(mean_m=None,          sd_m=None,           mean_f=None,            sd_f=None),  # M n=1, F n=0
    "sj::peak eccentric force sym. index":                        dict(mean_m=None,          sd_m=None,           mean_f=None,            sd_f=None),  # M n=1, F n=0
    "sj::peak eccentric power":                                   dict(mean_m=None,          sd_m=None,           mean_f=None,            sd_f=None),  # M n=1, F n=0
    "sj::peak eccentric power sym. index":                        dict(mean_m=None,          sd_m=None,           mean_f=None,            sd_f=None),  # M n=1, F n=0
    "sj::peak force":                                             dict(mean_m=1556.621658,   sd_m=157.8230068,    mean_f=1201.169865,     sd_f=217.4253696),  # M n=27, F n=9
    "sj::peak force sym. index":                                  dict(mean_m=0.02079738149, sd_m=3.235433178,    mean_f=-1.141216242,    sd_f=2.810589888),  # M n=27, F n=9
    "sj::peak force time":                                        dict(mean_m=1.007465644,   sd_m=0.2825752274,   mean_f=0.91048975,      sd_f=0.1613168664),  # M n=27, F n=9
    "sj::peak landing force":                                     dict(mean_m=3737.177157,   sd_m=942.270203,     mean_f=2211.911516,     sd_f=631.8509775),  # M n=27, F n=9
    "sj::peak landing force sym. index":                          dict(mean_m=1.147876195,   sd_m=11.51847565,    mean_f=-6.270332825,    sd_f=18.67054052),  # M n=27, F n=9
    "sj::peak power":                                             dict(mean_m=2869.835945,   sd_m=423.7999192,    mean_f=1998.40565,      sd_f=437.5792853),  # M n=27, F n=9
    "sj::peak propulsive force":                                  dict(mean_m=1556.621658,   sd_m=157.8230068,    mean_f=1201.169865,     sd_f=217.4253696),  # M n=27, F n=9
    "sj::peak propulsive force sym. index":                       dict(mean_m=1.314634984,   sd_m=2.03849846,     mean_f=0.3666019126,    sd_f=0.4245663875),  # M n=7, F n=2
    "sj::peak propulsive power":                                  dict(mean_m=2869.835945,   sd_m=423.7999192,    mean_f=1998.40565,      sd_f=437.5792853),  # M n=27, F n=9
    "sj::peak propulsive power sym. index":                       dict(mean_m=0.3007462562,  sd_m=2.943177653,    mean_f=-0.429205719,    sd_f=0.3046863487),  # M n=7, F n=2
    "sj::peak propulsive velocity":                               dict(mean_m=2.258961556,   sd_m=0.205514052,    mean_f=1.990276469,     sd_f=0.2279566154),  # M n=27, F n=9
    "sj::peak velocity":                                          dict(mean_m=2.258961556,   sd_m=0.205514052,    mean_f=1.990276469,     sd_f=0.2279566154),  # M n=27, F n=9
    "sj::propulsive duration":                                    dict(mean_m=0.5340200463,  sd_m=0.2901994169,   mean_f=0.4235436049,    sd_f=0.09010963073),  # M n=27, F n=9
    "sj::propulsive impulse":                                     dict(mean_m=158.5409423,   sd_m=18.87994496,    mean_f=109.6261079,     sd_f=25.31793426),  # M n=27, F n=9
    "sj::propulsive impulse sym. index":                          dict(mean_m=-0.2875600828, sd_m=3.875472494,    mean_f=-1.517069212,    sd_f=4.719621943),  # M n=27, F n=9
    "sj::propulsive rfd":                                         dict(mean_m=2665.542095,   sd_m=835.426219,     mean_f=1487.147777,     sd_f=612.2512417),  # M n=7, F n=2
    "sj::propulsive rfd sym. index":                              dict(mean_m=5.834031425,   sd_m=6.789991683,    mean_f=-1.81723519,     sd_f=4.030329949),  # M n=7, F n=2
    "sj::propulsive start time":                                  dict(mean_m=47.26620931,   sd_m=29.31089311,    mean_f=76.09882812,     sd_f=34.90732062),  # M n=6, F n=2
    "sj::propulsive work":                                        dict(mean_m=476.395772,    sd_m=86.83881731,    mean_f=318.1589754,     sd_f=95.81763359),  # M n=27, F n=9
    "sj::propulsive work sym. index":                             dict(mean_m=1.645403656,   sd_m=3.902927212,    mean_f=0.1633876971,    sd_f=1.06862291),  # M n=7, F n=2
    "sj::rel. avg. deceleration force":                           dict(mean_m=None,          sd_m=None,           mean_f=None,            sd_f=None),  # M n=1, F n=0
    "sj::rel. avg. propulsive force":                             dict(mean_m=15.31636724,   sd_m=1.68841496,     mean_f=13.97550292,     sd_f=0.410944432),  # M n=7, F n=2
    "sj::rel. min unweight force":                                dict(mean_m=None,          sd_m=None,           mean_f=None,            sd_f=None),  # M n=1, F n=0
    "sj::rel. propulsive impulse":                                dict(mean_m=2.137440537,   sd_m=0.2325741004,   mean_f=1.938277467,     sd_f=0.0423013109),  # M n=7, F n=2
    "sj::relative force at min displacement":                     dict(mean_m=None,          sd_m=None,           mean_f=None,            sd_f=None),  # M n=1, F n=0
    "sj::relative peak force":                                    dict(mean_m=1.953290574,   sd_m=0.1961146067,   mean_f=1.845298151,     sd_f=0.01573908904),  # M n=11, F n=2
    "sj::relative peak landing force":                            dict(mean_m=5.017122391,   sd_m=1.18385825,     mean_f=3.678111557,     sd_f=0.8618930639),  # M n=27, F n=9
    "sj::relative peak power":                                    dict(mean_m=38.03051655,   sd_m=5.827358728,    mean_f=32.78699559,     sd_f=5.646548802),  # M n=27, F n=9
    "sj::right avg braking force":                                dict(mean_m=None,          sd_m=None,           mean_f=None,            sd_f=None),  # M n=1, F n=0
    "sj::right avg braking power":                                dict(mean_m=None,          sd_m=None,           mean_f=None,            sd_f=None),  # M n=1, F n=0
    "sj::right avg eccentric force":                              dict(mean_m=None,          sd_m=None,           mean_f=None,            sd_f=None),  # M n=1, F n=0
    "sj::right avg eccentric power":                              dict(mean_m=None,          sd_m=None,           mean_f=None,            sd_f=None),  # M n=1, F n=0
    "sj::right avg landing rfd":                                  dict(mean_m=36682.68796,   sd_m=27321.05606,    mean_f=16436.8626,      sd_f=11473.19306),  # M n=27, F n=9
    "sj::right avg propulsive force":                             dict(mean_m=544.1916374,   sd_m=51.43605091,    mean_f=474.3873708,     sd_f=156.1276722),  # M n=7, F n=2
    "sj::right avg propulsive power":                             dict(mean_m=563.7425165,   sd_m=148.1737742,    mean_f=459.3579434,     sd_f=158.4354193),  # M n=7, F n=2
    "sj::right avg rfd":                                          dict(mean_m=1251.729706,   sd_m=565.7146443,    mean_f=1164.236438,     sd_f=745.8469952),  # M n=27, F n=9
    "sj::right braking impulse":                                  dict(mean_m=None,          sd_m=None,           mean_f=None,            sd_f=None),  # M n=1, F n=0
    "sj::right braking rfd":                                      dict(mean_m=None,          sd_m=None,           mean_f=None,            sd_f=None),  # M n=1, F n=0
    "sj::right braking work":                                     dict(mean_m=None,          sd_m=None,           mean_f=None,            sd_f=None),  # M n=1, F n=0
    "sj::right decel rfd":                                        dict(mean_m=None,          sd_m=None,           mean_f=None,            sd_f=None),  # M n=1, F n=0
    "sj::right eccentric impulse":                                dict(mean_m=None,          sd_m=None,           mean_f=None,            sd_f=None),  # M n=1, F n=0
    "sj::right eccentric rfd":                                    dict(mean_m=None,          sd_m=None,           mean_f=None,            sd_f=None),  # M n=1, F n=0
    "sj::right eccentric work":                                   dict(mean_m=None,          sd_m=None,           mean_f=None,            sd_f=None),  # M n=1, F n=0
    "sj::right landing rfd 0-20ms":                               dict(mean_m=48773.59713,   sd_m=46433.2498,     mean_f=28745.60337,     sd_f=12802.39246),  # M n=11, F n=2
    "sj::right landing rfd 0-40ms":                               dict(mean_m=23970.85484,   sd_m=13868.77032,    mean_f=18885.12316,     sd_f=10909.95946),  # M n=11, F n=2
    "sj::right landing rfd 0-60ms":                               dict(mean_m=16173.6718,    sd_m=7543.309141,    mean_f=12582.08862,     sd_f=5038.145277),  # M n=11, F n=2
    "sj::right landing rfd 0-80ms":                               dict(mean_m=10749.28401,   sd_m=3896.260218,    mean_f=8988.117662,     sd_f=118.1550086),  # M n=11, F n=2
    "sj::right net impulse":                                      dict(mean_m=80.03803418,   sd_m=12.68521187,    mean_f=55.50702622,     sd_f=10.84682906),  # M n=27, F n=9
    "sj::right p1 impulse":                                       dict(mean_m=171.5648648,   sd_m=124.803678,     mean_f=97.61804952,     sd_f=23.93912747),  # M n=27, F n=9
    "sj::right p2 impulse":                                       dict(mean_m=109.3819641,   sd_m=21.03447508,    mean_f=86.11795456,     sd_f=20.97580198),  # M n=27, F n=9
    "sj::right peak braking force":                               dict(mean_m=None,          sd_m=None,           mean_f=None,            sd_f=None),  # M n=1, F n=0
    "sj::right peak braking power":                               dict(mean_m=None,          sd_m=None,           mean_f=None,            sd_f=None),  # M n=1, F n=0
    "sj::right peak eccentric force":                             dict(mean_m=None,          sd_m=None,           mean_f=None,            sd_f=None),  # M n=1, F n=0
    "sj::right peak eccentric power":                             dict(mean_m=None,          sd_m=None,           mean_f=None,            sd_f=None),  # M n=1, F n=0
    "sj::right peak force":                                       dict(mean_m=780.5194173,   sd_m=92.03768091,    mean_f=606.7263876,     sd_f=104.2146346),  # M n=27, F n=9
    "sj::right peak landing force":                               dict(mean_m=2113.596145,   sd_m=589.1963363,    mean_f=1297.789871,     sd_f=423.4437578),  # M n=27, F n=9
    "sj::right peak propulsive force":                            dict(mean_m=730.3127069,   sd_m=57.64394034,    mean_f=616.5552443,     sd_f=174.9698784),  # M n=7, F n=2
    "sj::right peak propulsive power":                            dict(mean_m=1390.900981,   sd_m=187.432276,     mean_f=1135.96354,      sd_f=325.6429613),  # M n=7, F n=2
    "sj::right propulsive impulse":                               dict(mean_m=280.946866,    sd_m=123.2462906,    mean_f=183.735967,      sd_f=39.08318942),  # M n=27, F n=9
    "sj::right propulsive rfd":                                   dict(mean_m=1221.410057,   sd_m=389.9776682,    mean_f=752.7847223,     sd_f=282.8058422),  # M n=7, F n=2
    "sj::right propulsive work":                                  dict(mean_m=220.852806,    sd_m=29.92643479,    mean_f=210.8827089,     sd_f=57.30464894),  # M n=7, F n=2
    "sj::right time to peak braking force":                       dict(mean_m=None,          sd_m=None,           mean_f=None,            sd_f=None),  # M n=1, F n=0
    "sj::right time to peak braking power":                       dict(mean_m=None,          sd_m=None,           mean_f=None,            sd_f=None),  # M n=1, F n=0
    "sj::right time to peak eccentric force":                     dict(mean_m=None,          sd_m=None,           mean_f=None,            sd_f=None),  # M n=1, F n=0
    "sj::right time to peak eccentric power":                     dict(mean_m=None,          sd_m=None,           mean_f=None,            sd_f=None),  # M n=1, F n=0
    "sj::right time to peak force":                               dict(mean_m=0.4336034311,  sd_m=0.2871182245,   mean_f=0.314059821,     sd_f=0.1079975116),  # M n=27, F n=9
    "sj::right time to peak landing force":                       dict(mean_m=0.06523257716, sd_m=0.02375642998,  mean_f=0.07759295679,   sd_f=0.02171167726),  # M n=27, F n=9
    "sj::right time to peak power":                               dict(mean_m=0.4153777381,  sd_m=0.1683251739,   mean_f=0.4009548611,    sd_f=0.04210722673),  # M n=7, F n=2
    "sj::right time to peak propulsive force":                    dict(mean_m=0.297036131,   sd_m=0.1134803649,   mean_f=0.3790798611,    sd_f=0.04799978324),  # M n=7, F n=2
    "sj::right time to peak propulsive power":                    dict(mean_m=0.3395840873,  sd_m=0.08987766823,  mean_f=0.4009548611,    sd_f=0.04210722673),  # M n=7, F n=2
    "sj::rsi":                                                    dict(mean_m=0.9416250317,  sd_m=0.2622126586,   mean_f=0.9192111796,    sd_f=0.2653281536),  # M n=27, F n=9
    "sj::rsi modified":                                           dict(mean_m=0.4985853221,  sd_m=0.1623735605,   mean_f=0.419537213,     sd_f=0.1597472635),  # M n=27, F n=9
    "sj::takeoff time":                                           dict(mean_m=1.132374373,   sd_m=0.2859457702,   mean_f=1.019816012,     sd_f=0.1445875913),  # M n=27, F n=9
    "sj::takeoff velocity":                                       dict(mean_m=2.095731639,   sd_m=0.2248656665,   mean_f=1.789730456,     sd_f=0.2650855794),  # M n=27, F n=9
    "sj::time to peak braking force":                             dict(mean_m=None,          sd_m=None,           mean_f=None,            sd_f=None),  # M n=1, F n=0
    "sj::time to peak braking force sym. index":                  dict(mean_m=None,          sd_m=None,           mean_f=None,            sd_f=None),  # M n=1, F n=0
    "sj::time to peak braking power":                             dict(mean_m=None,          sd_m=None,           mean_f=None,            sd_f=None),  # M n=1, F n=0
    "sj::time to peak braking power sym. index":                  dict(mean_m=None,          sd_m=None,           mean_f=None,            sd_f=None),  # M n=1, F n=0
    "sj::time to peak eccentric force":                           dict(mean_m=None,          sd_m=None,           mean_f=None,            sd_f=None),  # M n=1, F n=0
    "sj::time to peak eccentric force sym. index":                dict(mean_m=None,          sd_m=None,           mean_f=None,            sd_f=None),  # M n=1, F n=0
    "sj::time to peak eccentric power":                           dict(mean_m=None,          sd_m=None,           mean_f=None,            sd_f=None),  # M n=1, F n=0
    "sj::time to peak eccentric power sym. index":                dict(mean_m=None,          sd_m=None,           mean_f=None,            sd_f=None),  # M n=1, F n=0
    "sj::time to peak force":                                     dict(mean_m=0.4287488992,  sd_m=0.2882742649,   mean_f=0.3142169537,    sd_f=0.1061251701),  # M n=27, F n=9
    "sj::time to peak landing force":                             dict(mean_m=0.06375275206, sd_m=0.02341296642,  mean_f=0.07607012037,   sd_f=0.01796971642),  # M n=27, F n=9
    "sj::time to peak landing force sym. index":                  dict(mean_m=-0.9656932594, sd_m=8.899962468,    mean_f=2.506705355,     sd_f=6.838840174),  # M n=27, F n=9
    "sj::time to peak power":                                     dict(mean_m=0.4788426852,  sd_m=0.2918946865,   mean_f=0.3477872932,    sd_f=0.09275028303),  # M n=27, F n=9
    "sj::time to peak power sym. index":                          dict(mean_m=0.07031089471, sd_m=0.5980272194,   mean_f=-0.5114153625,   sd_f=0.4776475584),  # M n=7, F n=2
    "sj::time to peak propulsive force":                          dict(mean_m=0.2843157937,  sd_m=0.1335913535,   mean_f=0.3766927083,    sd_f=0.04511488578),  # M n=7, F n=2
    "sj::time to peak propulsive force sym. index":               dict(mean_m=-6.060775262,  sd_m=14.23698333,    mean_f=-0.651507373,    sd_f=0.6161741089),  # M n=7, F n=2
    "sj::time to peak propulsive power":                          dict(mean_m=0.339846627,   sd_m=0.09028689665,  mean_f=0.3984809028,    sd_f=0.04008166043),  # M n=7, F n=2
    "sj::time to peak propulsive power sym. index":               dict(mean_m=0.1598958681,  sd_m=0.6769157428,   mean_f=-0.5114153625,   sd_f=0.4776475584),  # M n=7, F n=2
    "sj::time to peak si":                                        dict(mean_m=-1.631348822,  sd_m=4.322821011,    mean_f=-0.02544237919,  sd_f=1.084641849),  # M n=27, F n=9
    "sj::unweighted duration":                                    dict(mean_m=None,          sd_m=None,           mean_f=None,            sd_f=None),  # M n=1, F n=0
    "sj::velocity peak power":                                    dict(mean_m=2.005845514,   sd_m=0.1786534979,   mean_f=1.77782144,      sd_f=0.2183704348),  # M n=27, F n=9
}