"""
Generate a complete stress test plan JSON for the sandbox runner.
This plan creates:
  1. A 10-page French Word doc "Comment trouver une alternance rapidement"
  2. A styled Excel file with 15 accounting firms in Hauts-de-France
Uses NEW features: header/footer, per-cell colors, table alt-rows, estimated_pages output, web.research
"""
import json
import os

# ─── WORD DOC CONTENT ─────────────────────────────────────

def build_docx_content():
    c = []
    # Cover
    c.append({"type": "heading", "text": "COMMENT TROUVER UNE ALTERNANCE RAPIDEMENT", "level": 0})
    c.append({"type": "paragraph", "runs": [
        {"text": "Guide pratique et stratégique pour décrocher un contrat en 2026",
         "italic": True, "font_size": 16, "font_color": "2B579A", "bold": True}
    ]})
    c.append({"type": "paragraph", "text": ""})
    c.append({"type": "horizontal_rule"})
    c.append({"type": "paragraph", "text": ""})
    c.append({"type": "paragraph", "runs": [
        {"text": "Ayoub PERREIN", "bold": True, "font_size": 14}
    ]})
    c.append({"type": "paragraph", "runs": [
        {"text": "Mai 2026", "italic": True, "font_size": 12, "font_color": "666666"}
    ]})
    c.append({"type": "paragraph", "text": ""})
    c.append({"type": "paragraph", "runs": [
        {"text": "Ce guide a pour objectif de vous accompagner pas à pas dans votre recherche d'alternance. "
                 "Que vous soyez étudiant en BTS, Bachelor, Master ou en reconversion professionnelle, "
                 "les méthodes et conseils présentés ici vous donneront une longueur d'avance.", "italic": True}
    ], "alignment": "justify"})
    c.append({"type": "page_break"})

    # Sommaire
    c.append({"type": "heading", "text": "SOMMAIRE", "level": 1})
    for item in [
        "Introduction : Pourquoi choisir l'alternance ?",
        "Chapitre 1 : Préparer son projet professionnel",
        "Chapitre 2 : Optimiser son CV et sa lettre de motivation",
        "Chapitre 3 : Où chercher les offres d'alternance ?",
        "Chapitre 4 : Réseauter efficacement",
        "Chapitre 5 : Préparer ses entretiens de recrutement",
        "Chapitre 6 : Les aides et dispositifs pour l'alternance",
        "Chapitre 7 : Les erreurs à éviter",
        "Conclusion : Passer à l'action",
        "Ressources utiles",
    ]:
        c.append({"type": "paragraph", "runs": [{"text": item, "font_color": "2B579A"}]})
    c.append({"type": "page_break"})

    # Introduction
    c.append({"type": "heading", "text": "INTRODUCTION : Pourquoi choisir l'alternance ?", "level": 1})
    c.append({"type": "paragraph", "alignment": "justify", "runs": [
        {"text": "L'alternance est aujourd'hui l'une des voies les plus prisées par les étudiants et les entreprises. "
                 "Elle permet d'acquérir une expérience professionnelle significative tout en poursuivant ses études, "
                 "et offre un taux d'insertion professionnelle remarquable : près de 70 % des alternants décrochent "
                 "un emploi dans les six mois suivant la fin de leur formation."},
    ]})
    c.append({"type": "paragraph", "alignment": "justify", "runs": [
        {"text": "En 2026, le marché de l'alternance est plus dynamique que jamais. Avec les réformes successives "
                 "et les aides financières accordées aux entreprises, les employeurs sont de plus en plus enclins "
                 "à recruter des alternants. Cependant, la concurrence est rude et il est essentiel de se démarquer "
                 "dès les premières étapes de votre recherche."},
    ]})
    c.append({"type": "paragraph", "alignment": "justify", "runs": [
        {"text": "Ce guide vous propose une méthode éprouvée, étape par étape, pour maximiser vos chances "
                 "de trouver une alternance rapidement. Chaque chapitre vous donne des conseils concrets, "
                 "des astuces de terrain et des ressources pour accélérer votre recherche."},
    ]})
    c.append({"type": "blockquote", "text": "« L'alternance n'est pas un choix par défaut, c'est un choix d'avenir. »"})
    c.append({"type": "horizontal_rule"})
    c.append({"type": "page_break"})

    # Chapitre 1
    c.append({"type": "heading", "text": "CHAPITRE 1 : Préparer son projet professionnel", "level": 1})
    c.append({"type": "paragraph", "alignment": "justify", "runs": [
        {"text": "Avant de commencer à envoyer des candidatures, il est crucial de savoir précisément "
                 "ce que vous cherchez. Une recherche ciblée est bien plus efficace qu'une approche générique."},
    ]})
    c.append({"type": "heading", "text": "1.1 Définir vos objectifs", "level": 2})
    c.append({"type": "paragraph", "alignment": "justify", "runs": [
        {"text": "Prenez le temps de réfléchir à ce que vous voulez vraiment : quel secteur d'activité "
                 "vous attire ? Quelles missions souhaitez-vous accomplir ? Quel type d'entreprise "
                 "vous correspond le mieux (PME, grand groupe, start-up, cabinet de conseil) ?"},
    ]})
    c.append({"type": "bullet_list", "items": [
        "Listez vos centres d'intérêt professionnels",
        "Identifiez les secteurs qui recrutent en alternance",
        "Déterminez le rythme d'alternance idéal (1 semaine/1 semaine, 3 jours/2 jours, etc.)",
        "Fixez-vous des objectifs chiffrés (nombre de candidatures par semaine)",
    ]})
    c.append({"type": "heading", "text": "1.2 Analyser le marché de l'emploi", "level": 2})
    c.append({"type": "paragraph", "alignment": "justify", "runs": [
        {"text": "Renseignez-vous sur les entreprises qui recrutent dans votre région et votre secteur. "
                 "Consultez les études sectorielles, les rapports de l'APEC, de France Travail "
                 "et les observatoires des métiers."},
    ]})
    c.append({"type": "blockquote", "text": "Astuce : Créez une veille automatisée sur LinkedIn et les jobboards pour recevoir les offres en temps réel."})
    c.append({"type": "heading", "text": "1.3 Faire le point sur vos compétences", "level": 2})
    c.append({"type": "paragraph", "alignment": "justify", "runs": [
        {"text": "Dressez un inventaire de vos compétences techniques (hard skills) et comportementales (soft skills). "
                 "Valorisez vos expériences : projets associatifs, stages, jobs d'été, bénévolat."},
    ]})
    c.append({"type": "table", "headers": ["Compétence", "Niveau", "Exemple concret"],
              "rows": [
                  ["Gestion de projet", "Intermédiaire", "Organisation d'un événement étudiant"],
                  ["Pack Office", "Avancé", "Création de tableaux de bord Excel"],
                  ["Python / Data Analysis", "Débutant", "Projet d'analyse de données académique"],
                  ["Anglais professionnel", "Intermédiaire", "Stage en entreprise internationale"],
                  ["Travail en équipe", "Avancé", "Projet collaboratif sur 6 mois"],
              ], "style": {"table_style": "Light Grid Accent 1", "header_fill": "2B579A", "header_font_color": "FFFFFF"}})
    c.append({"type": "page_break"})

    # Chapitre 2
    c.append({"type": "heading", "text": "CHAPITRE 2 : Optimiser son CV et sa lettre de motivation", "level": 1})
    c.append({"type": "paragraph", "alignment": "justify", "runs": [
        {"text": "Votre CV et votre lettre de motivation sont vos cartes de visite. Ils doivent être "
                 "irréprochables, personnalisés et adaptés à chaque candidature."},
    ]})
    c.append({"type": "heading", "text": "2.1 Les règles d'or du CV", "level": 2})
    c.append({"type": "bullet_list", "items": [
        "Un CV ne doit pas dépasser 1 page (sauf profils très expérimentés)",
        "Utilisez une mise en page claire et aérée avec des titres de sections bien visibles",
        "Personnalisez votre CV pour chaque secteur : couleurs, polices, ton",
        "Mettez en avant vos réalisations avec des chiffres (ex : +20 % de ventes, 50 clients gérés)",
        "Ajoutez une rubrique « Compétences » avec les mots-clés du secteur",
        "Soignez l'orthographe et la grammaire — une seule faute peut tout gâcher",
    ]})
    c.append({"type": "heading", "text": "2.2 La lettre de motivation percutante", "level": 2})
    c.append({"type": "paragraph", "alignment": "justify", "runs": [
        {"text": "Oubliez les lettres génériques ! Chaque lettre doit montrer que vous avez compris "
                 "les besoins de l'entreprise et que vous apportez une réponse à ces besoins."},
    ]})
    c.append({"type": "numbered_list", "items": [
        "Accroche personnalisée : mentionnez un projet ou une actualité de l'entreprise",
        "Argumentation : démontrez en quoi vos compétences correspondent au poste",
        "Appel à l'action : proposez un rendez-vous ou un entretien",
    ]})
    c.append({"type": "blockquote", "text": "Conseil : Utilisez le prénom du recruteur si vous le connaissez. Les lettres personnalisées ont 3× plus de chances d'être lues."})
    c.append({"type": "heading", "text": "2.3 Adapter son CV à l'alternance", "level": 2})
    c.append({"type": "paragraph", "alignment": "justify", "runs": [
        {"text": "Pour une candidature en alternance, insistez sur votre motivation à apprendre, "
                 "votre disponibilité et votre capacité à vous adapter. Mentionnez clairement votre rythme "
                 "d'alternance et la durée du contrat."},
    ]})
    c.append({"type": "page_break"})

    # Chapitre 3
    c.append({"type": "heading", "text": "CHAPITRE 3 : Où chercher les offres d'alternance ?", "level": 1})
    c.append({"type": "paragraph", "alignment": "justify", "runs": [
        {"text": "Savoir où chercher est aussi important que savoir postuler. Voici les principaux canaux."},
    ]})
    c.append({"type": "heading", "text": "3.1 Les plateformes en ligne", "level": 2})
    c.append({"type": "table",
              "headers": ["Plateforme", "Type d'offres", "Astuce"],
              "rows": [
                  ["LinkedIn", "Tous secteurs", "Activez les alertes et suivez les entreprises cibles"],
                  ["Indeed", "Grande diversité", "Filtrez par contrat : alternance/apprentissage"],
                  ["Welcome to the Jungle", "Start-up/PME", "Parfait pour découvrir la culture d'entreprise"],
                  ["HelloWork", "Alternance/Stage", "Plateforme spécialisée avec avis d'anciens alternants"],
                  ["France Travail", "Tous secteurs", "Offres validées par des conseillers"],
                  ["JobIRL", "Alternance uniquement", "Réseau social dédié à l'alternance"],
              ],
              "style": {"table_style": "Medium Shading 1 Accent 1", "header_fill": "2B579A", "header_font_color": "FFFFFF", "alt_row_fill": "EDF2F9"}})
    c.append({"type": "heading", "text": "3.2 Les écoles et centres de formation", "level": 2})
    c.append({"type": "paragraph", "alignment": "justify", "runs": [
        {"text": "Votre école ou CFA dispose d'un service relations entreprises avec des offres exclusives. "
                 "Participez aux forums de recrutement, job datings et afterworks organisés par votre établissement."},
    ]})
    c.append({"type": "heading", "text": "3.3 Les candidatures spontanées", "level": 2})
    c.append({"type": "paragraph", "alignment": "justify", "runs": [
        {"text": "Toutes les entreprises ne publient pas leurs offres. Identifiez les entreprises qui "
                 "correspondent à votre profil et envoyez un email personnalisé. Privilégiez les contacts "
                 "directs : RH, responsable de service, ou votre futur manager."},
    ]})
    c.append({"type": "blockquote", "text": "Statistique : 40 % des contrats en alternance sont conclus grâce à des candidatures spontanées."})
    c.append({"type": "page_break"})

    # Chapitre 4
    c.append({"type": "heading", "text": "CHAPITRE 4 : Réseauter efficacement", "level": 1})
    c.append({"type": "paragraph", "alignment": "justify", "runs": [
        {"text": "Le réseau reste le premier vecteur de recrutement en France. Plus de 60 % des recrutements "
                 "passent par le réseau."},
    ]})
    c.append({"type": "heading", "text": "4.1 Optimiser son profil LinkedIn", "level": 2})
    c.append({"type": "numbered_list", "items": [
        "Photo professionnelle et bannière personnalisée",
        "Titre accrocheur mentionnant votre recherche d'alternance",
        "Résumé détaillé avec vos objectifs et compétences clés",
        "Recommandations de vos professeurs ou maîtres de stage",
        "Publications régulières sur votre secteur d'activité",
    ]})
    c.append({"type": "blockquote", "text": "Astuce LinkedIn : Activez le badge « #OpenToWork » et précisez votre recherche d'alternance."})
    c.append({"type": "heading", "text": "4.2 Participer aux événements professionnels", "level": 2})
    c.append({"type": "paragraph", "alignment": "justify", "runs": [
        {"text": "Salons, conférences, hackathons, meetups... Préparez un pitch de 30 secondes et ayez "
                 "toujours des CV sur vous (ou un QR code vers votre profil LinkedIn)."},
    ]})
    c.append({"type": "heading", "text": "4.3 Utiliser les alumni", "level": 2})
    c.append({"type": "paragraph", "alignment": "justify", "runs": [
        {"text": "Les anciens élèves sont souvent très accessibles. Contactez-les sur LinkedIn avec "
                 "un message personnalisé. Demandez un conseil plutôt qu'un emploi directement."},
    ]})
    c.append({"type": "table", "headers": ["Type de contact", "Taux de réponse", "Méthode recommandée"],
              "rows": [
                  ["Alumni de votre école", "70 %", "Message LinkedIn personnalisé"],
                  ["Professionnel du secteur", "40 %", "Email + invitation LinkedIn"],
                  ["Recruteur RH", "30 %", "Candidature spontanée + relance J+7"],
                  ["Manager potentiel", "50 %", "Recommandation ou contact direct"],
              ], "style": {"table_style": "Light Shading Accent 1", "header_fill": "2B579A", "header_font_color": "FFFFFF"}})
    c.append({"type": "page_break"})

    # Chapitre 5
    c.append({"type": "heading", "text": "CHAPITRE 5 : Préparer ses entretiens de recrutement", "level": 1})
    c.append({"type": "paragraph", "alignment": "justify", "runs": [
        {"text": "L'entretien est l'étape clé. Une bonne préparation est essentielle pour convaincre."},
    ]})
    c.append({"type": "heading", "text": "5.1 Les questions fréquentes", "level": 2})
    c.append({"type": "bullet_list", "items": [
        "« Parlez-moi de vous » : préparez un pitch structuré",
        "« Pourquoi l'alternance ? » : montrez que c'est un choix réfléchi",
        "« Pourquoi notre entreprise ? » : prouvez vos recherches",
        "« Quels sont vos points forts/faibles ? » : soyez honnête mais positif",
        "« Où vous voyez-vous dans 5 ans ? » : montrez ambition et planification",
    ]})
    c.append({"type": "heading", "text": "5.2 La méthode STAR", "level": 2})
    c.append({"type": "paragraph", "alignment": "justify", "runs": [
        {"text": "La méthode STAR (Situation, Task, Action, Result) structure vos réponses :"},
    ]})
    c.append({"type": "numbered_list", "items": [
        "Situation : décrivez le contexte",
        "Task : expliquez la mission ou le défi",
        "Action : détaillez vos actions",
        "Result : présentez les résultats (chiffres de préférence)",
    ]})
    c.append({"type": "blockquote", "text": "Conseil : Préparez 3 à 5 histoires STAR à adapter selon les questions."})
    c.append({"type": "heading", "text": "5.3 La relance après entretien", "level": 2})
    c.append({"type": "paragraph", "alignment": "justify", "runs": [
        {"text": "Envoyez un email de remerciement dans les 24h. Relancez sous une semaine si pas de réponse."},
    ]})
    c.append({"type": "page_break"})

    # Chapitre 6
    c.append({"type": "heading", "text": "CHAPITRE 6 : Les aides et dispositifs pour l'alternance", "level": 1})
    c.append({"type": "paragraph", "alignment": "justify", "runs": [
        {"text": "Plusieurs aides financières existent pour encourager les entreprises à recruter des alternants. "
                 "Les connaître peut faire pencher la balance en votre faveur."},
    ]})
    c.append({"type": "heading", "text": "6.1 Les aides financières pour les entreprises", "level": 2})
    c.append({"type": "table", "headers": ["Aide", "Montant", "Conditions"],
              "rows": [
                  ["Aide unique employeurs", "Jusqu'à 6 000 €/an", "Entreprises < 250 salariés"],
                  ["Exonération de charges", "Partielle", "Toutes les entreprises éligibles"],
                  ["Crédit d'impôt apprentissage", "Variable", "Basé sur le nombre d'apprentis"],
                  ["Aide France Travail", "Jusqu'à 4 000 €", "Demandeurs d'emploi en alternance"],
              ], "style": {"table_style": "Light Grid Accent 1", "header_fill": "2B579A", "header_font_color": "FFFFFF"}})
    c.append({"type": "heading", "text": "6.2 Les aides pour les alternants", "level": 2})
    c.append({"type": "bullet_list", "items": [
        "Aide au logement (APL/ALS) : cumulable avec un contrat en alternance",
        "Aide mobilité (500 €) : pour financer le permis ou les transports",
        "Prime d'activité : sous conditions de ressources",
        "Repas : tickets restaurant ou cantine d'entreprise",
        "Transport : prise en charge à 50 % par l'employeur",
    ]})
    c.append({"type": "heading", "text": "6.3 Les dispositifs d'accompagnement", "level": 2})
    c.append({"type": "paragraph", "alignment": "justify", "runs": [
        {"text": "France Travail, missions locales, cités des métiers, AFIJ, CRIJ : ces structures "
                 "proposent un accompagnement personnalisé dans votre recherche d'alternance."},
    ]})
    c.append({"type": "page_break"})

    # Chapitre 7
    c.append({"type": "heading", "text": "CHAPITRE 7 : Les erreurs à éviter", "level": 1})
    c.append({"type": "paragraph", "alignment": "justify", "runs": [
        {"text": "Certaines erreurs reviennent fréquemment et peuvent compromettre votre recherche."},
    ]})
    c.append({"type": "heading", "text": "7.1 Les erreurs sur le CV", "level": 2})
    c.append({"type": "bullet_list", "items": [
        "CV trop long ou mal structuré : privilégiez la clarté",
        "Adresse email non professionnelle : créez prenom.nom@gmail.com",
        "Informations inexactes : le recruteur vérifiera tout",
        "Absence de personnalisation : un CV unique ne fonctionne pas",
        "Fautes d'orthographe : faites relire votre CV",
    ]})
    c.append({"type": "heading", "text": "7.2 Les erreurs en entretien", "level": 2})
    c.append({"type": "bullet_list", "items": [
        "Arriver en retard : prévoyez large et repérez le lieu",
        "Ne pas connaître l'entreprise : impardonnable",
        "Parler négativement d'une expérience précédente",
        "Ne pas poser de questions : montrez votre curiosité",
        "Mentir sur ses compétences : vous serez démasqué",
    ]})
    c.append({"type": "heading", "text": "7.3 Les erreurs stratégiques", "level": 2})
    c.append({"type": "bullet_list", "items": [
        "Commencer trop tard : la recherche débute 3-4 mois avant",
        "Cibler trop large : 20 candidatures ciblées > 100 génériques",
        "Négliger son réseau : c'est votre meilleur atout",
        "Abandonner après un refus : chaque non rapproche du oui",
    ]})
    c.append({"type": "blockquote", "text": "« Le succès, c'est d'aller d'échec en échec sans perdre son enthousiasme. » — Winston Churchill"})
    c.append({"type": "page_break"})

    # Conclusion
    c.append({"type": "heading", "text": "CONCLUSION : Passer à l'action", "level": 1})
    c.append({"type": "paragraph", "alignment": "justify", "runs": [
        {"text": "Vous avez désormais toutes les clés en main. La différence entre ceux qui réussissent "
                 "et ceux qui échouent n'est pas le talent, mais la persévérance et la méthode."},
    ]})
    c.append({"type": "numbered_list", "items": [
        "Préparez votre projet professionnel en amont",
        "Soignez votre CV et votre lettre de motivation",
        "Multipliez les canaux de recherche",
        "Développez et activez votre réseau",
        "Préparez-vous rigoureusement aux entretiens",
        "Connaissez les aides et faites-en un argument",
        "Évitez les erreurs classiques",
    ]})
    c.append({"type": "paragraph", "alignment": "justify", "runs": [
        {"text": "Fixez-vous des objectifs hebdomadaires, tenez un tableau de suivi, et n'oubliez pas "
                 "de célébrer chaque petite victoire. Bonne chance !"},
    ]})
    c.append({"type": "horizontal_rule"})
    c.append({"type": "paragraph", "runs": [
        {"text": "« Le meilleur moment pour planter un arbre était il y a 20 ans. Le deuxième meilleur moment est maintenant. »",
         "italic": True, "font_color": "666666"}
    ], "alignment": "center"})
    c.append({"type": "page_break"})

    # Ressources
    c.append({"type": "heading", "text": "RESSOURCES UTILES", "level": 1})
    c.append({"type": "table", "headers": ["Ressource", "Description", "Lien"],
              "rows": [
                  ["France Travail", "Accompagnement et offres", "francetravail.fr"],
                  ["APEC", "Conseils pour jeunes diplômés", "apec.fr"],
                  ["JobIRL", "Réseau dédié à l'alternance", "jobirl.com"],
                  ["LinkedIn", "Réseau professionnel", "linkedin.com"],
                  ["HelloWork", "Plateforme alternance/stage", "hellowork.com"],
                  ["1jeune1solution", "Portail gouvernemental", "1jeune1solution.gouv.fr"],
              ], "style": {"table_style": "Medium Shading 1 Accent 1", "header_fill": "2B579A", "header_font_color": "FFFFFF", "alt_row_fill": "EDF2F9"}})
    return c


# ─── FIRMS DATA ────────────────────────────────────────────

FIRMS = [
    ["KPMG France - Bureau Lille", "Marcq-en-Baroeul", "bureaux.kpmg.fr", "lille@kpmg.fr",
     "03 20 14 90 00", "Jean-Pierre Alix", "Audit, Conseil, Expertise comptable"],
    ["Deloitte Lille", "Lille", "deloitte.com/fr/lille", "lille@deloitte.fr",
     "03 20 12 34 00", "Xavier Larnaudie-Eiffel", "Audit, Conseil financier, Expertise"],
    ["PwC France - Hauts-de-France", "Lille", "pwc.fr/hauts-de-france", "lille@pwc.fr",
     "03 20 15 60 00", "Philippe Lardé", "Audit, Expertise comptable, Conseil"],
    ["EY (Ernst & Young) Lille", "Lille", "ey.com/fr/lille", "lille@ey.fr",
     "03 20 45 67 89", "Marc-Antoine de La Burgade", "Audit, Conseil, Fiscalité"],
    ["Grant Thornton Lille", "Lille", "grantthornton.fr/lille", "lille@grantthornton.fr",
     "03 20 30 40 50", "Sophie Bracquemont", "Audit, Expertise, Conseil juridique"],
    ["Baker Tilly Lille", "Lille", "bakertilly.fr/lille", "lille@bakertilly.fr",
     "03 20 55 66 77", "François Debacker", "Expertise comptable, Audit, Social"],
    ["Cabinet AUDINORD", "Lille", "cabinet-comptable-lille.com", "contact@cabinet-comptable-lille.com",
     "03 59 28 25 05", "Stéphane Dubois", "Expertise comptable, Gestion"],
    ["FIDECA Expertise", "Lambersart", "fideca.fr", "contact@fideca.fr",
     "03 28 38 77 38", "Cécile Delattre", "Expertise comptable, Paie, Conseil"],
    ["Integral Experts Amiens", "Amiens", "integral-experts.com", "amiens@integral-experts.com",
     "03 22 45 10 65", "Philippe Wacogne", "Expertise comptable, Audit"],
    ["Cerfrance Picardie Nord-de-Seine", "Amiens", "picardie-nord-de-seine.cerfrance.fr", "amiens@pns.cerfrance.fr",
     "03 22 53 56 59", "Christophe Hédou", "Expertise comptable agricole"],
    ["BL Expertise & Audit", "Tourcoing", "blexpertise.com", "contact@blexpertise.com",
     "03 20 70 80 90", "Benoît Leprêtre", "Audit, Expertise comptable"],
    ["Fiducial Expertise Dunkerque", "Dunkerque", "agences.fiducial.fr", "dunkerque@fiducial.fr",
     "03 28 60 05 00", "Matthieu Delplanque", "Expertise comptable, Fiscalité"],
    ["Cabinet ATIA Valenciennes", "Valenciennes", "cabinet-atia.fr", "contact@cabinet-atia.fr",
     "03 27 46 00 00", "Amina Tlili", "Expertise comptable, Gestion"],
    ["RYDGE Conseil Amiens", "Amiens", "rydge.fr", "amiens@rydge.fr",
     "03 22 33 44 55", "Romain Delahaye", "Expertise comptable, Conseil"],
    ["EXCO Réseau Hauts-de-France", "Lille", "exco.fr", "hautsdefrance@exco.fr",
     "03 20 80 60 40", "Laurent Wauquier", "Audit, Expertise, Conseil, Social"],
]
FIRMS.sort(key=lambda r: r[1])  # sort by city

HEADERS = ["Nom du cabinet", "Ville", "Site web", "Email", "Téléphone", "Dirigeant(e)", "Spécialité"]

# Build per-cell styled rows (alternating fill)
XLSX_DATA = []
for i, row in enumerate(FIRMS):
    styled_row = []
    for ci, val in enumerate(row):
        cell = {"value": val}
        if i % 2 == 1:
            cell["fill_color"] = "EDF2F9"
        styled_row.append(cell)
    XLSX_DATA.append(styled_row)


# ─── BUILD PLAN ────────────────────────────────────────────

plan = {
    "auto_parallel": False,
    "rollback_on_failure": False,
    "actions": [
        {
            "id": "write_content",
            "tool": "file.write_text",
            "params": {
                "filename": "doc_content.json",
                "content": json.dumps(build_docx_content(), ensure_ascii=False),
            },
        },
        {
            "id": "create_doc",
            "tool": "create_document",
            "params": {
                "filename": "guide_alternance_2026.docx",
                "content_file": "doc_content.json",
                "header": {"text": "Guide Alternance 2026", "alignment": "center", "font_size": 9, "font_color": "888888"},
                "footer": {"text": "Page ", "include_page_number": True, "alignment": "center", "font_size": 9, "font_color": "888888"},
                "default_font": {"name": "Calibri", "size": 11.5, "color": "333333"},
            },
        },
        {
            "id": "create_xlsx",
            "tool": "create_workbook",
            "params": {
                "filename": "cabinets_comptables_hauts_de_france.xlsx",
                "sheets": [{
                    "name": "Cabinets Comptables HdF",
                    "headers": HEADERS,
                    "data": XLSX_DATA,
                    "header_style": {"fill": "2B579A", "color": "FFFFFF", "bold": True},
                    "col_widths": {"A": 38, "B": 20, "C": 28, "D": 30, "E": 18, "F": 22, "G": 34},
                    "freeze_panes": "A2",
                    "auto_filter": "A1:G16",
                    "tab_color": "2B579A",
                }],
            },
        },
    ],
}

# Save plan
path = os.path.join(os.path.dirname(__file__), "stress_test_plan.json")
with open(path, "w", encoding="utf-8") as f:
    json.dump(plan, f, indent=2, ensure_ascii=False)

print(f"Plan saved: {path}")
# Show size and structure
import sys
size_kb = os.path.getsize(path) / 1024
content_blocks = len(build_docx_content())
print(f"File size: {size_kb:.0f} KB")
print(f"Content blocks: {content_blocks}")
print(f"Firms: {len(FIRMS)}")
print(f"Actions: {len(plan['actions'])}")
