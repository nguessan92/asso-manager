-- 1. Table des associations (vos clients SaaS)
CREATE TABLE IF NOT EXISTS associations (
    id SERIAL PRIMARY KEY,
    nom VARCHAR(150) NOT NULL,
    sigle VARCHAR(30),
    devise VARCHAR(10) NOT NULL DEFAULT 'XOF',
    cotisation_mensuelle_defaut NUMERIC(14, 2) NOT NULL DEFAULT 0,
    statut VARCHAR(20) NOT NULL DEFAULT 'EN_ATTENTE' CHECK (statut IN ('EN_ATTENTE', 'ACTIF', 'SUSPENDU')),
    created_at TIMESTAMP WITH TIME ZONE DEFAULT CURRENT_TIMESTAMP
);

-- 2. Utilisateurs de la plateforme (Super Admin + Bureaux des associations)
CREATE TABLE IF NOT EXISTS utilisateurs (
    id SERIAL PRIMARY KEY,
    association_id INT REFERENCES associations(id) ON DELETE CASCADE, -- NULL uniquement pour le Super Admin
    nom_complet VARCHAR(150) NOT NULL,
    email VARCHAR(150) UNIQUE NOT NULL,
    telephone VARCHAR(30),
    mot_de_passe_hash TEXT NOT NULL,
    role VARCHAR(20) NOT NULL CHECK (role IN ('SUPER_ADMIN', 'ADMIN_ASSO', 'TRESORIER', 'LECTEUR')),
    actif BOOLEAN NOT NULL DEFAULT TRUE,
    created_at TIMESTAMP WITH TIME ZONE DEFAULT CURRENT_TIMESTAMP
);

-- 3. Membres enregistrés dans chaque association
CREATE TABLE IF NOT EXISTS membres (
    id SERIAL PRIMARY KEY,
    association_id INT NOT NULL REFERENCES associations(id) ON DELETE CASCADE,
    matricule VARCHAR(50),
    nom VARCHAR(100) NOT NULL,
    prenoms VARCHAR(150) NOT NULL,
    telephone VARCHAR(30),
    email VARCHAR(150),
    statut VARCHAR(20) NOT NULL DEFAULT 'ACTIF' CHECK (statut IN ('ACTIF', 'INACTIF', 'HONORAIRE')),
    date_adhesion DATE NOT NULL DEFAULT CURRENT_DATE,
    created_at TIMESTAMP WITH TIME ZONE DEFAULT CURRENT_TIMESTAMP,
    UNIQUE (association_id, matricule)
);

-- Index pour accélérer la recherche sur des milliers de membres
CREATE INDEX IF NOT EXISTS idx_membres_asso_nom ON membres(association_id, nom, prenoms);

-- 4. Cotisations mensuelles par membre
CREATE TABLE IF NOT EXISTS cotisations (
    id SERIAL PRIMARY KEY,
    association_id INT NOT NULL REFERENCES associations(id) ON DELETE CASCADE,
    membre_id INT NOT NULL REFERENCES membres(id) ON DELETE RESTRICT,
    annee SMALLINT NOT NULL CHECK (annee BETWEEN 2000 AND 2100),
    mois SMALLINT NOT NULL CHECK (mois BETWEEN 1 AND 12),
    montant NUMERIC(14, 2) NOT NULL CHECK (montant > 0),
    mode_paiement VARCHAR(30) NOT NULL DEFAULT 'ESPECES' CHECK (mode_paiement IN ('ESPECES', 'MOBILE_MONEY', 'VIREMENT', 'CHEQUE')),
    reference_recu VARCHAR(80),
    date_paiement DATE NOT NULL DEFAULT CURRENT_DATE,
    enregistre_par INT REFERENCES utilisateurs(id) ON DELETE SET NULL,
    created_at TIMESTAMP WITH TIME ZONE DEFAULT CURRENT_TIMESTAMP,
    -- Empêche d'enregistrer deux fois le même mois pour un même membre
    UNIQUE (membre_id, annee, mois)
);

CREATE INDEX IF NOT EXISTS idx_cotisations_asso_annee ON cotisations(association_id, annee, mois);

-- 5. Dons (provenant d'un membre ou d'un bienfaiteur externe)
CREATE TABLE IF NOT EXISTS dons (
    id SERIAL PRIMARY KEY,
    association_id INT NOT NULL REFERENCES associations(id) ON DELETE CASCADE,
    membre_id INT REFERENCES membres(id) ON DELETE SET NULL, -- Optionnel si donateur externe
    donateur_nom VARCHAR(150) NOT NULL,
    montant NUMERIC(14, 2) NOT NULL CHECK (montant > 0),
    motif TEXT,
    date_don DATE NOT NULL DEFAULT CURRENT_DATE,
    enregistre_par INT REFERENCES utilisateurs(id) ON DELETE SET NULL,
    created_at TIMESTAMP WITH TIME ZONE DEFAULT CURRENT_TIMESTAMP
);

CREATE INDEX IF NOT EXISTS idx_dons_asso ON dons(association_id, date_don);

-- 6. Dépenses de l'association
CREATE TABLE IF NOT EXISTS depenses (
    id SERIAL PRIMARY KEY,
    association_id INT NOT NULL REFERENCES associations(id) ON DELETE CASCADE,
    libelle VARCHAR(200) NOT NULL,
    categorie VARCHAR(50) NOT NULL DEFAULT 'FONCTIONNEMENT' CHECK (categorie IN ('ASSISTANCE_SOCIALE', 'EVENEMENT', 'FONCTIONNEMENT', 'INVESTISSEMENT', 'AUTRE')),
    montant NUMERIC(14, 2) NOT NULL CHECK (montant > 0),
    beneficiaire VARCHAR(150),
    justificatif_url TEXT,
    date_depense DATE NOT NULL DEFAULT CURRENT_DATE,
    enregistre_par INT REFERENCES utilisateurs(id) ON DELETE SET NULL,
    created_at TIMESTAMP WITH TIME ZONE DEFAULT CURRENT_TIMESTAMP
);

CREATE INDEX IF NOT EXISTS idx_depenses_asso ON depenses(association_id, date_depense);

-- 7. Journal d'audit (traçabilité anti-fraude)
CREATE TABLE IF NOT EXISTS audit_logs (
    id SERIAL PRIMARY KEY,
    association_id INT REFERENCES associations(id) ON DELETE CASCADE,
    utilisateur_id INT REFERENCES utilisateurs(id) ON DELETE SET NULL,
    action VARCHAR(50) NOT NULL,
    table_cible VARCHAR(50) NOT NULL,
    enregistrement_id INT,
    details JSONB,
    created_at TIMESTAMP WITH TIME ZONE DEFAULT CURRENT_TIMESTAMP
);

-- 8. Vue comptable : Balance globale instantanée par association
CREATE OR REPLACE VIEW vue_balances_associations AS
SELECT 
    a.id AS association_id,
    a.nom AS association_nom,
    a.devise,
    COALESCE((SELECT SUM(montant) FROM cotisations c WHERE c.association_id = a.id), 0) AS total_cotisations,
    COALESCE((SELECT SUM(montant) FROM dons d WHERE d.association_id = a.id), 0) AS total_dons,
    COALESCE((SELECT SUM(montant) FROM depenses dep WHERE dep.association_id = a.id), 0) AS total_depenses,
    (
        COALESCE((SELECT SUM(montant) FROM cotisations c WHERE c.association_id = a.id), 0)
        + COALESCE((SELECT SUM(montant) FROM dons d WHERE d.association_id = a.id), 0)
        - COALESCE((SELECT SUM(montant) FROM depenses dep WHERE dep.association_id = a.id), 0)
    ) AS solde_actuel
FROM associations a;

CREATE TABLE IF NOT EXISTS audit_logs (
    id SERIAL PRIMARY KEY,
    association_id INTEGER NOT NULL REFERENCES associations(id) ON DELETE CASCADE,
    utilisateur_id INTEGER REFERENCES utilisateurs(id) ON DELETE SET NULL,
    utilisateur_nom VARCHAR(150) NOT NULL,
    utilisateur_role VARCHAR(50) NOT NULL,
    action VARCHAR(80) NOT NULL,
    entite VARCHAR(80) NOT NULL,
    details TEXT NOT NULL,
    created_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP
);
CREATE INDEX IF NOT EXISTS idx_audit_logs_asso ON audit_logs(association_id, created_at DESC);
