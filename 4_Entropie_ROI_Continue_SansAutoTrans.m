%% Entropie continue ROI sans auto-transition
% Ce script :
% 1) Lit tous les fichiers T localisés dans T_LocalisationFixations_AllConditions_Seg1
% 2) Extrait Participant et Condition à partir du nom du fichier
% 3) Utilise la colonne T.LocalisationFixation
% 4) Calcule :
%       - temps total par ROI
%       - pourcentage de temps par ROI
%       - SGE sur 4 états fixes
%       - GTE sans auto-transition, avec run-length encoding
% 5) Sauvegarde :
%       - un résumé Excel vertical : 1 ligne = 1 Participant x Condition
%       - les probabilités d’occupation par ROI
%       - les matrices de transition sans auto-transition

clear;
clc;
tic;

%% === DOSSIERS ===

baseFolder = 'C:\Users\Public\Documents\1 - ETUDE LABO\____DONNEES_REGROUPEES_NEW_SEGMENTS';

inputTFolder = fullfile(baseFolder, '_E-T_ARTICLE 2', 'T_LocalisationFixations_AllConditions_Seg2');

outputFolder = fullfile(baseFolder, '_E-T_ARTICLE 2', 'ENTROPIE_CONTINUE_SansAutoTransition_Seg2');

if ~exist(outputFolder, 'dir')
    mkdir(outputFolder);
end

outputExcel = fullfile(outputFolder, 'ENTROPIE_CONTINUE_SansAutoTransition_AllConditions_Seg2.xlsx');

%% === PARAMÈTRES ===

% États utilisés pour l’entropie.
% On garde toujours les 4 mêmes états pour assurer la comparabilité.
stateNames = ["Visage", "Seins", "Genital", "HorsZone"];

% Dans le fichier T localisé, le hors-zone peut s’appeler FixationHorsZone.
% On le recode en HorsZone pour les calculs d’entropie.
technicalLabels = ["", "NonTrouveDansGRAD", "Erreur", "missing"];

%% === TROUVER TOUS LES FICHIERS T LOCALISÉS ===

tFiles = dir(fullfile(inputTFolder, '*_T_LocalisationFixations.mat'));

if isempty(tFiles)
    error('Aucun fichier T localisé trouvé dans : %s', inputTFolder);
end

fprintf('Nombre de fichiers T localisés trouvés : %d\n', numel(tFiles));

%% === INITIALISATION ===

finalSummary = table();
errorLog = {};

%% === BOUCLE SUR TOUS LES FICHIERS T ===

for f = 1:numel(tFiles)

    tFileName = tFiles(f).name;
    tFilePath = fullfile(tFiles(f).folder, tFileName);

    try
        fprintf('\nTraitement : %s\n', tFileName);

        %% === EXTRAIRE PARTICIPANT ET CONDITION DU NOM DU FICHIER ===
        % Format attendu :
        % ETS-PS05_PI_EI_T_LocalisationFixations.mat
        % ETS-PS05_NEUTRE_T_LocalisationFixations.mat

        tokens = regexp(tFileName, '(ETS-PS\d+)_(.+)_T_LocalisationFixations\.mat$', 'tokens');

        if isempty(tokens)
            error('Impossible d’extraire Participant et Condition du nom : %s', tFileName);
        end

        Participant = string(tokens{1}{1});
        Condition   = string(tokens{1}{2});

        %% === CHARGER T ===

        loadedT = load(tFilePath);

        if ~isfield(loadedT, 'T')
            error('Le fichier ne contient pas de variable nommée T.');
        end

        T = loadedT.T;

        if isempty(T)
            error('La table T est vide.');
        end

        if ~ismember('LocalisationFixation', T.Properties.VariableNames)
            error('La colonne LocalisationFixation est absente.');
        end

        if ismember('Value_ElapsedTime', T.Properties.VariableNames)
            timeVar = 'Value_ElapsedTime';
        elseif ismember('Time', T.Properties.VariableNames)
            timeVar = 'Time';
        else
            error('Aucune colonne temporelle trouvée dans T.');
        end

        %% === EXTRAIRE ET NETTOYER LA SÉQUENCE DE LOCALISATION ===

        seqRaw = string(T.LocalisationFixation);

        % Recode du hors-zone
        seqRaw(seqRaw == "FixationHorsZone") = "HorsZone";

        % Retirer les labels techniques
        maskValid = ~ismember(seqRaw, technicalLabels) & ~ismissing(seqRaw);

        seq = seqRaw(maskValid);

        if isempty(seq)
            error('Aucune localisation valide après nettoyage.');
        end

        %% === CALCUL DU TEMPS PAR ZONE ===

        % Durée d’une frame estimée par le pas médian.
        timeVals = T.(timeVar);

        if numel(timeVals) >= 2
            dt = median(diff(timeVals), 'omitnan');
        else
            dt = 0.0111; % fallback approx. 90 Hz
        end

        if isnan(dt) || dt <= 0
            dt = 0.0111;
        end

        % On calcule les temps uniquement sur les frames valides.
        tempsParZone = struct();
        pctParZone = struct();

        counts = zeros(numel(stateNames), 1);

        for s = 1:numel(stateNames)
            counts(s) = sum(seq == stateNames(s));
            tempsParZone.(char(stateNames(s))) = counts(s) * dt;
        end

        totalValidFrames = sum(counts);
        totalValidTime = totalValidFrames * dt;

        for s = 1:numel(stateNames)
            if totalValidTime > 0
                pctParZone.(char(stateNames(s))) = ...
                    (tempsParZone.(char(stateNames(s))) / totalValidTime) * 100;
            else
                pctParZone.(char(stateNames(s))) = NaN;
            end
        end

        %% === SGE : SCANPATH GLOBAL ENTROPY SUR 4 ÉTATS FIXES ===

        if totalValidFrames == 0

            SGE = NaN;
            SGE_norm = NaN;
            probs = NaN(numel(stateNames), 1);

        else

            probs = counts / totalValidFrames;
            probs_nonzero = probs(probs > 0);

            SGE = -sum(probs_nonzero .* log2(probs_nonzero));

            % Normalisation absolue sur 4 états
            SGE_norm = SGE / log2(numel(stateNames));

        end

        %% === GTE SANS AUTO-TRANSITION ===
        % On enlève les auto-transitions en compressant les runs :
        % Visage, Visage, Visage, Seins, Seins, Genital
        % devient :
        % Visage, Seins, Genital

        if numel(seq) < 2

            GTE = NaN;
            GTE_norm = NaN;
            transitionCounts = zeros(numel(stateNames));
            transitionProb = zeros(numel(stateNames));

        else

            changeIdx = [true; seq(2:end) ~= seq(1:end-1)];
            seqRLE = seq(changeIdx);

            if numel(seqRLE) < 2

                GTE = 0;
                GTE_norm = 0;
                transitionCounts = zeros(numel(stateNames));
                transitionProb = zeros(numel(stateNames));

            else

                % Convertir les états en indices fixes 1..4
                labelIdx = NaN(numel(seqRLE), 1);

                for s = 1:numel(stateNames)
                    labelIdx(seqRLE == stateNames(s)) = s;
                end

                % Retirer au cas où des labels non reconnus seraient restés
                labelIdx = labelIdx(~isnan(labelIdx));

                transitionCounts = zeros(numel(stateNames));

                for k = 1:(numel(labelIdx)-1)
                    fromState = labelIdx(k);
                    toState   = labelIdx(k+1);

                    transitionCounts(fromState, toState) = ...
                        transitionCounts(fromState, toState) + 1;
                end

                % Probabilités conditionnelles par état de départ
                rowSums = sum(transitionCounts, 2);
                transitionProb = transitionCounts ./ rowSums;
                transitionProb(isnan(transitionProb)) = 0;

                % Distribution pondérée des états de départ
                startCounts = rowSums;
                totalTransitions = sum(startCounts);

                if totalTransitions == 0
                    pStart = zeros(numel(stateNames), 1);
                else
                    pStart = startCounts / totalTransitions;
                end

                % Entropie de transition pondérée
                rowEntropy = zeros(numel(stateNames), 1);

                for s = 1:numel(stateNames)

                    pRow = transitionProb(s, :);
                    pRow_nonzero = pRow(pRow > 0);

                    if isempty(pRow_nonzero)
                        rowEntropy(s) = 0;
                    else
                        rowEntropy(s) = -sum(pRow_nonzero .* log2(pRow_nonzero));
                    end
                end

                GTE = sum(pStart .* rowEntropy);

                % Normalisation absolue sur 4 états
                GTE_norm = GTE / log2(numel(stateNames));

            end
        end

        %% === SAUVEGARDE DES PROBABILITÉS ET TRANSITIONS ===

        safeCondition = char(Condition);

        outputMatFolder = fullfile(outputFolder, safeCondition);

        if ~exist(outputMatFolder, 'dir')
            mkdir(outputMatFolder);
        end

        probFile = fullfile(outputMatFolder, sprintf('%s_%s_Prob.mat', Participant, Condition));
        transFile = fullfile(outputMatFolder, sprintf('%s_%s_TransitionProb_SansAuto.mat', Participant, Condition));

        save(probFile, 'probs', 'counts', 'stateNames');

        save(transFile, 'transitionProb', 'transitionCounts', 'stateNames');

        %% === STOCKAGE RÉSUMÉ ===

        rowStruct = struct();

        rowStruct.Participant = Participant;
        rowStruct.Condition = Condition;

        rowStruct.NFramesTotal = height(T);
        rowStruct.NFramesValid = totalValidFrames;
        rowStruct.dt = dt;

        rowStruct.SGE = SGE;
        rowStruct.SGE_norm = SGE_norm;

        rowStruct.GTE_SansAuto = GTE;
        rowStruct.GTE_SansAuto_norm = GTE_norm;

        rowStruct.TempsVisage = tempsParZone.Visage;
        rowStruct.TempsSeins = tempsParZone.Seins;
        rowStruct.TempsGenital = tempsParZone.Genital;
        rowStruct.TempsHorsZone = tempsParZone.HorsZone;

        rowStruct.TempsVisage_Pct = pctParZone.Visage;
        rowStruct.TempsSeins_Pct = pctParZone.Seins;
        rowStruct.TempsGenital_Pct = pctParZone.Genital;
        rowStruct.TempsHorsZone_Pct = pctParZone.HorsZone;

        rowStruct.NFramesVisage = counts(1);
        rowStruct.NFramesSeins = counts(2);
        rowStruct.NFramesGenital = counts(3);
        rowStruct.NFramesHorsZone = counts(4);

        rowTable = struct2table(rowStruct);

        if isempty(finalSummary)
            finalSummary = rowTable;
        else
            finalSummary = [finalSummary; rowTable];
        end

    catch ME

        warning('Erreur fichier %s : %s', tFileName, ME.message);

        errorLog(end+1, :) = {string(tFileName), string(ME.message)};

        continue;

    end
end

%% === EXPORT FINAL ===

if ~isempty(finalSummary)

    finalSummary = sortrows(finalSummary, {'Participant', 'Condition'});

    writetable(finalSummary, outputExcel, 'Sheet', 'Resume');

else

    warning('Aucun résultat généré.');

end

if ~isempty(errorLog)

    errorTable = cell2table(errorLog, ...
        'VariableNames', {'FichierT', 'Erreur'});

    writetable(errorTable, outputExcel, 'Sheet', 'Erreurs');

end

fprintf('\nFichier résumé exporté : %s\n', outputExcel);
fprintf('\nDossier des .mat exportés : %s\n', outputFolder);

toc;