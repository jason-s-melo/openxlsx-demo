####################################
#                                  #
# R DEMO: library(openxlsx) with R #
#                                  #
####################################

# by: Jason Melo; last updated: 06/30/2026

# context: 
# - for a 2026 project, a highly formatted report needed to be re-generated multiple times a day
# - openxlsx was implemented to more efficiently write R output to Excel without repeating manual formatting steps 
# - openxlsx has since been implemented to several routine reports and data requests in my work
# - this demo is meant to introduce newer R users to the benefit of openxlsx and how to use it right away

library(tidyverse)
library(openxlsx)

setwd("P:/Technical Resources/Rhelp/openxlsx_demo")
  # Everything for this demo exists in this working directory
  # Adjust this filepath as needed

# Using openxlsx requires 3 things

  # 1. clean data for your report
  # 2. a template XLSX to write data to
  # 3. writing data to your template XLSX

# Part 4 includes links to further reading on this package 

###########################
# 1. data for your report #
###########################

# the simplest way to write data to XLSX is to have pre-cleaned datasets saved to export

iris #is a built-in dataset about iris flower species 

# let's take a random sample of iris and called it iris_sample
iris_sample <- slice_sample(iris,n=99) %>% 
  mutate(ID=row_number()) %>% 
  select(ID,Species,Sepal.Length,Sepal.Width,Petal.Length,Petal.Width)

# we'll define a dataset called iris_stats for this demo

iris_stats <- iris_sample %>% 
  group_by(Species) %>% 
  summarize(n_species=n(),
            perc_species=n()/nrow(.),
            mean_petal_length=mean(Petal.Length),
            min_petal_length=min(Petal.Length),
            max_petal_length=max(Petal.Length))

iris_stats
  # note that this dataset is R analysis friendly, but not formatted for presentation
  # we'll take care of that in the data export

# we can also save and export graphs with this package 
(figure <- iris_sample %>% 
  ggplot(aes(x=Petal.Width,y=Petal.Length,col=Species,shape=Species,group=Species))+
  geom_point()+
  theme_bw()+
  xlab("Petal Width")+
  ylab("Petal Length"))

ggsave("Demo Output/petal_graph.jpg",plot=figure,width=7,height=5)

# FYI you can also manipulate data within the export code (see step #3 for an example)

#####################
# 2. XLSX templates #
#####################

# there are two ways to create your XLSX template
  # [2A] generate a base XLSX template from R and build from that in Excel
        # helpful if you're undecided on how to best present the data
        # also useful if you have report figures (images) and are unsure how their size translates to rows/columns
  # [2B] start with a premade template in Excel before using R
        # helpful if you have table shells in mind already

# [2A] generate a base XLSX to format as your template with createWorkbook()

# we generate a new XLSX object within R called "new_workbook"
new_workbook <- createWorkbook()

# now let's add a sheet; note that in quotations we'll name the sheet as it will appear in Excel
addWorksheet(new_workbook, "Summary")

# let's write our data to that sheet
writeData(new_workbook,    # call the workbook object
          sheet="Summary", # the sheet in the workbook object
          x=iris_stats,    # the clean dataset we want to export
          startCol=1,      # the column where we start writing data
          startRow=1,      # the row where we start writing data
          colNames=T,      # T keeps the column names
          keepNA=F         # F exports NA values as blank
        )

# finally, we can export the data in the saved workbook object
saveWorkbook(new_workbook, "Demo Templates/pre_template.xlsx", overwrite = TRUE)
  # you can use this "pre-template" to get a sense of what your final report template 
  # should look like and format around that

# [2B] pre-made template

# once you have an idea of what your report will look like, you'll usually write data to 
# a pre-made XLSX file which you can call and write to 

# you can see 2 different templates made for this demo in the demo folder

  # i. summary_template.xlsx (useful for a summary report)
        # this template has a pre-formatted table to write data into and table/figure labels

  # ii.linelist_template.xlsx(useful for a linelist report)
        # this template has pre-formatted dynamic tables and highlight rules 

# we will use both templates in the next step

######################################
# 3. Write to pre-made XLSX template #
######################################

# We'll walk through 3 scenarios
  # [3A] write the summary table and graph to the summary templates
  # [3B] manually export separate linelists for different iris species
  # [3C] automate exporting linelists based on a list [ADVANCED DEMO]

# [3A] First, let's export our summary table and graph to the summary_template

# let's call in the premade template xlsx file (instead of creating a new workbook object like earlier)
summary_wb <- loadWorkbook("Demo Templates/summary_template.xlsx")

# write data to the Summary tab which already exists
writeData(summary_wb,
          sheet="Summary",
          x=select(iris_stats,-Species), # note we're excluding the Species column b/c it's formatted nicely in the template
          startCol=2, # and b/c we're excluding the Species column, we start writing data at Column 2
          startRow=4, # and we start writing data at Row 4 because we're excluding column names and have headers in xlsx
          colNames=F, # F here excludes the colNames in favor of the ones in the XLSX template already
          keepNA=F)

# note our template also has a row for when the data was last "Updated" at row 7
# let's use R code to always write today's data any time we run the report
writeData(summary_wb, 
          sheet="Summary", 
          x=data.frame(dt=format(Sys.Date(),"%m/%d/%Y")), 
          startCol=2, 
          startRow=7, 
          colNames=F, 
          keepNA=F)

# now let's add our summary figure to the template
insertImage(summary_wb, 
            sheet="Summary", 
            file="Demo Output/petal_graph.jpg", 
            width = 7, 
            height = 5, 
            startRow = 10, # b/c our graph comes first, we know from the template the image should start at row 10 
            startCol = 1)

# finally, we can export the workbook object complete with data and open it in XLSX
saveWorkbook(summary_wb, "Demo Output/petal_summary.xlsx", overwrite = TRUE)
  # pay attention to how the formatting in the XLSX files looks compared to the dataframe in R
  iris_stats

# [3B] Next, let's export linelists of iris observations (think of these like patient linelists)
  
# Let's say we have a monthly report with a dataset length that changes every month
# Our template needs to be more flexible since the number of observations may change each month

# We can simulate this by exporting different species lists (with different sample sizes) to the same template 
count(iris_sample,Species) # We can see each species has a different sample size

# let's call the pre-made template xlsx file for linelists
linelist_wb <- loadWorkbook("Demo Templates/linelist_template.xlsx")

# write data to the Linelist tab which already exits
writeData(linelist_wb,
          sheet="Linelist",
          x=filter(iris_sample,Species=="setosa"), #here we're filtering iris_sample only to setosa irises
          startCol=1,
          startRow=2, # We start writing data at Row 2 because we're excluding column names and have headers in xlsx already
          colNames=F, # F here excludes the colNames in favor of the ones in the XLSX template already
          keepNA=F)

# finally, we can export the workbook object complete with data and open it in XLSX
saveWorkbook(linelist_wb, "Demo Output/setosa_linelist.xlsx", overwrite = TRUE)
  # note how the template and the final export differ

# we can write data for the other iris species separately 
# we already called the template (linelist_wb), so we can skip to writing the data
writeData(linelist_wb,
          sheet="Linelist",
          x=filter(iris_sample,Species=="versicolor"), #here we're filtering iris_sample only to versicolor irises
          startCol=1,
          startRow=2, # We start writing data at Row 2 because we're excluding column names and have headers in xlsx already
          colNames=F, # F here excludes the colNames in favor of the ones in the XLSX template already
          keepNA=F)
# and let's export this as a different output file
saveWorkbook(linelist_wb, "Demo Output/versicolor_linelist.xlsx", overwrite = TRUE)
  # note how this linelist differs from the setosa_linelist file

# we could do this manually for the final iris species, but scenario [C] shows us how to automate all 3 exports in one step

# [3C] [ADVANCED DEMO] let's export separate linelists for all species in the iris_sample dataset in one export step

# let's first define our list of species
unique(pull(iris_sample,Species))

# we have to write all the steps into one function that takes species as an argument
linelist_exporter <- function(species){
  linelist_wb <- loadWorkbook("Demo Templates/linelist_template.xlsx")
  species_data <- filter(iris_sample,Species==species)
  writeData(linelist_wb,sheet="Linelist",x=species_data,startCol=1,startRow=2,colNames=F,keepNA=F)
  saveWorkbook(linelist_wb,file=paste0("Demo Output/auto_linelist_",species,".xlsx"),overwrite=T)
}

# execute the function on all species in the dataset
lapply(unique(pull(iris_sample,Species)),linelist_exporter)

##################################
# 4. Further reading on openxlsx #
##################################

# https://cran.r-project.org/web/packages/openxlsx/index.html
# https://www.rdocumentation.org/packages/openxlsx/versions/4.2.8.1
# https://www.r-bloggers.com/2024/11/creating-professional-excel-reports-with-r-a-comprehensive-guide-to-openxlsx-package/